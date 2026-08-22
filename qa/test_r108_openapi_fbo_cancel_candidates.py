from __future__ import annotations

import asyncio

from app.admin_openapi_fbo_cancel_candidates import (
    _ManagerSellerOpenApiProxy,
    _safe_failure_verdict,
    _safe_http_status,
)
from app.openapi_fbo_cancel_candidates import (
    classify_shortage_reason,
    collect_fbo_cancel_candidates,
    render_fbo_cancel_candidates,
    strong_sku,
)
from uzum_client import UzumApiError


def _scheme(row):
    return str(row.get("scheme") or "—")


def _reason(row):
    return str(row.get("cancelReason") or "")


def _qty(row):
    return float(row.get("cancelledAmount") or 0)


def test_r108_requires_explicit_fbo_strong_sku_qty_and_shortage_reason():
    rows = [
        {
            "scheme": "FBO",
            "skuId": 3819206,
            "cancelledAmount": 2,
            "cancelReason": "Товара не оказалось в заказе",
        },
        {
            "scheme": "FBS",
            "skuId": 111,
            "cancelledAmount": 5,
            "cancelReason": "Недостача",
        },
        {
            "scheme": "DBS",
            "skuId": 222,
            "cancelledAmount": 7,
            "cancelReason": "Товар отсутствует",
        },
        {
            "skuId": 333,
            "cancelledAmount": 3,
            "cancelReason": "Недостача",
        },
        {
            "scheme": "FBO",
            "skuTitle": "Title is not a strong SKU",
            "cancelledAmount": 4,
            "cancelReason": "Недостача",
        },
        {
            "scheme": "FBO",
            "skuId": 444,
            "cancelledAmount": 0,
            "cancelReason": "Недостача",
        },
        {
            "scheme": "FBO",
            "skuId": 555,
            "cancelledAmount": 1,
            "cancelReason": "Покупатель передумал",
        },
    ]

    result = collect_fbo_cancel_candidates(
        rows,
        scheme_fn=_scheme,
        reason_fn=_reason,
        cancelled_qty_fn=_qty,
    )

    assert result["scanned_rows"] == 7
    assert result["ignored_non_fbo_rows"] == 2
    assert result["unknown_scheme_rows"] == 1
    assert result["explicit_fbo_rows"] == 4
    assert result["fbo_cancelled_rows"] == 3
    assert result["missing_strong_sku_rows"] == 1
    assert result["matched_rows"] == 1
    assert result["matched_units"] == 2
    assert result["candidates"] == [
        {
            "sku": "3819206",
            "reason": "Товара не оказалось в заказе",
            "quantity": 2.0,
        }
    ]
    assert result["confirmed_losses"] == 0
    assert result["client_loss_state_changed"] is False
    assert result["fbs_dbs_order_requests"] == 0


def test_r108_aggregates_same_sku_reason_without_promoting_to_confirmed_loss():
    rows = [
        {
            "scheme": "FBO",
            "sellerSku": "SKU-A",
            "cancelledAmount": 1,
            "cancelReason": "Недостача на складе",
        },
        {
            "scheme": "FBO",
            "sellerSku": "SKU-A",
            "cancelledAmount": 2,
            "cancelReason": "Недостача",
        },
    ]
    result = collect_fbo_cancel_candidates(
        rows,
        scheme_fn=_scheme,
        reason_fn=_reason,
        cancelled_qty_fn=_qty,
    )
    assert result["matched_rows"] == 2
    assert result["matched_units"] == 3
    assert result["candidates"][0]["sku"] == "SKU-A"
    assert result["candidates"][0]["quantity"] == 3
    assert result["confirmed_losses"] == 0


def test_r108_recognizes_existing_uzum_warehouse_reason_codes():
    assert classify_shortage_reason("NOT_FOUND_ON_WAREHOUSE") == "Товар отсутствует"
    assert classify_shortage_reason("NOT_FOUND_IN_WAREHOUSE") == "Товар отсутствует"
    assert classify_shortage_reason("OUT_OF_STOCK") == "Товар отсутствует"

    result = collect_fbo_cancel_candidates(
        [
            {
                "scheme": "FBO",
                "barcode": "4781234567890",
                "cancelledAmount": 1,
                "cancelReason": "NOT_FOUND_ON_WAREHOUSE",
            }
        ],
        scheme_fn=_scheme,
        reason_fn=_reason,
        cancelled_qty_fn=_qty,
    )
    assert result["matched_rows"] == 1
    assert result["matched_units"] == 1
    assert result["candidates"][0]["sku"] == "4781234567890"
    assert result["candidates"][0]["reason"] == "Товар отсутствует"


def test_r108_strong_sku_never_falls_back_to_title():
    assert strong_sku({"skuTitle": "NOORZA black L"}) == ""
    assert strong_sku({"payload": {"barcode": "4781234567890"}}) == "4781234567890"


def test_r108_empty_result_explicitly_does_not_mean_zero_losses():
    result = collect_fbo_cancel_candidates(
        [],
        scheme_fn=_scheme,
        reason_fn=_reason,
        cancelled_qty_fn=_qty,
    )
    rendered = render_fbo_cancel_candidates(result)
    assert "не означает «0 потерь»" in rendered
    assert "подтверждённый" not in rendered.casefold() or result["confirmed_losses"] == 0


def test_r108_manager_proxy_maps_only_finance_get_without_copying_token():
    class Cabinet:
        access_token = "must-not-be-read"

        def __init__(self):
            self.calls = []

        async def request(self, method, path, payload=None, **kwargs):
            self.calls.append((method, path, payload, kwargs))
            return {"payload": {"orders": []}}

    cabinet = Cabinet()
    proxy = _ManagerSellerOpenApiProxy(cabinet, shop_id=41000, owner_id=123)
    result = asyncio.run(
        proxy._request(
            "GET",
            "/v1/finance/orders?shopIds=41000&dateFrom=1&dateTo=2",
        )
    )
    assert result == {"payload": {"orders": []}}
    assert proxy.headers == {"Authorization": "ManagerProxy:123"}
    assert cabinet.calls == [
        (
            "GET",
            "/seller-openapi/v1/finance/orders?shopIds=41000&dateFrom=1&dateTo=2",
            None,
            {"audit_shop_id": 41000, "accept_language": "ru"},
        )
    ]


def test_r108_manager_proxy_blocks_non_finance_and_writes():
    class Cabinet:
        async def request(self, *args, **kwargs):
            raise AssertionError("blocked request reached cabinet")

    proxy = _ManagerSellerOpenApiProxy(Cabinet(), shop_id=41000, owner_id=123)

    try:
        asyncio.run(proxy._request("GET", "/v1/shop/41000/invoice"))
    except RuntimeError as error:
        assert str(error) == "manager_openapi_proxy_endpoint_not_allowed"
    else:
        raise AssertionError("non-finance endpoint was not blocked")

    try:
        asyncio.run(proxy._request("POST", "/v1/finance/orders"))
    except RuntimeError as error:
        assert str(error) == "manager_openapi_proxy_read_only"
    else:
        raise AssertionError("write method was not blocked")


def test_r108_manager_proxy_preserves_only_safe_http_status():
    class CabinetFailure(RuntimeError):
        def __init__(self):
            self.status = 403
            super().__init__("secret bearer token and raw response must not escape")

    class Cabinet:
        async def request(self, *args, **kwargs):
            raise CabinetFailure()

    proxy = _ManagerSellerOpenApiProxy(Cabinet(), shop_id=41000, owner_id=123)
    try:
        asyncio.run(proxy._request("GET", "/v1/finance/orders?shopIds=41000"))
    except UzumApiError as error:
        assert error.status == 403
        assert _safe_http_status(error) == 403
        assert "secret" not in str(error).casefold()
        assert "bearer" not in str(error).casefold()
    else:
        raise AssertionError("manager HTTP failure was not normalized")


def test_r108_http_status_verdict_separates_auth_from_route_and_transient_failures():
    assert "считаем закрытым" in _safe_failure_verdict("manager_session", 401)
    assert "считаем закрытым" in _safe_failure_verdict("manager_session", 403)
    assert "ошибка маршрута" in _safe_failure_verdict("manager_session", 404)
    assert "ещё нельзя считать закрытым" in _safe_failure_verdict("manager_session", 400)
    assert "временная ошибка" in _safe_failure_verdict("manager_session", 429)
    assert "временный сбой" in _safe_failure_verdict("manager_session", 503)
