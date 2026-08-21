from __future__ import annotations

"""R98 manager-only FBS contract for historical loss reconciliation.

The public Plaza SDK models ``/seller/fbs/v2/orders`` with required ``scheme``
and ``statuses`` and an optional single ``places`` value. Live Uzum cabinet
runs have also proven that a no-place request can return HTTP 400. The loss
path therefore uses a conservative contract ladder:

1. try the documented ``scheme + status`` request without ``places``;
2. only on HTTP 400, scan ``places=STOCK`` and ``places=DROP_OFF`` separately;
3. require both place scans to succeed and deduplicate by stable order id;
4. if a single-place contract is rejected, still probe the other documented
   single place on HTTP 400, then fail closed with an exact safe error class.

No broad/unfiltered request and no comma-joined ``STOCK,DROP_OFF`` value is ever
sent. This module does not modify ``UzumCabinetClient``; the behavior is scoped
to manager historical loss reconciliation only.
"""

import asyncio
from collections.abc import Mapping, Sequence
from typing import Any
from urllib.parse import urlencode

from . import r79_hybrid_invoice_source as _r79

POLICY_VERSION = 98
SOURCE_MODE = "manager_fbs_v2_scheme_status_single_place_fallback_r98"
NO_PLACE_MODE = "manager_fbs_v2_scheme_status_no_places"
SINGLE_PLACE_MODE = "manager_fbs_v2_scheme_status_stock_dropoff_split"

DOCUMENTED_FBS_STATUSES = (
    "CREATED",
    "PACKING",
    "PENDING_DELIVERY",
    "DELIVERING",
    "DELIVERED",
    "ACCEPTED_AT_DP",
    "DELIVERED_TO_CUSTOMER_DELIVERY_POINT",
    "COMPLETED",
    "CANCELED",
    "PENDING_CANCELLATION",
    "RETURNED",
)
DOCUMENTED_SCHEMES = {"FBS", "DBS"}
DOCUMENTED_PLACES = {"STOCK", "DROP_OFF"}
PLACE_FALLBACK_ORDER = ("STOCK", "DROP_OFF")

_INSTALLED = False


class _ManagerFbsPlaceRejected(RuntimeError):
    status = 400


class ManagerFbsStockRejected(_ManagerFbsPlaceRejected):
    pass


class ManagerFbsDropoffRejected(_ManagerFbsPlaceRejected):
    pass


class ManagerFbsBothPlacesRejected(_ManagerFbsPlaceRejected):
    pass


def _error_status(error: BaseException) -> int:
    try:
        return int(getattr(error, "status", 0) or 0)
    except (TypeError, ValueError, OverflowError):
        return 0


def _safe_error_code(error: BaseException) -> str:
    value = str(getattr(error, "code", "") or "").strip()
    if not value:
        return "none"
    return "".join(ch for ch in value[:80] if ch.isalnum() or ch in "_-.:/") or "none"


def _single_status(
    *,
    status: str | None,
    statuses: str | Sequence[str] | None,
) -> str:
    value: Any = statuses if statuses not in (None, "") else status
    if isinstance(value, str):
        normalized = value.strip().upper()
    elif isinstance(value, Sequence):
        normalized_values = [
            str(item).strip().upper() for item in value if str(item).strip()
        ]
        if len(normalized_values) != 1:
            raise ValueError("manager_fbs_requires_single_status")
        normalized = normalized_values[0]
    else:
        normalized = ""
    if normalized not in DOCUMENTED_FBS_STATUSES:
        raise ValueError("manager_fbs_status_not_documented")
    return normalized


def _single_place(value: str | Sequence[str] | None) -> str | None:
    if value in (None, ""):
        return None
    if isinstance(value, str):
        normalized = value.strip().upper()
    elif isinstance(value, Sequence):
        normalized_values = [
            str(item).strip().upper() for item in value if str(item).strip()
        ]
        if len(normalized_values) != 1:
            raise ValueError("manager_fbs_compound_places_forbidden")
        normalized = normalized_values[0]
    else:
        raise ValueError("manager_fbs_place_invalid")
    if normalized not in DOCUMENTED_PLACES:
        raise ValueError("manager_fbs_place_not_documented")
    return normalized


class ManagerLossFbsClient:
    """Loss-only proxy for one exact Dashboard FBS-v2 request shape."""

    history_source_kind = "manager_cabinet"
    history_fbs_statuses = DOCUMENTED_FBS_STATUSES

    def __init__(self, client: Any) -> None:
        self._client = client

    def __getattr__(self, name: str) -> Any:
        return getattr(self._client, name)

    async def get_fbs_orders(
        self,
        shop_id: int,
        *,
        status: str = "CREATED",
        statuses: str | list[str] | tuple[str, ...] | None = None,
        page: int = 0,
        size: int = 20,
        scheme: str | None = None,
        places: str | list[str] | tuple[str, ...] | None = None,
        sort_by: str | None = None,
        sort_order: str | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
    ) -> Any:
        resolved_scheme = str(scheme or "").strip().upper()
        if resolved_scheme not in DOCUMENTED_SCHEMES:
            raise ValueError("manager_fbs_scheme_required")
        resolved_status = _single_status(status=status, statuses=statuses)
        resolved_place = _single_place(places)
        if date_from is not None or date_to is not None:
            raise ValueError("manager_fbs_date_filter_not_documented")

        params: dict[str, Any] = {
            "page": max(0, int(page)),
            "size": max(1, min(50, int(size))),
            "scheme": resolved_scheme,
            "statuses": resolved_status,
            "shopIds": str(int(shop_id)),
            "sortBy": str(sort_by or "CREATED_DATE"),
            "sortOrder": str(sort_order or "DESC").upper(),
        }
        if resolved_place is not None:
            params["places"] = resolved_place

        request = getattr(self._client, "request", None)
        if not callable(request):
            raise TypeError("manager_cabinet_request_unavailable")
        return await request(
            "GET",
            f"/seller/fbs/v2/orders?{urlencode(params)}",
            audit_shop_id=int(shop_id),
            accept_language=str(getattr(self._client, "language", "ru") or "ru"),
        )


def _order_id(legacy: Any, row: Mapping[str, Any]) -> str:
    return legacy._identifier(
        legacy._first(row, "id", "orderId", "customerOrderId")
    )


def _deduplicate_place_rows(
    legacy: Any,
    rows: Sequence[Mapping[str, Any]],
) -> list[dict[str, Any]]:
    """Deduplicate place scans without ever double-counting an order."""

    by_id: dict[str, dict[str, Any]] = {}
    for raw in rows:
        row = dict(raw)
        order_id = _order_id(legacy, row)
        if not order_id:
            raise ValueError("manager_fbs_order_id_missing")
        existing = by_id.get(order_id)
        if existing is None:
            by_id[order_id] = row
            continue
        if existing != row:
            raise ValueError("manager_fbs_duplicate_order_conflict")
    return list(by_id.values())


async def _load_manager_fbs_scope(
    legacy: Any,
    proxy: ManagerLossFbsClient,
    shop_id: int,
    *,
    scheme: str,
    status: str,
) -> tuple[list[dict[str, Any]], bool, int, str]:
    """Load one scheme/status scope and fail closed with precise place evidence."""

    async def load_pages(place: str | None) -> tuple[list[dict[str, Any]], bool, int]:
        return await legacy._load_pages(
            lambda *, page, size: proxy.get_fbs_orders(
                int(shop_id),
                page=page,
                size=size,
                scheme=scheme,
                status=status,
                places=place,
            ),
            page_size=int(legacy.HISTORY_FBS_PAGE_SIZE),
            max_pages=int(legacy.HISTORY_FBS_MAX_PAGES),
        )

    try:
        rows, truncated, pages = await load_pages(None)
        return rows, bool(truncated), int(pages), NO_PLACE_MODE
    except Exception as error:  # noqa: BLE001 - external contract fallback
        if _error_status(error) != 400:
            raise
        legacy.LOGGER.warning(
            "R98 manager FBS no-place rejected shop=%s scheme=%s status=%s "
            "http=400 code=%s; probing single places",
            int(shop_id),
            scheme,
            status,
            _safe_error_code(error),
        )

    place_rows: list[Mapping[str, Any]] = []
    truncated = False
    pages = 0
    rejected: dict[str, BaseException] = {}
    for place in PLACE_FALLBACK_ORDER:
        try:
            rows, place_truncated, place_pages = await load_pages(place)
        except Exception as error:  # noqa: BLE001 - exact contract evidence
            if _error_status(error) != 400:
                raise
            rejected[place] = error
            legacy.LOGGER.warning(
                "R98 manager FBS single-place rejected shop=%s scheme=%s "
                "status=%s place=%s http=400 code=%s",
                int(shop_id),
                scheme,
                status,
                place,
                _safe_error_code(error),
            )
            continue
        place_rows.extend(rows)
        truncated = truncated or bool(place_truncated)
        pages += int(place_pages)

    if rejected:
        detail = (
            f"shop={int(shop_id)} scheme={scheme} status={status} "
            f"rejected={','.join(rejected)}"
        )
        if set(rejected) == set(PLACE_FALLBACK_ORDER):
            raise ManagerFbsBothPlacesRejected(detail)
        if "STOCK" in rejected:
            raise ManagerFbsStockRejected(detail)
        raise ManagerFbsDropoffRejected(detail)

    return (
        _deduplicate_place_rows(legacy, place_rows),
        bool(truncated),
        int(pages),
        SINGLE_PLACE_MODE,
    )


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Load manager returns/FBS/finance with an exact, fail-closed FBS ladder."""

    proxy = ManagerLossFbsClient(client)
    key = r75._cache_key(legacy, proxy, int(shop_id))
    cached = r75._cache_get(key)
    if cached is not None:
        return cached, True
    lock = r75._AUX_LOCKS.setdefault(key, asyncio.Lock())
    async with lock:
        cached = r75._cache_get(key)
        if cached is not None:
            return cached, True

        async def load_return_pages() -> tuple[list[dict[str, Any]], bool, int]:
            return await legacy._load_pages(
                lambda *, page, size: proxy.get_seller_returns(
                    int(shop_id), page=page, size=size
                ),
                page_size=int(legacy.HISTORY_RETURN_PAGE_SIZE),
                max_pages=int(legacy.HISTORY_MAX_PAGES),
            )

        async def load_finance_pages() -> tuple[list[dict[str, Any]], bool, int]:
            return await legacy._load_pages(
                lambda *, page, size: proxy.get_finance_orders(
                    shop_id=int(shop_id), page=page, size=size, group=False
                ),
                page_size=int(legacy.HISTORY_FINANCE_PAGE_SIZE),
                max_pages=int(legacy.HISTORY_FINANCE_MAX_PAGES),
            )

        selected_modes: dict[tuple[str, str], str] = {}

        async def load_fbs_source(
            scheme: str,
            status: str,
        ) -> tuple[list[dict[str, Any]], bool, int]:
            rows, truncated, pages, mode = await _load_manager_fbs_scope(
                legacy,
                proxy,
                int(shop_id),
                scheme=scheme,
                status=status,
            )
            selected_modes[(scheme, status)] = mode
            return rows, truncated, pages

        fbs_sources = [
            (scheme, status)
            for scheme in sorted(DOCUMENTED_SCHEMES)
            for status in DOCUMENTED_FBS_STATUSES
        ]
        loaded = await asyncio.gather(
            legacy._load_source("returns", load_return_pages),
            *(
                legacy._load_source(
                    f"fbs:{scheme}:{status}",
                    lambda scheme=scheme, status=status: load_fbs_source(
                        scheme, status
                    ),
                )
                for scheme, status in fbs_sources
            ),
            legacy._load_source("finance", load_finance_pages),
        )
        return_headers, returns_truncated, return_pages = loaded[0]
        fbs_results = loaded[1 : 1 + len(fbs_sources)]
        finance, finance_truncated, finance_pages = loaded[-1]

        fbs_orders: list[dict[str, Any]] = []
        fbs_truncated = False
        fbs_pages = 0
        for (scheme, status), result in zip(fbs_sources, fbs_results, strict=True):
            rows, truncated, pages = result
            for raw in rows:
                row = dict(raw)
                row.setdefault("scheme", scheme)
                row.setdefault("status", status)
                fbs_orders.append(row)
            fbs_truncated = fbs_truncated or bool(truncated)
            fbs_pages += int(pages)

        active_return_headers = [
            dict(row)
            for row in return_headers
            if isinstance(row, Mapping)
            and not legacy._is_canceled(row)
            and legacy._status_code(legacy._first(row, "type", "returnType"))
            in legacy.RETURN_TYPES
        ]
        semaphore = asyncio.Semaphore(int(legacy.HISTORY_DETAIL_CONCURRENCY))
        return_details, detail_requests = await legacy._load_details(
            active_return_headers,
            lambda return_id: proxy.get_return(int(shop_id), int(return_id)),
            id_names=("id", "returnId"),
            semaphore=semaphore,
        )

        complete = not (
            returns_truncated or fbs_truncated or finance_truncated
        )
        fallback_scopes = sum(
            1 for value in selected_modes.values() if value == SINGLE_PLACE_MODE
        )
        source_mode = SINGLE_PLACE_MODE if fallback_scopes else NO_PLACE_MODE
        snapshot = r75.AuxiliarySnapshot(
            returns=tuple(return_details),
            fbs_orders=tuple(fbs_orders),
            finance_orders=tuple(finance),
            complete=bool(complete),
            status={
                "history_return_pages": int(return_pages),
                "history_return_detail_requests": int(detail_requests),
                "history_returns": len(return_headers),
                "history_fbs_pages": int(fbs_pages),
                "history_fbs_orders": len(fbs_orders),
                "history_fbs_status_scope": list(DOCUMENTED_FBS_STATUSES),
                "history_fbs_source_mode": source_mode,
                "history_fbs_place_fallback_scopes": int(fallback_scopes),
                "history_fbs_places": (
                    list(PLACE_FALLBACK_ORDER) if fallback_scopes else []
                ),
                "history_fbs_compound_places": False,
                "history_fbs_contract_version": POLICY_VERSION,
                "history_finance_pages": int(finance_pages),
                "history_finance_orders": len(finance),
                "history_aux_truncated": not complete,
            },
        )
        if snapshot.complete:
            r75._cache_put(key, snapshot)
        return snapshot, False


def install_manager_fbs_contract() -> None:
    """Idempotently enforce the loss-only manager auxiliary hook."""

    global _INSTALLED
    _r79._load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _INSTALLED = True


def manager_fbs_hook_active() -> bool:
    return _r79._load_manager_auxiliary_snapshot is load_manager_auxiliary_snapshot


async def merge_manager_historical_fbo_report(
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[Any, Any],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
    cabinet_client: Any | None = None,
) -> list[str]:
    """Run the live movement pipeline directly for manager diagnostics."""

    del cabinet_client
    install_manager_fbs_contract()
    hook_active = manager_fbs_hook_active()
    scan_status.update(
        {
            "history_manager_contract_version": POLICY_VERSION,
            "history_manager_fbs_contract": SOURCE_MODE,
            "history_manager_fbs_hook_active": hook_active,
        }
    )
    if not hook_active:  # pragma: no cover
        raise RuntimeError("manager_fbs_hook_not_active")

    import loss_history as root

    remaining = await _r79.merge_flow_report(
        root._r67_invoice_shortfall,
        root._r70_loss_reconciliation,
        root._r71_invoice_products_source,
        root._r72_invoice_detail_cache,
        root._r75_flow_reconciliation,
        root._legacy,
        root._identity,
        client,
        None,
        int(shop_id),
        list(products),
        scan_status,
        merged,
        row_key,
        successful_filters=int(successful_filters),
        total_filters=int(total_filters),
        unavailable_filters=list(unavailable_filters),
    )
    scan_status["history_manager_contract_version"] = POLICY_VERSION
    scan_status["history_manager_fbs_contract"] = SOURCE_MODE
    scan_status["history_manager_fbs_hook_active"] = manager_fbs_hook_active()
    return list(remaining)


__all__ = [
    "DOCUMENTED_FBS_STATUSES",
    "DOCUMENTED_PLACES",
    "DOCUMENTED_SCHEMES",
    "ManagerFbsBothPlacesRejected",
    "ManagerFbsDropoffRejected",
    "ManagerFbsStockRejected",
    "ManagerLossFbsClient",
    "NO_PLACE_MODE",
    "PLACE_FALLBACK_ORDER",
    "POLICY_VERSION",
    "SINGLE_PLACE_MODE",
    "SOURCE_MODE",
    "_load_manager_fbs_scope",
    "install_manager_fbs_contract",
    "load_manager_auxiliary_snapshot",
    "manager_fbs_hook_active",
    "merge_manager_historical_fbo_report",
]
