from __future__ import annotations

"""R80 resilient FBO invoice-source and partial-ledger recovery.

The live 41000 diagnostic exposed two independent failure modes that must not
collapse the whole loss report to zero:

* cabinet invoice details can carry SKU/product identity inside nested DTOs;
* one unrelated unmapped outbound movement can make the strict R75 result
  non-authoritative even when hundreds of shipment SKU rows are mapped.

R80 keeps the conservative safety contract: a partial ledger can produce only
positive candidates, never an authoritative zero and never claim-eligible
rows.  Seller OpenAPI remains the primary API.  When a manager session exists,
its immutable FBO invoice history is also read and unioned with Seller invoice
history instead of being used only as an all-or-nothing fallback.
"""

import asyncio
from collections.abc import Mapping
from dataclasses import replace
from typing import Any
from urllib.parse import urlencode

FORMULA_VERSION = 18
MAPPING_STRATEGY = "r80_union_invoice_history_partial_ledger"


def _has_lines(snapshot: Any) -> bool:
    return bool(
        snapshot is not None
        and int(getattr(snapshot, "accepted_records", 0) or 0) > 0
        and int(getattr(snapshot, "accepted_lines", 0) or 0) > 0
    )


def _usable(snapshot: Any) -> bool:
    """A source may authorize all-clear only after a complete scan."""

    return bool(_has_lines(snapshot) and getattr(snapshot, "complete", False))


def _error_status(error: BaseException) -> int:
    try:
        return int(getattr(error, "status", 0) or 0)
    except (TypeError, ValueError, OverflowError):
        return 0


def _source_failure_code(error: BaseException) -> str:
    """Keep the exact failed history source without leaking response content."""

    source = str(getattr(error, "source", "") or "").strip()
    error_type = str(getattr(error, "error_type", "") or "").strip()
    if not error_type:
        error_type = type(error).__name__
    status = _error_status(error)
    parts = [value for value in (source, error_type) if value]
    if status:
        parts.append(str(status))
    return ":".join(parts) or type(error).__name__


def _is_manager_history_client(client: Any) -> bool:
    return str(getattr(client, "history_source_kind", "") or "").strip() == (
        "manager_cabinet"
    )


def _manager_fbs_query(
    contract: str,
    shop_id: int,
    *,
    page: int,
    size: int,
) -> str:
    """Build only broad, read-only FBS list queries for manager diagnostics."""

    params: list[tuple[str, str | int]] = [
        ("page", max(0, int(page))),
        ("size", max(1, min(50, int(size)))),
    ]
    if contract.endswith("shop_id"):
        params.append(("shopId", int(shop_id)))
    else:
        params.append(("shopIds", int(shop_id)))
    if contract.startswith("places_multi"):
        params.extend((("places", "STOCK"), ("places", "DROP_OFF")))
    if "sorted" in contract:
        params.extend((("sortBy", "CREATED_DATE"), ("sortOrder", "DESC")))
    return f"/seller/fbs/v2/orders?{urlencode(params)}"


_MANAGER_FBS_BROAD_CONTRACTS = (
    "minimal_shop_ids",
    "minimal_shop_id",
    "sorted_shop_ids",
    "sorted_shop_id",
    "places_multi_shop_ids",
    "places_multi_sorted_shop_ids",
)


async def _load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Load manager auxiliary history without unsupported FBS filter guesses.

    R94.2 proved that the shared ``get_fbs_orders`` helper still injected
    ``places`` and sorting even when status/scheme were omitted, and the live
    cabinet rejected that request with HTTP 400.  This manager-only diagnostic
    path therefore probes a tiny allowlisted set of broad GET list contracts
    directly.  It never sends status/scheme filters and never changes the
    shared cabinet client used by order watching or any other bot function.
    """

    key = r75._cache_key(legacy, client, int(shop_id))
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
                lambda *, page, size: client.get_seller_returns(
                    int(shop_id), page=page, size=size
                ),
                page_size=int(legacy.HISTORY_RETURN_PAGE_SIZE),
                max_pages=int(legacy.HISTORY_MAX_PAGES),
            )

        async def load_finance_pages() -> tuple[list[dict[str, Any]], bool, int]:
            return await legacy._load_pages(
                lambda *, page, size: client.get_finance_orders(
                    shop_id=int(shop_id), page=page, size=size, group=False
                ),
                page_size=int(legacy.HISTORY_FINANCE_PAGE_SIZE),
                max_pages=int(legacy.HISTORY_FINANCE_MAX_PAGES),
            )

        selected_contract = ""

        async def request_fbs_page(*, page: int, size: int) -> Any:
            nonlocal selected_contract
            contracts = (
                (selected_contract,)
                if selected_contract
                else _MANAGER_FBS_BROAD_CONTRACTS
            )
            last_bad_request: BaseException | None = None
            for contract in contracts:
                path = _manager_fbs_query(
                    contract,
                    int(shop_id),
                    page=page,
                    size=size,
                )
                try:
                    payload = await client.request(
                        "GET",
                        path,
                        audit_shop_id=int(shop_id),
                    )
                except Exception as error:  # noqa: BLE001 - external contract probe
                    if not selected_contract and _error_status(error) == 400:
                        last_bad_request = error
                        legacy.LOGGER.warning(
                            "R94.3 manager FBS contract rejected shop=%s "
                            "contract=%s status=400",
                            int(shop_id),
                            contract,
                        )
                        continue
                    raise
                if not selected_contract:
                    selected_contract = contract
                    legacy.LOGGER.info(
                        "R94.3 manager FBS contract selected shop=%s contract=%s",
                        int(shop_id),
                        selected_contract,
                    )
                return payload
            if last_bad_request is not None:
                raise last_bad_request
            raise RuntimeError("manager_fbs_contract_unavailable")

        async def load_fbs_pages() -> tuple[list[dict[str, Any]], bool, int]:
            rows, truncated, pages = await legacy._load_pages(
                request_fbs_page,
                page_size=int(legacy.HISTORY_FBS_PAGE_SIZE),
                max_pages=int(legacy.HISTORY_FBS_MAX_PAGES),
            )
            for raw in rows:
                order_id = legacy._identifier(
                    legacy._first(raw, "id", "orderId", "customerOrderId")
                )
                if not order_id:
                    raise ValueError("manager_fbs_order_id_missing")
                status = legacy._status_code(
                    legacy._first(raw, "status", "state", "orderStatus")
                )
                if not status:
                    raise ValueError("manager_fbs_status_missing")
                raw.setdefault("status", status)
                scheme = legacy._status_code(
                    legacy._first(
                        raw,
                        "scheme",
                        "fulfillmentScheme",
                        "deliveryScheme",
                    )
                )
                if scheme:
                    raw.setdefault("scheme", scheme)
            return rows, truncated, pages

        loaded = await asyncio.gather(
            legacy._load_source("returns", load_return_pages),
            legacy._load_source("fbs:manager_all", load_fbs_pages),
            legacy._load_source("finance", load_finance_pages),
        )
        return_headers, returns_truncated, return_pages = loaded[0]
        fbs_orders, fbs_truncated, fbs_pages = loaded[1]
        finance, finance_truncated, finance_pages = loaded[2]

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
            lambda return_id: client.get_return(int(shop_id), int(return_id)),
            id_names=("id", "returnId"),
            semaphore=semaphore,
        )

        complete = not (
            returns_truncated or fbs_truncated or finance_truncated
        )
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
                "history_fbs_status_scope": ["ALL"],
                "history_fbs_source_mode": (
                    f"manager_{selected_contract}"
                    if selected_contract
                    else "manager_contract_unavailable"
                ),
                "history_finance_pages": int(finance_pages),
                "history_finance_orders": len(finance),
                "history_aux_truncated": not complete,
            },
        )
        if snapshot.complete:
            r75._cache_put(key, snapshot)
        return snapshot, False


def _first_mapping(source: Mapping[str, Any], *names: str) -> Mapping[str, Any] | None:
    folded = {str(key).casefold(): value for key, value in source.items()}
    for name in names:
        value = folded.get(name.casefold())
        if isinstance(value, Mapping):
            return value
    return None


def _first_value(source: Mapping[str, Any], *names: str) -> Any:
    folded = {str(key).casefold(): value for key, value in source.items()}
    for name in names:
        value = folded.get(name.casefold())
        if value not in (None, ""):
            return value
    return None


def _flatten_invoice_item_identity(item: Mapping[str, Any]) -> dict[str, Any]:
    """Flatten documented/common nested product and SKU identity DTOs.

    Quantity recovery already handles nested parent/child totals.  This helper
    only copies identity metadata when the canonical top-level field is absent;
    it never changes quantities.
    """

    row = dict(item)
    sku = _first_mapping(
        row,
        "sku",
        "skuDto",
        "skuInfo",
        "skuForInvoiceDto",
        "skuData",
    )
    product = _first_mapping(
        row,
        "product",
        "productDto",
        "productInfo",
        "productForInvoiceDto",
        "productData",
    )

    if sku is not None:
        copies = (
            ("skuId", ("skuId", "sku_id", "id")),
            ("barcode", ("barcode", "barCode", "ean")),
            (
                "sellerItemCode",
                ("sellerItemCode", "seller_item_code", "article", "vendorCode"),
            ),
            ("skuTitle", ("skuTitle", "sku_title", "title", "name")),
            (
                "skuFullTitle",
                ("skuFullTitle", "sku_full_title", "fullTitle", "title"),
            ),
        )
        for target, aliases in copies:
            if _first_value(row, target) is None:
                value = _first_value(sku, *aliases)
                if value not in (None, ""):
                    row[target] = value

    if product is not None:
        copies = (
            ("productId", ("productId", "product_id", "id")),
            ("productTitle", ("productTitle", "product_title", "title", "name")),
        )
        for target, aliases in copies:
            if _first_value(row, target) is None:
                value = _first_value(product, *aliases)
                if value not in (None, ""):
                    row[target] = value

    # Some cabinet DTOs expose scalar identity under explicit aliases instead
    # of a nested object. Preserve only unambiguous aliases.
    scalar_aliases = (
        ("skuId", ("sku_id", "skuID")),
        ("productId", ("product_id", "productID")),
        ("barcode", ("barCode", "ean")),
        ("sellerItemCode", ("seller_item_code", "vendorCode", "article")),
    )
    for target, aliases in scalar_aliases:
        if _first_value(row, target) is None:
            value = _first_value(row, *aliases)
            if value not in (None, ""):
                row[target] = value
    return row


def _normalize_snapshot_identity(snapshot: Any) -> tuple[Any, int]:
    if snapshot is None:
        return None, 0
    normalized: list[dict[str, Any]] = []
    changed = 0
    for raw_wrapper in getattr(snapshot, "invoices", ()):
        if not isinstance(raw_wrapper, Mapping):
            continue
        wrapper = dict(raw_wrapper)
        raw_items = wrapper.get("_r70_items")
        if not isinstance(raw_items, list):
            normalized.append(wrapper)
            continue
        items: list[dict[str, Any]] = []
        for raw in raw_items:
            if not isinstance(raw, Mapping):
                continue
            item = _flatten_invoice_item_identity(raw)
            if item != dict(raw):
                changed += 1
            items.append(item)
        wrapper["_r70_items"] = items
        normalized.append(wrapper)
    return replace(snapshot, invoices=tuple(normalized)), changed


def _invoice_id(wrapper: Mapping[str, Any]) -> str:
    header = wrapper.get("header")
    source = header if isinstance(header, Mapping) else wrapper
    value = _first_value(source, "id", "invoiceId", "invoice_id")
    return str(value or "").strip()


def _item_count(wrapper: Mapping[str, Any]) -> int:
    value = wrapper.get("_r70_items")
    return len(value) if isinstance(value, list) else 0


def _merge_snapshots(primary: Any, secondary: Any) -> Any:
    """Union invoice history by invoice id, keeping the richer duplicate DTO."""

    by_id: dict[str, dict[str, Any]] = {}
    anonymous: list[dict[str, Any]] = []
    for raw in (*getattr(primary, "invoices", ()), *getattr(secondary, "invoices", ())):
        if not isinstance(raw, Mapping):
            continue
        wrapper = dict(raw)
        invoice_id = _invoice_id(wrapper)
        if not invoice_id:
            anonymous.append(wrapper)
            continue
        current = by_id.get(invoice_id)
        if current is None or _item_count(wrapper) > _item_count(current):
            by_id[invoice_id] = wrapper

    invoices = tuple([*by_id.values(), *anonymous])
    lines = sum(_item_count(wrapper) for wrapper in invoices)
    return replace(
        primary,
        invoices=invoices,
        complete=bool(
            getattr(primary, "complete", False)
            and getattr(secondary, "complete", False)
        ),
        pages=max(
            int(getattr(primary, "pages", 0) or 0),
            int(getattr(secondary, "pages", 0) or 0),
        ),
        accepted_records=len(invoices),
        accepted_lines=int(lines),
        embedded_records=int(getattr(primary, "embedded_records", 0) or 0)
        + int(getattr(secondary, "embedded_records", 0) or 0),
        detail_calls=int(getattr(primary, "detail_calls", 0) or 0)
        + int(getattr(secondary, "detail_calls", 0) or 0),
        detail_records=int(getattr(primary, "detail_records", 0) or 0)
        + int(getattr(secondary, "detail_records", 0) or 0),
        empty_detail_records=int(getattr(primary, "empty_detail_records", 0) or 0)
        + int(getattr(secondary, "empty_detail_records", 0) or 0),
        missing_invoice_ids=int(getattr(primary, "missing_invoice_ids", 0) or 0)
        + int(getattr(secondary, "missing_invoice_ids", 0) or 0),
        wrong_shop_records=int(getattr(primary, "wrong_shop_records", 0) or 0)
        + int(getattr(secondary, "wrong_shop_records", 0) or 0),
        duplicate_records=int(getattr(primary, "duplicate_records", 0) or 0)
        + int(getattr(secondary, "duplicate_records", 0) or 0),
        conflicting_duplicates=int(
            getattr(primary, "conflicting_duplicates", 0) or 0
        )
        + int(getattr(secondary, "conflicting_duplicates", 0) or 0),
        repeated_pages=int(getattr(primary, "repeated_pages", 0) or 0)
        + int(getattr(secondary, "repeated_pages", 0) or 0),
        pagination_metadata_pages=int(
            getattr(primary, "pagination_metadata_pages", 0) or 0
        )
        + int(getattr(secondary, "pagination_metadata_pages", 0) or 0),
        pagination_probe_pages=int(
            getattr(primary, "pagination_probe_pages", 0) or 0
        )
        + int(getattr(secondary, "pagination_probe_pages", 0) or 0),
    )


async def _load_one_snapshot(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    language: str,
) -> tuple[Any, Any, bool, str, int]:
    proxy = r72.CachedInvoiceDetailClient(legacy, client, int(shop_id))
    try:
        snapshot, cache_hit = await r71.load_snapshot(
            r67,
            r70,
            legacy,
            proxy,
            int(shop_id),
            max_pages=int(getattr(legacy, "HISTORY_MAX_PAGES", 100)),
            language=language,
        )
    except Exception as error:  # noqa: BLE001 - source selection is fail-closed
        return None, proxy, False, _source_failure_code(error), 0
    normalized, flattened = _normalize_snapshot_identity(snapshot)
    return normalized, proxy, bool(cache_hit), "", int(flattened)


async def _invoice_snapshot(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    legacy: Any,
    seller_client: Any,
    cabinet_client: Any,
    shop_id: int,
    language: str,
) -> tuple[Any, list[Any], str, bool, dict[str, Any]]:
    """Read Seller and, when connected, cabinet invoice history and union it."""

    primary_is_manager = bool(
        str(getattr(seller_client, "history_source_kind", ""))
        == "manager_cabinet"
    )
    seller, seller_proxy, seller_hit, seller_error, seller_flattened = (
        await _load_one_snapshot(
            r67,
            r70,
            r71,
            r72,
            legacy,
            seller_client,
            int(shop_id),
            language,
        )
    )
    proxies = [seller_proxy]

    cabinet = None
    cabinet_hit = False
    cabinet_error = ""
    cabinet_flattened = 0
    if cabinet_client is not None:
        (
            cabinet,
            cabinet_proxy,
            cabinet_hit,
            cabinet_error,
            cabinet_flattened,
        ) = await _load_one_snapshot(
            r67,
            r70,
            r71,
            r72,
            legacy,
            cabinet_client,
            int(shop_id),
            language,
        )
        proxies.append(cabinet_proxy)

    diagnostics = {
        "history_r80_primary_source_kind": (
            "manager_cabinet" if primary_is_manager else "seller_openapi"
        ),
        "history_r80_seller_invoice_error": seller_error,
        "history_r80_seller_invoice_records": int(
            getattr(seller, "accepted_records", 0) or 0
        ),
        "history_r80_seller_invoice_lines": int(
            getattr(seller, "accepted_lines", 0) or 0
        ),
        "history_r80_seller_invoice_complete": bool(
            getattr(seller, "complete", False)
        ),
        "history_r80_seller_identity_flattened": int(seller_flattened),
        "history_r80_cabinet_attempted": bool(cabinet_client is not None),
        "history_r80_cabinet_invoice_error": cabinet_error,
        "history_r80_cabinet_invoice_records": int(
            getattr(cabinet, "accepted_records", 0) or 0
        ),
        "history_r80_cabinet_invoice_lines": int(
            getattr(cabinet, "accepted_lines", 0) or 0
        ),
        "history_r80_cabinet_invoice_complete": bool(
            getattr(cabinet, "complete", False)
        ),
        "history_r80_cabinet_identity_flattened": int(cabinet_flattened),
    }

    if _has_lines(seller) and _has_lines(cabinet):
        union = _merge_snapshots(seller, cabinet)
        diagnostics["history_r80_union_invoice_records"] = int(
            getattr(union, "accepted_records", 0) or 0
        )
        diagnostics["history_r80_union_invoice_lines"] = int(
            getattr(union, "accepted_lines", 0) or 0
        )
        diagnostics["history_r80_union_complete"] = bool(
            getattr(union, "complete", False)
        )
        return (
            union,
            proxies,
            "seller_plus_manager_cabinet_invoice_union",
            bool(seller_hit and cabinet_hit),
            diagnostics,
        )
    if _has_lines(seller):
        return (
            seller,
            proxies,
            (
                "manager_cabinet_invoice_products"
                if primary_is_manager
                else "seller_openapi_invoice_products"
            ),
            bool(seller_hit),
            diagnostics,
        )
    if _has_lines(cabinet):
        return (
            cabinet,
            proxies,
            "manager_cabinet_invoice_products",
            bool(cabinet_hit),
            diagnostics,
        )
    return (
        seller or cabinet,
        proxies,
        "seller_and_cabinet_invoice_products_unusable",
        False,
        diagnostics,
    )


def _product_catalog(legacy: Any, products: list[Any], language: str) -> dict[str, dict[str, Any]]:
    catalog, _aliases, _conflicts = legacy._catalog(products, language=language)
    return catalog


def _recover_partial_rows(
    legacy: Any,
    result: Any,
    product_rows: list[Any],
    language: str,
) -> int:
    """Expose mapped positive SKU gaps when strict global mapping is partial."""

    if result.rows:
        return 0
    diagnostics = result.status.get("history_sku_diagnostics")
    if not isinstance(diagnostics, list) or not diagnostics:
        return 0
    catalog = _product_catalog(legacy, product_rows, language)
    recovered: list[dict[str, Any]] = []
    for raw in diagnostics:
        if not isinstance(raw, Mapping):
            continue
        missing = max(0, int(raw.get("calculated_missing") or 0))
        if missing <= 0:
            continue
        diag = dict(raw)
        key = str(diag.get("sku_key") or "")
        item = catalog.get(key, {})
        recovered.append(
            {
                **diag,
                "product_title": diag.get("product_title")
                or item.get("product_title"),
                "sku_title": diag.get("sku_title") or item.get("sku_title"),
                "sku_full_title": item.get("sku_full_title"),
                "price": item.get("price"),
                "commission": item.get("commission"),
                "missing": missing,
                "gap": missing,
                "defected": 0,
                "confirmed_loss": False,
                "claim_eligible": False,
                "reconciliation_complete": False,
                "evidence_level": "fbo_movement_partial_mapping",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "FBO_FLOW", "R80_PARTIAL"],
                "loss_all_time": True,
                "loss_only": True,
                "accepted": int(diag.get("shipped_to_stock") or 0),
                "sold": int(diag.get("total_sold") or 0),
                "fbs_sold": int(diag.get("fbs_dbs_sold") or 0),
                "buyer_returns_in_transit": int(
                    diag.get("buyer_reverse_in_transit") or 0
                ),
            }
        )
    if not recovered:
        return 0
    recovered.sort(
        key=lambda row: (
            -int(row.get("missing") or 0),
            str(row.get("product_title") or "").casefold(),
            str(row.get("barcode") or row.get("sku_id") or ""),
        )
    )
    result.rows[:] = recovered
    result.status["history_available"] = True
    result.status["history_authoritative"] = False
    result.status["history_zero_authoritative"] = False
    result.status["history_partial_verified"] = True
    result.status["history_candidate_rows"] = len(recovered)
    result.status["history_candidate_units"] = sum(
        int(row.get("missing") or 0) for row in recovered
    )
    original_error = str(result.status.get("history_error") or "")
    result.status["history_error"] = (
        f"{original_error}_partial_rows" if original_error else "partial_mapping_rows"
    )
    return len(recovered)


async def merge_flow_report(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    r75: Any,
    legacy: Any,
    identity: Any,
    seller_client: Any,
    cabinet_client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
) -> list[str]:
    product_rows = list(products)
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    language = str(getattr(seller_client, "language", "ru") or "ru")

    proxies: list[Any] = []
    try:
        (
            invoice_snapshot,
            proxies,
            invoice_source,
            invoice_cache_hit,
            r80_status,
        ) = await _invoice_snapshot(
            r67,
            r70,
            r71,
            r72,
            legacy,
            seller_client,
            cabinet_client,
            int(shop_id),
            language,
        )
        if _is_manager_history_client(seller_client):
            aux_snapshot, aux_cache_hit = await _load_manager_auxiliary_snapshot(
                r75,
                legacy,
                seller_client,
                int(shop_id),
            )
        else:
            aux_snapshot, aux_cache_hit = await r75.load_auxiliary_snapshot(
                legacy, seller_client, int(shop_id)
            )
    except Exception as error:  # noqa: BLE001 - all source failures fail closed
        source_failure = _source_failure_code(error)
        source_status = _error_status(error)
        scan_status.update(
            history_attempted=True,
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error=f"r80_source:{source_failure}",
            history_source_error=source_failure,
            history_source_error_source=str(getattr(error, "source", "") or ""),
            history_source_error_type=str(
                getattr(error, "error_type", "") or type(error).__name__
            ),
            history_source_error_status=int(source_status),
            history_formula_version=FORMULA_VERSION,
            history_mapping_strategy=MAPPING_STRATEGY,
        )
        legacy.LOGGER.warning(
            "R94.3 history source failed shop=%s source_error=%s",
            int(shop_id),
            source_failure,
        )
        return [str(value) for value in unavailable_filters]
    finally:
        for proxy in proxies:
            r72._apply_metrics(scan_status, proxy)

    if not _has_lines(invoice_snapshot):
        scan_status.update(r80_status)
        scan_status.update(
            history_attempted=True,
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="r80_invoice_lines_unavailable",
            history_formula_version=FORMULA_VERSION,
            history_mapping_strategy=MAPPING_STRATEGY,
            history_invoice_source=invoice_source,
            history_sku_diagnostics=[],
        )
        return [str(value) for value in unavailable_filters]

    seed = dict(aux_snapshot.status)
    seed.update(r80_status)
    seed.update(
        {
            "history_invoices": int(invoice_snapshot.accepted_records),
            "history_invoice_pages": int(invoice_snapshot.pages),
            "history_invoice_lines": int(invoice_snapshot.accepted_lines),
            "history_invoice_detail_calls": int(invoice_snapshot.detail_calls),
            "history_invoice_cache_hit": bool(invoice_cache_hit),
            "history_aux_cache_hit": bool(aux_cache_hit),
            "history_invoice_source": invoice_source,
        }
    )
    movement_complete = bool(invoice_snapshot.complete and aux_snapshot.complete)
    result = r75.reconcile_flow(
        legacy,
        r70,
        identity,
        product_rows,
        invoice_snapshot.invoices,
        aux_snapshot.returns,
        aux_snapshot.fbs_orders,
        aux_snapshot.finance_orders,
        shop_id=int(shop_id),
        language=language,
        movement_complete=movement_complete,
        catalog_complete=catalog_complete,
        status_seed=seed,
    )
    recovered_partial = _recover_partial_rows(
        legacy,
        result,
        product_rows,
        language,
    )
    result.status["history_formula_version"] = FORMULA_VERSION
    result.status["history_mapping_strategy"] = MAPPING_STRATEGY
    result.status["history_invoice_source"] = invoice_source
    result.status["history_r80_partial_rows_recovered"] = int(recovered_partial)
    result.status.update(r80_status)
    scan_status.update(result.status)

    can_merge = bool(
        result.status.get("history_authoritative")
        or (result.status.get("history_partial_verified") and result.rows)
    )
    if not can_merge:
        return [str(value) for value in unavailable_filters]

    cleared_rows, cleared_units = r70._clear_stale_calculated_missing(merged)
    r70._merge_authoritative_rows(result, merged, row_key)
    scan_status["history_stale_calculated_rows_cleared"] = int(cleared_rows)
    scan_status["history_stale_calculated_units_cleared"] = int(cleared_units)
    scan_status["history_authoritative_merge"] = (
        "replace_nonofficial_not_max"
        if result.status.get("history_authoritative")
        else "partial_positive_candidates_only"
    )
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = bool(
        "manager_cabinet" in invoice_source
    )
    legacy.LOGGER.info(
        "R80 FBO flow shop=%s invoice_source=%s invoices=%s lines=%s "
        "shipped_skus=%s shipped_units=%s ledger_rows=%s candidates=%s "
        "partial_recovered=%s invoice_unmapped=%s outbound_unmapped=%s "
        "history_error=%s authoritative=%s partial=%s",
        int(shop_id),
        invoice_source,
        int(invoice_snapshot.accepted_records),
        int(invoice_snapshot.accepted_lines),
        int(result.status.get("history_flow_shipped_skus") or 0),
        int(result.status.get("history_flow_shipped_units") or 0),
        int(result.status.get("history_diagnostic_rows") or 0),
        int(result.status.get("history_candidate_rows") or 0),
        int(recovered_partial),
        int(result.status.get("history_flow_invoice_unmapped_lines") or 0),
        int(result.status.get("history_flow_unmapped_outbound") or 0),
        str(result.status.get("history_error") or "none"),
        bool(result.status.get("history_authoritative")),
        bool(result.status.get("history_partial_verified")),
    )
    return []
