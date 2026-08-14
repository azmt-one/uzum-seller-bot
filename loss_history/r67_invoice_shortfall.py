from __future__ import annotations

import asyncio
import logging
import math
import time
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Any

LOGGER = logging.getLogger(__name__)
RESORT_WINDOW_DAYS = 60
RESORT_WINDOW_SECONDS = RESORT_WINDOW_DAYS * 86_400


@dataclass(frozen=True)
class _InvoiceSnapshot:
    invoices: tuple[dict[str, Any], ...]
    complete: bool
    pages: int
    headers: int
    details: int


_CACHE: dict[tuple[str, str, int, int, str], tuple[float, _InvoiceSnapshot]] = {}
_LOCKS: dict[tuple[str, str, int, int, str], asyncio.Lock] = {}


def _status(legacy: Any, source: Mapping[str, Any]) -> str:
    return legacy._status_code(
        legacy._first(source, "invoiceStatus", "status", "state")
    )


def _accepted_header(legacy: Any, record: Mapping[str, Any]) -> bool:
    header = legacy._first(record, "header", "inv")
    source = header if isinstance(header, Mapping) else record
    return _status(legacy, source) == "ACCEPTED"


def _event_time(legacy: Any, record: Mapping[str, Any]) -> float | None:
    header = legacy._first(record, "header", "inv")
    source = header if isinstance(header, Mapping) else record
    for name in (
        "dateAccepted",
        "acceptedDate",
        "acceptedAt",
        "updatedAt",
        "dateUpdated",
        "dateCreated",
        "createdAt",
    ):
        value = legacy._first(source, name)
        parsed = legacy._timestamp(value)
        if parsed is not None:
            return parsed
    return None


def _invoice_label(legacy: Any, record: Mapping[str, Any]) -> str:
    header = legacy._first(record, "header", "inv")
    source = header if isinstance(header, Mapping) else record
    value = legacy._first(
        source,
        "invoiceNumber",
        "number",
        "invoiceId",
        "id",
    )
    return str(value or "").strip()[:80]


def _stable_group_key(legacy: Any, item: Mapping[str, Any]) -> str:
    sku = legacy._identifier(legacy._first(item, "skuId", "sku_id", "id"))
    if sku:
        return f"sku:{sku}"
    barcode = legacy._identifier(legacy._first(item, "barcode", "barCode"))
    if barcode:
        return f"barcode:{barcode}"
    seller = legacy._normal_text(
        legacy._first(item, "sellerItemCode", "seller_item_code", "article")
    )
    if seller:
        return f"seller:{seller}"
    return ""


def _metadata_from_item(legacy: Any, item: Mapping[str, Any]) -> dict[str, Any]:
    return {
        "sku_id": legacy._identifier(legacy._first(item, "skuId", "sku_id", "id")),
        "barcode": legacy._identifier(legacy._first(item, "barcode", "barCode")),
        "seller_item_code": str(
            legacy._first(item, "sellerItemCode", "seller_item_code", "article")
            or ""
        ),
        "sku_title": str(
            legacy._first(item, "skuTitle", "sku_title", "skuCharValue") or ""
        ),
        "sku_full_title": str(
            legacy._first(item, "skuFullTitle", "sku_full_title", "skuTitle")
            or ""
        ),
        "product_id": legacy._identifier(
            legacy._first(item, "productId", "product_id")
        ),
        "product_title": str(
            legacy._first(item, "productTitle", "product_title") or ""
        ),
        "price": float(legacy._number(item, "purchasePrice", "price") or 0),
    }


def _merge_metadata(target: dict[str, Any], source: Mapping[str, Any]) -> None:
    for field in (
        "product_id",
        "product_title",
        "sku_id",
        "sku_title",
        "sku_full_title",
        "barcode",
        "seller_item_code",
        "price",
        "commission",
    ):
        value = source.get(field)
        if target.get(field) in (None, "", "—", 0, 0.0) and value not in (
            None,
            "",
            "—",
        ):
            target[field] = value


def _cache_key(legacy: Any, client: Any, cabinet_client: Any, shop_id: int, max_pages: int, language: str) -> tuple[str, str, int, int, str]:
    return (
        legacy._client_scope(client),
        legacy._client_scope(cabinet_client) if cabinet_client is not None else "none",
        int(shop_id),
        int(max_pages),
        str(language or "ru").lower(),
    )


def _cache_get(legacy: Any, key: tuple[str, str, int, int, str]) -> _InvoiceSnapshot | None:
    value = _CACHE.get(key)
    if value is None:
        return None
    created, snapshot = value
    ttl = int(getattr(legacy, "HISTORY_CACHE_TTL_SECONDS", 21_600) or 0)
    if ttl <= 0 or time.monotonic() - created > ttl:
        _CACHE.pop(key, None)
        return None
    return snapshot


def _cache_put(legacy: Any, key: tuple[str, str, int, int, str], snapshot: _InvoiceSnapshot) -> None:
    ttl = int(getattr(legacy, "HISTORY_CACHE_TTL_SECONDS", 21_600) or 0)
    if ttl <= 0:
        return
    _CACHE[key] = (time.monotonic(), snapshot)
    limit = int(getattr(legacy, "HISTORY_CACHE_MAX_ENTRIES", 32) or 32)
    while len(_CACHE) > max(1, limit):
        oldest = min(_CACHE, key=lambda item: _CACHE[item][0])
        _CACHE.pop(oldest, None)
        _LOCKS.pop(oldest, None)


async def _load_invoice_snapshot(
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
    language: str,
    cabinet_client: Any | None,
) -> _InvoiceSnapshot:
    source = cabinet_client or client

    async def page_request(*, page: int, size: int) -> Any:
        request = lambda: source.get_seller_invoices(
            int(shop_id),
            page=page,
            size=size,
            language=language,
        )
        if cabinet_client is not None:
            return await legacy._cabinet_call(request)
        return await request()

    headers, truncated, pages = await legacy._load_pages(
        page_request,
        page_size=int(getattr(legacy, "HISTORY_INVOICE_PAGE_SIZE", 200)),
        max_pages=int(max_pages),
    )
    accepted_headers = [
        dict(row)
        for row in headers
        if isinstance(row, Mapping)
        and _status(legacy, row) == "ACCEPTED"
    ]

    async def detail_request(invoice_id: int) -> Any:
        request = lambda: source.get_fbo_invoice_products(
            int(shop_id),
            int(invoice_id),
            language=language,
        )
        if cabinet_client is not None:
            return await legacy._cabinet_call(request)
        return await request()

    details, detail_count = await legacy._load_details(
        accepted_headers,
        detail_request,
        id_names=("id", "invoiceId"),
    )
    return _InvoiceSnapshot(
        invoices=tuple(dict(row) for row in details),
        complete=not bool(truncated),
        pages=int(pages),
        headers=len(accepted_headers),
        details=int(detail_count),
    )


async def load_invoice_shortfall_snapshot(
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
    language: str,
    cabinet_client: Any | None,
) -> tuple[_InvoiceSnapshot, bool]:
    key = _cache_key(legacy, client, cabinet_client, shop_id, max_pages, language)
    cached = _cache_get(legacy, key)
    if cached is not None:
        return cached, True
    lock = _LOCKS.setdefault(key, asyncio.Lock())
    async with lock:
        cached = _cache_get(legacy, key)
        if cached is not None:
            return cached, True
        snapshot = await _load_invoice_snapshot(
            legacy,
            client,
            int(shop_id),
            max_pages=max_pages,
            language=language,
            cabinet_client=cabinet_client,
        )
        _cache_put(legacy, key, snapshot)
        return snapshot, False


def reconcile_invoice_shortfalls(
    legacy: Any,
    identity: Mapping[str, Any],
    products: Iterable[Any],
    invoices: Iterable[Mapping[str, Any]],
    *,
    shop_id: int,
    language: str = "ru",
    movement_complete: bool = True,
    catalog_complete: bool = True,
    status_seed: Mapping[str, Any] | None = None,
) -> Any:
    """Reconstruct unresolved FBO intake shortages from individual invoices.

    Unlike the R65/R66 lifetime balance, an old shortage is not offset by
    today's stock or a later unrelated supply.  For each ACCEPTED FBO invoice:
      * partial acceptance contributes quantityToStock - quantityAccepted;
      * a fully rejected line is matched against fully accepted lines for the
        same SKU inside a symmetric 60-day re-sort window;
      * only the unmatched remainder is reported.
    """

    product_rows = [item for item in products if isinstance(item, dict)]
    invoice_rows = [dict(item) for item in invoices if isinstance(item, Mapping)]
    catalog, alias_index, duplicate_conflicts = identity["catalog"](
        product_rows, language=language
    )
    resolve = identity["resolve"]
    invoice_items = identity["invoice_items"]

    events: defaultdict[str, list[dict[str, Any]]] = defaultdict(list)
    metadata: dict[str, dict[str, Any]] = {}
    unmapped = 0
    ambiguous = 0
    invalid = 0
    missing_dates = 0
    accepted_records = 0
    accepted_lines = 0
    samples: list[str] = []

    for record in invoice_rows:
        if not _accepted_header(legacy, record):
            continue
        accepted_records += 1
        event_time = _event_time(legacy, record)
        invoice_label = _invoice_label(legacy, record)
        for raw_item in invoice_items(record):
            item = dict(raw_item)
            to_stock = legacy._quantity(
                item,
                "quantityToStock",
                "quantity_to_stock",
                "toStock",
            )
            accepted = legacy._quantity(item, "quantityAccepted")
            if to_stock is None or accepted is None:
                invalid += 1
                continue
            if to_stock < 0 or accepted < 0 or accepted > to_stock:
                invalid += 1
                continue
            if to_stock <= 0:
                continue
            accepted_lines += 1
            resolved, is_ambiguous = resolve(item, alias_index)
            if is_ambiguous:
                ambiguous += 1
            stable = _stable_group_key(legacy, item)
            key = resolved or stable
            if not key:
                unmapped += 1
                if len(samples) < 8:
                    samples.append(
                        f"invoice={invoice_label or 'unknown'},title={str(legacy._first(item, 'skuTitle', 'skuFullTitle') or '')[:80]}"
                    )
                continue
            if event_time is None:
                missing_dates += 1
            source_meta = _metadata_from_item(legacy, item)
            if resolved and resolved in catalog:
                catalog_meta = dict(catalog[resolved])
                source_meta.update(
                    {
                        "product_id": catalog_meta.get("product_id") or source_meta.get("product_id"),
                        "product_title": catalog_meta.get("product_title") or source_meta.get("product_title"),
                        "sku_id": catalog_meta.get("sku_id") or source_meta.get("sku_id"),
                        "sku_title": catalog_meta.get("sku_title") or source_meta.get("sku_title"),
                        "sku_full_title": catalog_meta.get("sku_full_title") or source_meta.get("sku_full_title"),
                        "barcode": catalog_meta.get("barcode") or source_meta.get("barcode"),
                        "seller_item_code": catalog_meta.get("seller_item_code") or source_meta.get("seller_item_code"),
                        "price": catalog_meta.get("price") or source_meta.get("price"),
                        "commission": catalog_meta.get("commission"),
                    }
                )
            current_meta = metadata.setdefault(key, {})
            _merge_metadata(current_meta, source_meta)
            events[key].append(
                {
                    "time": event_time,
                    "invoice": invoice_label,
                    "to_stock": int(to_stock),
                    "accepted": int(accepted),
                }
            )

    rows: list[dict[str, Any]] = []
    total_partial = 0
    total_rejected = 0
    total_resorted = 0
    total_unresolved_reject = 0
    missing_date_rejects = 0

    for key, lines in events.items():
        lines.sort(
            key=lambda row: (
                float(row["time"]) if row.get("time") is not None else math.inf,
                str(row.get("invoice") or ""),
            )
        )
        partial_units = 0
        full_rejects: list[dict[str, Any]] = []
        full_accepts: list[dict[str, Any]] = []
        to_stock_total = 0
        accepted_total = 0
        invoice_numbers: list[str] = []
        for line in lines:
            to_stock = int(line["to_stock"])
            accepted = int(line["accepted"])
            to_stock_total += to_stock
            accepted_total += accepted
            number = str(line.get("invoice") or "")
            if number and number not in invoice_numbers:
                invoice_numbers.append(number)
            if accepted == to_stock:
                full_accepts.append({**line, "available": accepted})
            elif accepted == 0:
                full_rejects.append(dict(line))
                total_rejected += to_stock
            else:
                shortfall = to_stock - accepted
                partial_units += shortfall
                total_partial += shortfall

        recovered = 0
        unresolved_reject = 0
        for rejected in full_rejects:
            remaining = int(rejected["to_stock"])
            rejected_time = rejected.get("time")
            if rejected_time is None:
                missing_date_rejects += remaining
                unresolved_reject += remaining
                continue
            candidates = sorted(
                full_accepts,
                key=lambda accepted: (
                    abs(float(accepted["time"]) - float(rejected_time))
                    if accepted.get("time") is not None
                    else math.inf,
                    float(accepted["time"])
                    if accepted.get("time") is not None
                    else math.inf,
                ),
            )
            for accepted_line in candidates:
                accepted_time = accepted_line.get("time")
                available = int(accepted_line.get("available") or 0)
                if available <= 0 or accepted_time is None:
                    continue
                if abs(float(accepted_time) - float(rejected_time)) > RESORT_WINDOW_SECONDS:
                    continue
                take = min(remaining, available)
                if take <= 0:
                    continue
                remaining -= take
                accepted_line["available"] = available - take
                recovered += take
                if remaining <= 0:
                    break
            unresolved_reject += max(0, remaining)

        total_resorted += recovered
        total_unresolved_reject += unresolved_reject
        missing = partial_units + unresolved_reject
        if missing <= 0:
            continue
        item = dict(metadata.get(key) or {})
        item.update(
            {
                "sku_key": key,
                "missing": int(missing),
                "defected": 0,
                "confirmed_loss": False,
                "claim_eligible": bool(movement_complete),
                "reconciliation_complete": bool(movement_complete),
                "evidence_level": "fbo_invoice_shortfall",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "INVOICE_SHORTFALL"],
                "loss_all_time": True,
                "loss_only": True,
                "invoiced_to_stock": int(to_stock_total),
                "invoice_accepted": int(accepted_total),
                "invoice_partial_shortfall": int(partial_units),
                "invoice_full_reject_units": int(sum(int(x["to_stock"]) for x in full_rejects)),
                "invoice_resort_recovered": int(recovered),
                "invoice_unresolved_reject": int(unresolved_reject),
                "invoice_numbers": invoice_numbers[:25],
                # Legacy report columns remain meaningful enough for existing
                # workbook renderers, but are no longer the loss formula.
                "accepted": int(accepted_total),
                "accounted": int(accepted_total + recovered),
                "gap": int(missing),
            }
        )
        rows.append(item)

    inputs_complete = bool(movement_complete)
    mapping_complete = bool(unmapped == 0 and ambiguous == 0 and invalid == 0)
    authoritative = bool(inputs_complete and mapping_complete)
    if not movement_complete:
        error = "invoice_history_incomplete"
    elif invalid:
        error = "invalid_invoice_quantity"
    elif ambiguous:
        error = "invoice_sku_mapping_ambiguous"
    elif unmapped:
        error = "invoice_sku_mapping_incomplete"
    else:
        error = ""
    if not authoritative:
        rows = []

    rows.sort(
        key=lambda row: (
            -int(row.get("missing") or 0),
            str(row.get("product_title") or row.get("sku_title") or "").casefold(),
            str(row.get("sku_id") or row.get("barcode") or ""),
        )
    )
    status = dict(status_seed or {})
    status.update(
        history_attempted=True,
        history_sources_loaded=bool(movement_complete),
        history_catalog_complete=bool(catalog_complete),
        history_available=authoritative,
        history_authoritative=authoritative,
        history_zero_authoritative=authoritative,
        history_model_supported=True,
        history_error=error,
        history_shop_id=int(shop_id),
        history_formula_version=9,
        history_mapping_strategy="r67_invoice_shortfall_resort_window",
        history_resort_window_days=RESORT_WINDOW_DAYS,
        history_current_products=len(product_rows),
        history_current_skus=len(catalog),
        history_catalog_duplicate_conflicts=duplicate_conflicts,
        history_invoice_records=accepted_records,
        history_invoice_lines=accepted_lines,
        history_invoice_unmapped_lines=unmapped,
        history_invoice_ambiguous_lines=ambiguous,
        history_invoice_invalid_lines=invalid,
        history_invoice_missing_dates=missing_dates,
        history_invoice_mapping_samples=samples,
        history_invoice_partial_shortfall_units=total_partial,
        history_invoice_full_reject_units=total_rejected,
        history_invoice_resort_recovered_units=total_resorted,
        history_invoice_unresolved_reject_units=total_unresolved_reject,
        history_invoice_undated_reject_units=missing_date_rejects,
        history_candidate_rows=len(rows),
        history_candidate_units=sum(int(row.get("missing") or 0) for row in rows),
    )
    return legacy.HistoricalLossResult(rows, status)


async def load_invoice_shortfall_losses(
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    *,
    max_pages: int | None = None,
    catalog_complete: bool = True,
    cabinet_client: Any | None = None,
) -> Any:
    product_rows = list(products)
    language = str(getattr(client, "language", "ru") or "ru")
    pages_limit = int(
        max_pages
        if max_pages is not None
        else getattr(legacy, "HISTORY_MAX_PAGES", 100)
    )
    try:
        snapshot, cache_hit = await load_invoice_shortfall_snapshot(
            legacy,
            client,
            int(shop_id),
            max_pages=pages_limit,
            language=language,
            cabinet_client=cabinet_client,
        )
    except Exception as error:  # noqa: BLE001 - external source must fail closed
        LOGGER.warning(
            "R67 invoice shortfall source unavailable shop=%s error_type=%s",
            shop_id,
            type(error).__name__,
        )
        return legacy.HistoricalLossResult(
            [],
            {
                "history_attempted": True,
                "history_available": False,
                "history_authoritative": False,
                "history_zero_authoritative": False,
                "history_error": f"invoice_history:{type(error).__name__}",
                "history_formula_version": 9,
                "history_mapping_strategy": "r67_invoice_shortfall_resort_window",
                "history_cache_hit": False,
                "history_candidate_rows": 0,
                "history_candidate_units": 0,
            },
        )

    seed = {
        "history_invoices": snapshot.headers,
        "history_invoice_details": snapshot.details,
        "history_invoice_pages": snapshot.pages,
        "history_truncated": not snapshot.complete,
        "history_cache_hit": cache_hit,
    }
    result = reconcile_invoice_shortfalls(
        legacy,
        identity,
        product_rows,
        snapshot.invoices,
        shop_id=int(shop_id),
        language=language,
        movement_complete=snapshot.complete,
        catalog_complete=catalog_complete,
        status_seed=seed,
    )
    result.status["history_cache_hit"] = cache_hit
    LOGGER.info(
        "R67 invoice shortfall completed shop=%s invoices=%s rows=%s units=%s "
        "partial=%s rejected=%s resorted=%s unresolved_reject=%s authoritative=%s",
        shop_id,
        snapshot.headers,
        len(result.rows),
        sum(int(row.get("missing") or 0) for row in result.rows),
        int(result.status.get("history_invoice_partial_shortfall_units") or 0),
        int(result.status.get("history_invoice_full_reject_units") or 0),
        int(result.status.get("history_invoice_resort_recovered_units") or 0),
        int(result.status.get("history_invoice_unresolved_reject_units") or 0),
        bool(result.status.get("history_authoritative")),
    )
    return result


def _merge_result_rows(
    result: Any,
    merged: dict[str, dict[str, Any]],
    row_key: Any,
) -> None:
    for source in result.rows:
        row = dict(source)
        key = row_key(row)
        current = merged.get(key)
        if current is None:
            merged[key] = row
            continue
        invoice_gap = int(row.get("missing") or 0)
        current_gap = int(current.get("missing") or 0)
        current_evidence = str(
            current.get("missing_source") or current.get("data_source") or ""
        )
        current["invoice_shortfall_missing"] = invoice_gap
        for field in (
            "invoiced_to_stock",
            "invoice_accepted",
            "invoice_partial_shortfall",
            "invoice_full_reject_units",
            "invoice_resort_recovered",
            "invoice_unresolved_reject",
            "invoice_numbers",
        ):
            current[field] = row.get(field)
        # A positive official quantityMissing remains first-class evidence.
        # Otherwise the historical invoice event is the authoritative all-time
        # source and must not be reduced by today's aggregate stock balance.
        official = current_evidence in {"seller_openapi", "manager_cabinet"}
        if not official and invoice_gap > current_gap:
            preserved_defected = int(current.get("defected") or 0)
            preserved_defected_source = current.get("defected_source")
            for field, value in row.items():
                current[field] = value
            if preserved_defected > int(current.get("defected") or 0):
                current["defected"] = preserved_defected
                current["defected_source"] = preserved_defected_source
        filters = list(current.get("source_filters") or [])
        for marker in ("HISTORICAL_FBO", "INVOICE_SHORTFALL"):
            if marker not in filters:
                filters.append(marker)
        current["source_filters"] = filters


async def merge_invoice_shortfall_fallback(
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    catalog_complete: bool = True,
    cabinet_client: Any | None = None,
) -> Any:
    result = await load_invoice_shortfall_losses(
        legacy,
        identity,
        client,
        int(shop_id),
        products,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )
    scan_status.update(result.status)
    if not result.status.get("history_authoritative"):
        return result
    _merge_result_rows(result, merged, row_key)
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = False
    return result


async def merge_invoice_shortfall_report(
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Iterable[str],
    cabinet_client: Any | None = None,
) -> list[str]:
    remaining = [str(value) for value in unavailable_filters]
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    result = await merge_invoice_shortfall_fallback(
        legacy,
        identity,
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )
    usable = bool(result.status.get("history_authoritative"))
    return [] if usable else remaining
