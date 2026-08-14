from __future__ import annotations

"""R71 Seller OpenAPI invoice-product source for historical FBO losses.

Live shop 41000 proved that ``GET /v1/shop/{shop}/invoice`` returns invoice
headers and does not guarantee embedded SKU rows.  R70 incorrectly treated the
header page as a full invoice DTO and therefore failed closed with
``invoice_full_dto_missing_sku_lines``.

R71 keeps the R70 event reconciler and authoritative merge rules, but fixes the
source contract:

* paginate invoice headers with the hardened R70 pagination rules;
* use embedded SKU rows when an endpoint actually provides them;
* otherwise resolve each ACCEPTED invoice through the Seller OpenAPI
  ``/v1/shop/{shop}/invoice/products?invoiceId=...`` endpoint;
* never use the manager-cabinet invoice-product response for production loss
  quantities;
* fail closed on a missing invoice id, failed detail request, empty detail,
  duplicate conflict, repeated page, wrong shop scope, or incomplete history.
"""

import asyncio
import time
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Any

FORMULA_VERSION = 13
MAPPING_STRATEGY = "r71_seller_invoice_headers_plus_product_details"
SOURCE_NAME = "seller_openapi_invoice_headers_plus_products"
DETAIL_CONCURRENCY_FALLBACK = 3


@dataclass(frozen=True)
class InvoiceProductSnapshot:
    invoices: tuple[dict[str, Any], ...]
    complete: bool
    pages: int
    accepted_records: int
    accepted_lines: int
    embedded_records: int
    detail_calls: int
    detail_records: int
    empty_detail_records: int
    missing_invoice_ids: int
    wrong_shop_records: int
    duplicate_records: int
    conflicting_duplicates: int
    repeated_pages: int
    pagination_metadata_pages: int
    pagination_probe_pages: int


_CacheKey = tuple[str, int, int, str]
_CACHE: dict[_CacheKey, tuple[float, InvoiceProductSnapshot]] = {}
_LOCKS: dict[_CacheKey, asyncio.Lock] = {}


class InvoiceProductSourceError(RuntimeError):
    def __init__(self, code: str, *, error_type: str = "") -> None:
        self.code = str(code or "invoice_products_error")
        self.error_type = str(error_type or "")
        super().__init__(self.code)


def clear_cache() -> None:
    _CACHE.clear()
    _LOCKS.clear()


def _cache_key(
    legacy: Any,
    client: Any,
    shop_id: int,
    max_pages: int,
    language: str,
) -> _CacheKey:
    return (
        legacy._client_scope(client),
        int(shop_id),
        int(max_pages),
        str(language or "ru").lower(),
    )


def _cache_get(legacy: Any, key: _CacheKey) -> InvoiceProductSnapshot | None:
    value = _CACHE.get(key)
    if value is None:
        return None
    created, snapshot = value
    ttl = int(getattr(legacy, "HISTORY_CACHE_TTL_SECONDS", 21_600) or 0)
    if ttl <= 0 or time.monotonic() - created > ttl:
        _CACHE.pop(key, None)
        return None
    return snapshot


def _cache_put(legacy: Any, key: _CacheKey, snapshot: InvoiceProductSnapshot) -> None:
    ttl = int(getattr(legacy, "HISTORY_CACHE_TTL_SECONDS", 21_600) or 0)
    if ttl <= 0:
        return
    _CACHE[key] = (time.monotonic(), snapshot)
    limit = int(getattr(legacy, "HISTORY_CACHE_MAX_ENTRIES", 32) or 32)
    while len(_CACHE) > max(1, limit):
        oldest = min(_CACHE, key=lambda item: _CACHE[item][0])
        _CACHE.pop(oldest, None)
        _LOCKS.pop(oldest, None)


def _mapping_rows(value: Any) -> list[dict[str, Any]]:
    if isinstance(value, Mapping):
        return [dict(value)]
    if isinstance(value, (list, tuple)):
        return [dict(row) for row in value if isinstance(row, Mapping)]
    return []


def _item_identity(legacy: Any, row: Mapping[str, Any]) -> tuple[str, ...]:
    values = (
        legacy._first(row, "skuId", "sku_id", "id"),
        legacy._first(row, "barcode", "barCode"),
        legacy._first(row, "sellerItemCode", "seller_item_code", "article"),
        legacy._first(row, "skuTitle", "skuFullTitle", "title"),
        legacy._first(row, "quantityToStock", "toStock", "quantity"),
        legacy._first(row, "quantityAccepted", "acceptedQuantity", "accepted"),
    )
    return tuple(str(value or "") for value in values)


def _extract_detail_items(r70: Any, legacy: Any, payload: Any) -> list[dict[str, Any]]:
    """Read only known invoice/product/SKU envelopes from the detail payload."""

    queue: list[tuple[Any, int]] = [(payload, 0)]
    seen_objects: set[int] = set()
    seen_items: set[tuple[str, ...]] = set()
    out: list[dict[str, Any]] = []

    while queue:
        current, depth = queue.pop(0)
        if depth > 6:
            continue
        if isinstance(current, (list, tuple)):
            for value in current:
                if isinstance(value, (Mapping, list, tuple)):
                    queue.append((value, depth + 1))
            continue
        if not isinstance(current, Mapping):
            continue
        marker = id(current)
        if marker in seen_objects:
            continue
        seen_objects.add(marker)

        extracted = r70._extract_invoice_items(legacy, current)
        for raw in extracted:
            if not isinstance(raw, Mapping):
                continue
            row = dict(raw)
            identity = _item_identity(legacy, row)
            if identity in seen_items:
                continue
            seen_items.add(identity)
            out.append(row)

        # Only traverse known response envelopes.  Do not recursively treat
        # arbitrary mappings or generic ids as SKU rows.
        for key in (
            "payload",
            "data",
            "content",
            "result",
            "invoice",
            "invoiceProducts",
            "products",
            "productList",
            "productForInvoiceDto",
            "productForInvoiceDtoList",
            "items",
            "skuForInvoiceDtoList",
            "skuList",
            "skus",
        ):
            nested = legacy._first(current, key)
            if isinstance(nested, (Mapping, list, tuple)):
                queue.append((nested, depth + 1))

    return out


def _invoice_id(legacy: Any, header: Mapping[str, Any]) -> int | None:
    helper = getattr(legacy, "_row_id", None)
    if callable(helper):
        value = helper(header, "id", "invoiceId")
        if value is not None:
            return int(value)
    raw = legacy._first(header, "id", "invoiceId")
    if raw is None or isinstance(raw, bool):
        return None
    try:
        value = int(raw)
    except (TypeError, ValueError, OverflowError):
        return None
    return value if value >= 0 else None


async def _load_snapshot(
    r67: Any,
    r70: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
) -> InvoiceProductSnapshot:
    accepted_headers: list[dict[str, Any]] = []
    embedded_by_invoice: dict[str, list[dict[str, Any]]] = {}
    seen_records: dict[str, dict[str, Any]] = {}
    seen_page_fingerprints: set[tuple[str, ...]] = set()
    pages = 0
    wrong_shop = 0
    duplicates = 0
    conflicting_duplicates = 0
    repeated_pages = 0
    metadata_pages = 0
    probe_pages = 0
    truncated = True

    for page in range(int(max_pages)):
        payload = await client.get_seller_invoices(
            int(shop_id), page=int(page), size=int(r70.PAGE_SIZE)
        )
        page_rows = legacy._top_rows(payload)
        pages += 1
        if not page_rows:
            truncated = False
            break

        fingerprint = r70._page_fingerprint(legacy, page_rows)
        if fingerprint and fingerprint in seen_page_fingerprints:
            repeated_pages += 1
            break
        if fingerprint:
            seen_page_fingerprints.add(fingerprint)

        for raw in page_rows:
            if not isinstance(raw, Mapping):
                continue
            header = dict(raw)
            key = r70._invoice_key(legacy, header)
            previous = seen_records.get(key)
            if previous is not None:
                duplicates += 1
                if previous != header:
                    conflicting_duplicates += 1
                continue
            seen_records[key] = header

            record_shop = r70._record_shop_id(legacy, header)
            if record_shop is not None and int(record_shop) != int(shop_id):
                wrong_shop += 1
                continue
            if r70._status(r67, legacy, header) != "ACCEPTED":
                continue

            accepted_headers.append(header)
            embedded = r70._extract_invoice_items(legacy, header)
            if embedded:
                embedded_by_invoice[key] = embedded

        has_more = legacy._pagination_has_more(
            payload, page=int(page), loaded_rows=len(seen_records)
        )
        if has_more is False:
            metadata_pages += 1
            truncated = False
            break
        if has_more is True:
            metadata_pages += 1
            continue
        probe_pages += 1
    else:
        truncated = True

    # Source-page correctness is evaluated before detail enrichment.  We still
    # load details when possible so diagnostics show the exact failed stage.
    base_complete = bool(
        not truncated
        and repeated_pages == 0
        and conflicting_duplicates == 0
        and wrong_shop == 0
    )

    concurrency = max(
        1,
        min(
            6,
            int(
                getattr(
                    legacy,
                    "HISTORY_DETAIL_CONCURRENCY",
                    DETAIL_CONCURRENCY_FALLBACK,
                )
                or DETAIL_CONCURRENCY_FALLBACK
            ),
        ),
    )
    semaphore = asyncio.Semaphore(concurrency)
    detail_calls = 0
    detail_records = 0
    empty_details = 0
    missing_ids = 0
    embedded_records = 0

    async def enrich(header: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]], bool]:
        nonlocal detail_calls, detail_records, empty_details, missing_ids, embedded_records
        key = r70._invoice_key(legacy, header)
        embedded = embedded_by_invoice.get(key)
        if embedded:
            embedded_records += 1
            return header, [dict(row) for row in embedded], False

        invoice_id = _invoice_id(legacy, header)
        if invoice_id is None:
            missing_ids += 1
            return header, [], False

        async with semaphore:
            detail_calls += 1
            try:
                detail = await client.get_fbo_invoice_products(
                    int(shop_id), int(invoice_id)
                )
            except Exception as error:  # noqa: BLE001 - external source
                raise InvoiceProductSourceError(
                    "invoice_products_request_failed",
                    error_type=type(error).__name__,
                ) from error

        items = _extract_detail_items(r70, legacy, detail)
        if not items:
            empty_details += 1
            return header, [], True
        detail_records += 1
        return header, items, True

    enriched: list[dict[str, Any]] = []
    if accepted_headers:
        resolved = await asyncio.gather(*(enrich(header) for header in accepted_headers))
        for header, items, _from_detail in resolved:
            enriched.append({"header": header, "_r70_items": items})

    accepted_lines = sum(len(row.get("_r70_items") or []) for row in enriched)
    complete = bool(
        base_complete
        and missing_ids == 0
        and empty_details == 0
        and accepted_lines > 0 if accepted_headers else base_complete
    )

    return InvoiceProductSnapshot(
        invoices=tuple(enriched),
        complete=complete,
        pages=int(pages),
        accepted_records=len(accepted_headers),
        accepted_lines=int(accepted_lines),
        embedded_records=int(embedded_records),
        detail_calls=int(detail_calls),
        detail_records=int(detail_records),
        empty_detail_records=int(empty_details),
        missing_invoice_ids=int(missing_ids),
        wrong_shop_records=int(wrong_shop),
        duplicate_records=int(duplicates),
        conflicting_duplicates=int(conflicting_duplicates),
        repeated_pages=int(repeated_pages),
        pagination_metadata_pages=int(metadata_pages),
        pagination_probe_pages=int(probe_pages),
    )


async def load_snapshot(
    r67: Any,
    r70: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
    language: str,
) -> tuple[InvoiceProductSnapshot, bool]:
    key = _cache_key(legacy, client, shop_id, max_pages, language)
    cached = _cache_get(legacy, key)
    if cached is not None:
        return cached, True
    lock = _LOCKS.setdefault(key, asyncio.Lock())
    async with lock:
        cached = _cache_get(legacy, key)
        if cached is not None:
            return cached, True
        snapshot = await _load_snapshot(
            r67,
            r70,
            legacy,
            client,
            int(shop_id),
            max_pages=int(max_pages),
        )
        _cache_put(legacy, key, snapshot)
        return snapshot, False


async def load_invoice_product_losses(
    r67: Any,
    r70: Any,
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    *,
    max_pages: int | None = None,
    catalog_complete: bool = True,
) -> Any:
    product_rows = list(products)
    language = str(getattr(client, "language", "ru") or "ru")
    pages_limit = int(
        max_pages
        if max_pages is not None
        else getattr(legacy, "HISTORY_MAX_PAGES", 100)
    )

    try:
        snapshot, cache_hit = await load_snapshot(
            r67,
            r70,
            legacy,
            client,
            int(shop_id),
            max_pages=pages_limit,
            language=language,
        )
    except InvoiceProductSourceError as error:
        legacy.LOGGER.warning(
            "R71 invoice products unavailable shop=%s code=%s error_type=%s",
            int(shop_id),
            error.code,
            error.error_type or "none",
        )
        return legacy.HistoricalLossResult(
            [],
            {
                "history_attempted": True,
                "history_available": False,
                "history_authoritative": False,
                "history_zero_authoritative": False,
                "history_error": (
                    f"invoice_products:{error.error_type}"
                    if error.error_type
                    else error.code
                ),
                "history_formula_version": FORMULA_VERSION,
                "history_mapping_strategy": MAPPING_STRATEGY,
                "history_invoice_source": SOURCE_NAME,
                "history_cache_hit": False,
                "history_candidate_rows": 0,
                "history_candidate_units": 0,
                "history_manager_invoice_detail_calls": 0,
            },
        )
    except Exception as error:  # noqa: BLE001 - external source must fail closed
        legacy.LOGGER.warning(
            "R71 invoice history unavailable shop=%s error_type=%s",
            int(shop_id),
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
                "history_formula_version": FORMULA_VERSION,
                "history_mapping_strategy": MAPPING_STRATEGY,
                "history_invoice_source": SOURCE_NAME,
                "history_cache_hit": False,
                "history_candidate_rows": 0,
                "history_candidate_units": 0,
                "history_manager_invoice_detail_calls": 0,
            },
        )

    seed = {
        "history_invoices": snapshot.accepted_records,
        "history_invoice_pages": snapshot.pages,
        "history_truncated": not snapshot.complete,
        "history_cache_hit": cache_hit,
        "history_invoice_source": SOURCE_NAME,
        "history_invoice_page_size": int(r70.PAGE_SIZE),
        "history_invoice_lines": snapshot.accepted_lines,
        "history_invoice_detail_calls": snapshot.detail_calls,
        "history_invoice_details": snapshot.detail_records,
        "history_invoice_embedded_records": snapshot.embedded_records,
        "history_invoice_product_detail_empty_records": snapshot.empty_detail_records,
        "history_invoice_missing_ids": snapshot.missing_invoice_ids,
        "history_invoice_wrong_shop_records": snapshot.wrong_shop_records,
        "history_invoice_duplicate_records": snapshot.duplicate_records,
        "history_invoice_conflicting_duplicates": snapshot.conflicting_duplicates,
        "history_invoice_repeated_pages": snapshot.repeated_pages,
        "history_invoice_pagination_metadata_pages": snapshot.pagination_metadata_pages,
        "history_invoice_pagination_probe_pages": snapshot.pagination_probe_pages,
        "history_manager_invoice_detail_calls": 0,
    }

    result = r70.reconcile_invoice_shortfalls(
        r67,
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
    result.status["history_formula_version"] = FORMULA_VERSION
    result.status["history_mapping_strategy"] = MAPPING_STRATEGY
    result.status["history_invoice_source"] = SOURCE_NAME
    result.status["history_manager_invoice_detail_calls"] = 0

    if snapshot.wrong_shop_records:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_source_scope_mismatch",
            history_candidate_rows=0,
            history_candidate_units=0,
        )
    elif snapshot.conflicting_duplicates:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_source_duplicate_conflict",
            history_candidate_rows=0,
            history_candidate_units=0,
        )
    elif snapshot.repeated_pages:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_source_repeated_page",
            history_candidate_rows=0,
            history_candidate_units=0,
        )
    elif snapshot.missing_invoice_ids:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_header_id_missing",
            history_candidate_rows=0,
            history_candidate_units=0,
        )
    elif snapshot.empty_detail_records:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_products_missing_sku_lines",
            history_candidate_rows=0,
            history_candidate_units=0,
        )

    # A full reject requires a timestamp to prove or disprove a later re-sort.
    undated_reject_units = int(
        result.status.get("history_invoice_undated_reject_units") or 0
    )
    if undated_reject_units > 0:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_full_reject_date_missing",
            history_candidate_rows=0,
            history_candidate_units=0,
        )

    legacy.LOGGER.info(
        "R71 invoice reconciliation shop=%s pages=%s invoices=%s lines=%s "
        "detail_calls=%s detail_records=%s embedded=%s empty_details=%s "
        "rows=%s units=%s probes=%s duplicates=%s conflicts=%s repeated_pages=%s "
        "history_error=%s authoritative=%s",
        int(shop_id),
        snapshot.pages,
        snapshot.accepted_records,
        snapshot.accepted_lines,
        snapshot.detail_calls,
        snapshot.detail_records,
        snapshot.embedded_records,
        snapshot.empty_detail_records,
        len(result.rows),
        sum(int(row.get("missing") or 0) for row in result.rows),
        snapshot.pagination_probe_pages,
        snapshot.duplicate_records,
        snapshot.conflicting_duplicates,
        snapshot.repeated_pages,
        str(result.status.get("history_error") or "none"),
        bool(result.status.get("history_authoritative")),
    )
    return result


async def merge_invoice_product_report(
    r67: Any,
    r70: Any,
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
) -> list[str]:
    remaining = [str(value) for value in unavailable_filters]
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    result = await load_invoice_product_losses(
        r67,
        r70,
        legacy,
        identity,
        client,
        int(shop_id),
        products,
        catalog_complete=catalog_complete,
    )
    scan_status.update(result.status)
    if not result.status.get("history_authoritative"):
        return remaining

    cleared_rows, cleared_units = r70._clear_stale_calculated_missing(merged)
    r70._merge_authoritative_rows(result, merged, row_key)
    scan_status["history_stale_calculated_rows_cleared"] = cleared_rows
    scan_status["history_stale_calculated_units_cleared"] = cleared_units
    scan_status["history_authoritative_merge"] = "replace_nonofficial_not_max"
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = False
    return []
