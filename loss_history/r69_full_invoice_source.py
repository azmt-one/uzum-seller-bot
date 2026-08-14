from __future__ import annotations

"""R69 production source for historical FBO loss events.

The manager cabinet invoice-product endpoint is useful for cabinet UI flows but
its detail payload is not the same DTO as Seller OpenAPI full invoices. R67/R68
mistakenly treated that detail response as if every SKU row contained
``quantityToStock`` and ``quantityAccepted``; live shop 41000 therefore failed
closed with ``invalid_invoice_quantity``.

R69 reads the shop-scoped Seller OpenAPI invoice endpoint directly. Its full
invoice DTO contains ``productForInvoiceDto[].skuForInvoiceDtoList[]`` with the
sent/accepted quantities used by the historical shortfall model. No manager
invoice-detail call is involved in the production loss calculation.
"""

import asyncio
import time
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Any


PAGE_SIZE = 50
FORMULA_VERSION = 11
MAPPING_STRATEGY = "r69_seller_openapi_full_invoice"
SOURCE_NAME = "seller_openapi_shop_invoice_full_dto"


@dataclass(frozen=True)
class FullInvoiceSnapshot:
    invoices: tuple[dict[str, Any], ...]
    complete: bool
    pages: int
    accepted_records: int
    accepted_lines: int
    empty_accepted_records: int
    wrong_shop_records: int


_CacheKey = tuple[str, int, int, str]
_CACHE: dict[_CacheKey, tuple[float, FullInvoiceSnapshot]] = {}
_LOCKS: dict[_CacheKey, asyncio.Lock] = {}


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


def _cache_get(legacy: Any, key: _CacheKey) -> FullInvoiceSnapshot | None:
    value = _CACHE.get(key)
    if value is None:
        return None
    created, snapshot = value
    ttl = int(getattr(legacy, "HISTORY_CACHE_TTL_SECONDS", 21_600) or 0)
    if ttl <= 0 or time.monotonic() - created > ttl:
        _CACHE.pop(key, None)
        return None
    return snapshot


def _cache_put(legacy: Any, key: _CacheKey, snapshot: FullInvoiceSnapshot) -> None:
    ttl = int(getattr(legacy, "HISTORY_CACHE_TTL_SECONDS", 21_600) or 0)
    if ttl <= 0:
        return
    _CACHE[key] = (time.monotonic(), snapshot)
    limit = int(getattr(legacy, "HISTORY_CACHE_MAX_ENTRIES", 32) or 32)
    while len(_CACHE) > max(1, limit):
        oldest = min(_CACHE, key=lambda item: _CACHE[item][0])
        _CACHE.pop(oldest, None)
        _LOCKS.pop(oldest, None)


def _status(r67: Any, legacy: Any, record: Mapping[str, Any]) -> str:
    return r67._status(legacy, record)


def _record_shop_id(legacy: Any, record: Mapping[str, Any]) -> int | None:
    value = legacy._first(record, "shopId", "shop_id")
    if value is None:
        shop = legacy._first(record, "shop")
        if isinstance(shop, Mapping):
            value = legacy._first(shop, "id", "shopId")
    if value is None or isinstance(value, bool):
        return None
    try:
        return int(value)
    except (TypeError, ValueError, OverflowError):
        return None


def _invoice_line_count(legacy: Any, record: Mapping[str, Any]) -> int:
    return sum(1 for _item in legacy._invoice_items(record))


async def _load_full_invoice_snapshot(
    r67: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
) -> FullInvoiceSnapshot:
    """Load complete shop-scoped Seller OpenAPI invoice DTOs, never manager details."""

    async def page_request(*, page: int, size: int) -> Any:
        return await client.get_seller_invoices(
            int(shop_id),
            page=int(page),
            size=int(size),
        )

    rows, truncated, pages = await legacy._load_pages(
        page_request,
        page_size=PAGE_SIZE,
        max_pages=int(max_pages),
    )

    accepted: list[dict[str, Any]] = []
    accepted_lines = 0
    empty_accepted = 0
    wrong_shop = 0

    for raw in rows:
        if not isinstance(raw, Mapping):
            continue
        record = dict(raw)
        record_shop = _record_shop_id(legacy, record)
        if record_shop is not None and int(record_shop) != int(shop_id):
            wrong_shop += 1
            continue
        if _status(r67, legacy, record) != "ACCEPTED":
            continue
        lines = _invoice_line_count(legacy, record)
        if lines <= 0:
            empty_accepted += 1
        else:
            accepted_lines += lines
        accepted.append(record)

    complete = bool(
        not truncated
        and empty_accepted == 0
        and wrong_shop == 0
    )
    return FullInvoiceSnapshot(
        invoices=tuple(accepted),
        complete=complete,
        pages=int(pages),
        accepted_records=len(accepted),
        accepted_lines=int(accepted_lines),
        empty_accepted_records=int(empty_accepted),
        wrong_shop_records=int(wrong_shop),
    )


async def load_full_invoice_snapshot(
    r67: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
    language: str,
) -> tuple[FullInvoiceSnapshot, bool]:
    key = _cache_key(legacy, client, shop_id, max_pages, language)
    cached = _cache_get(legacy, key)
    if cached is not None:
        return cached, True
    lock = _LOCKS.setdefault(key, asyncio.Lock())
    async with lock:
        cached = _cache_get(legacy, key)
        if cached is not None:
            return cached, True
        snapshot = await _load_full_invoice_snapshot(
            r67,
            legacy,
            client,
            int(shop_id),
            max_pages=int(max_pages),
        )
        _cache_put(legacy, key, snapshot)
        return snapshot, False


async def load_full_invoice_losses(
    r67: Any,
    r68: Any,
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
        snapshot, cache_hit = await load_full_invoice_snapshot(
            r67,
            legacy,
            client,
            int(shop_id),
            max_pages=pages_limit,
            language=language,
        )
    except Exception as error:  # noqa: BLE001 - external source must fail closed
        legacy.LOGGER.warning(
            "R69 full invoice source unavailable shop=%s error_type=%s",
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
            },
        )

    seed = {
        "history_invoices": snapshot.accepted_records,
        "history_invoice_details": 0,
        "history_invoice_pages": snapshot.pages,
        "history_truncated": not snapshot.complete,
        "history_cache_hit": cache_hit,
        "history_invoice_source": SOURCE_NAME,
        "history_invoice_page_size": PAGE_SIZE,
        "history_invoice_full_dto_lines": snapshot.accepted_lines,
        "history_invoice_full_dto_empty_records": snapshot.empty_accepted_records,
        "history_invoice_wrong_shop_records": snapshot.wrong_shop_records,
        "history_manager_invoice_detail_calls": 0,
    }

    compat = r68.QuantityCompatLegacy(legacy)
    result = r67.reconcile_invoice_shortfalls(
        compat,
        identity,
        product_rows,
        snapshot.invoices,
        shop_id=int(shop_id),
        language=language,
        movement_complete=snapshot.complete,
        catalog_complete=catalog_complete,
        status_seed=seed,
    )
    result.status.update(compat.diagnostics())
    result.status["history_formula_version"] = FORMULA_VERSION
    result.status["history_mapping_strategy"] = MAPPING_STRATEGY
    result.status["history_invoice_source"] = SOURCE_NAME
    result.status["history_manager_invoice_detail_calls"] = 0

    # Make source-shape failures explicit rather than reporting the generic
    # R67 history-incomplete error. Rows are already empty because the model
    # remains fail-closed whenever snapshot.complete is false.
    if snapshot.wrong_shop_records:
        result.status["history_error"] = "invoice_source_scope_mismatch"
    elif snapshot.empty_accepted_records:
        result.status["history_error"] = "invoice_full_dto_missing_sku_lines"

    legacy.LOGGER.info(
        "R69 full Seller invoice completed shop=%s pages=%s invoices=%s lines=%s "
        "rows=%s units=%s empty_records=%s wrong_shop=%s detail_calls=0 "
        "history_error=%s authoritative=%s",
        int(shop_id),
        snapshot.pages,
        snapshot.accepted_records,
        snapshot.accepted_lines,
        len(result.rows),
        sum(int(row.get("missing") or 0) for row in result.rows),
        snapshot.empty_accepted_records,
        snapshot.wrong_shop_records,
        str(result.status.get("history_error") or "none"),
        bool(result.status.get("history_authoritative")),
    )
    return result


async def merge_full_invoice_report(
    r67: Any,
    r68: Any,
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
    result = await load_full_invoice_losses(
        r67,
        r68,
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

    r67._merge_result_rows(result, merged, row_key)
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = False
    return []
