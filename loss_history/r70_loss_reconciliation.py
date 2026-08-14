from __future__ import annotations

"""R70 production reconciliation for historical FBO losses.

R70 closes the remaining correctness gaps around the R69 full-invoice source:
* pagination continues until an explicit last page or an empty page, so a
  server-side page-size clamp cannot silently truncate history;
* full invoice SKU rows are extracted directly from Seller OpenAPI DTOs instead
  of depending on the legacy manager-detail parser;
* quantity fields are resolved across known aliases/nested wrappers and
  conflicting values fail closed;
* re-sort recovery is forward-only and a later full acceptance is considered a
  re-sort only when it cannot exceed the currently outstanding rejected units;
* once invoice history is authoritative, stale calculated ``missing`` values
  from the legacy aggregate balance are cleared instead of being preserved by
  a max(old,new) merge.
"""

import asyncio
import math
import time
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

PAGE_SIZE = 50
FORMULA_VERSION = 12
MAPPING_STRATEGY = "r70_full_invoice_authoritative_reconciliation"
SOURCE_NAME = "seller_openapi_shop_invoice_full_dto"
RESORT_WINDOW_DAYS = 60
RESORT_WINDOW_SECONDS = RESORT_WINDOW_DAYS * 86_400

_PRODUCT_LIST_KEYS = (
    "productForInvoiceDto",
    "productForInvoiceDtoList",
    "products",
    "productList",
)
_SKU_LIST_KEYS = (
    "skuForInvoiceDtoList",
    "skuList",
    "skus",
    "items",
)
_ACCEPTED_KEYS = (
    "quantityAccepted",
    "acceptedQuantity",
    "accepted",
    "acceptedAmount",
)
_TO_STOCK_KEYS = (
    "quantityToStock",
    "toStock",
    "quantity",
    "plannedQuantity",
    "quantityPlanned",
    "quantityDeclared",
)
_OFFICIAL_MISSING_SOURCES = {"seller_openapi", "manager_cabinet"}


@dataclass(frozen=True)
class FullInvoiceSnapshot:
    invoices: tuple[dict[str, Any], ...]
    complete: bool
    pages: int
    accepted_records: int
    accepted_lines: int
    empty_accepted_records: int
    wrong_shop_records: int
    duplicate_records: int
    conflicting_duplicates: int
    repeated_pages: int
    pagination_metadata_pages: int
    pagination_probe_pages: int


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


def _mapping_list(value: Any) -> list[dict[str, Any]]:
    if isinstance(value, Mapping):
        return [dict(value)]
    if isinstance(value, (list, tuple)):
        return [dict(row) for row in value if isinstance(row, Mapping)]
    return []


def _extract_invoice_items(legacy: Any, record: Mapping[str, Any]) -> list[dict[str, Any]]:
    """Extract complete Seller invoice SKU rows and inherit product metadata."""

    containers: list[Mapping[str, Any]] = [record]
    for name in ("detail", "data", "payload"):
        nested = legacy._first(record, name)
        if isinstance(nested, Mapping):
            containers.append(nested)

    out: list[dict[str, Any]] = []
    for container in containers:
        products: list[dict[str, Any]] = []
        for key in _PRODUCT_LIST_KEYS:
            products.extend(_mapping_list(legacy._first(container, key)))
        if products:
            for product in products:
                sku_rows: list[dict[str, Any]] = []
                for key in _SKU_LIST_KEYS:
                    sku_rows.extend(_mapping_list(legacy._first(product, key)))
                for sku in sku_rows:
                    row = dict(sku)
                    if legacy._first(row, "skuId", "sku_id") is None:
                        sku_id = legacy._first(row, "id")
                        if sku_id is not None:
                            row["skuId"] = sku_id
                    for target, aliases in (
                        ("productId", ("productId", "product_id", "id")),
                        ("productTitle", ("productTitle", "product_title", "title")),
                        ("commission", ("commission", "commissionPercent", "commissionRate")),
                    ):
                        if legacy._first(row, target) is None:
                            inherited = legacy._first(product, *aliases)
                            if inherited is not None:
                                row[target] = inherited
                    out.append(row)
            if out:
                return out

        direct: list[dict[str, Any]] = []
        for key in _SKU_LIST_KEYS:
            direct.extend(_mapping_list(legacy._first(container, key)))
        if direct:
            for row in direct:
                if legacy._first(row, "skuId", "sku_id") is None:
                    sku_id = legacy._first(row, "id")
                    if sku_id is not None:
                        row["skuId"] = sku_id
            return direct

    # Compatibility fallback for already-normalised test/legacy shapes. The
    # production full DTO path above remains preferred and independently tested.
    fallback = [dict(row) for row in legacy._invoice_items(record) if isinstance(row, Mapping)]
    return fallback


def _invoice_key(legacy: Any, record: Mapping[str, Any]) -> str:
    value = legacy._first(record, "id", "invoiceId", "invoiceNumber", "number")
    if value is not None and str(value).strip():
        return str(value).strip()
    return repr(sorted((str(k), str(v)) for k, v in record.items() if k != "productForInvoiceDto"))[:500]


def _page_fingerprint(legacy: Any, rows: list[dict[str, Any]]) -> tuple[str, ...]:
    return tuple(_invoice_key(legacy, row) for row in rows)


async def _load_full_invoice_snapshot(
    r67: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
) -> FullInvoiceSnapshot:
    """Load all full Seller invoices without trusting requested page size."""

    accepted: list[dict[str, Any]] = []
    seen_records: dict[str, dict[str, Any]] = {}
    seen_page_fingerprints: set[tuple[str, ...]] = set()
    pages = 0
    accepted_lines = 0
    empty_accepted = 0
    wrong_shop = 0
    duplicates = 0
    conflicting_duplicates = 0
    repeated_pages = 0
    metadata_pages = 0
    probe_pages = 0
    truncated = True

    for page in range(int(max_pages)):
        payload = await client.get_seller_invoices(
            int(shop_id),
            page=int(page),
            size=PAGE_SIZE,
        )
        page_rows = legacy._top_rows(payload)
        pages += 1
        if not page_rows:
            truncated = False
            break

        fingerprint = _page_fingerprint(legacy, page_rows)
        if fingerprint and fingerprint in seen_page_fingerprints:
            repeated_pages += 1
            break
        if fingerprint:
            seen_page_fingerprints.add(fingerprint)

        for raw in page_rows:
            record = dict(raw)
            key = _invoice_key(legacy, record)
            previous = seen_records.get(key)
            if previous is not None:
                duplicates += 1
                if previous != record:
                    conflicting_duplicates += 1
                continue
            seen_records[key] = record

            record_shop = _record_shop_id(legacy, record)
            if record_shop is not None and int(record_shop) != int(shop_id):
                wrong_shop += 1
                continue
            if _status(r67, legacy, record) != "ACCEPTED":
                continue

            items = _extract_invoice_items(legacy, record)
            if not items:
                empty_accepted += 1
                accepted.append({"header": record, "_r70_items": []})
                continue
            accepted_lines += len(items)
            accepted.append({"header": record, "_r70_items": items})

        has_more = legacy._pagination_has_more(
            payload,
            page=int(page),
            loaded_rows=len(seen_records),
        )
        if has_more is False:
            metadata_pages += 1
            truncated = False
            break
        if has_more is True:
            metadata_pages += 1
            continue

        # No pagination metadata: probe the next page even when Uzum returned
        # fewer rows than PAGE_SIZE. This is the critical R70 fix for silent
        # server-side page-size clamps.
        probe_pages += 1
    else:
        truncated = True

    complete = bool(
        not truncated
        and repeated_pages == 0
        and conflicting_duplicates == 0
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
        duplicate_records=int(duplicates),
        conflicting_duplicates=int(conflicting_duplicates),
        repeated_pages=int(repeated_pages),
        pagination_metadata_pages=int(metadata_pages),
        pagination_probe_pages=int(probe_pages),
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


def _walk_mappings(value: Any, *, max_depth: int = 3) -> Iterable[Mapping[str, Any]]:
    queue: list[tuple[Any, int]] = [(value, 0)]
    seen: set[int] = set()
    while queue:
        current, depth = queue.pop(0)
        if not isinstance(current, Mapping):
            continue
        marker = id(current)
        if marker in seen:
            continue
        seen.add(marker)
        yield current
        if depth >= max_depth:
            continue
        for nested in current.values():
            if isinstance(nested, Mapping):
                queue.append((nested, depth + 1))


def _parse_nonnegative_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        return None
    return int(number)


def _quantity_from_tree(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
) -> tuple[int | None, bool, int]:
    names = {name.casefold() for name in aliases}
    values: set[int] = set()
    hits = 0
    for mapping in _walk_mappings(source):
        for key, raw in mapping.items():
            if str(key).casefold() not in names:
                continue
            parsed = _parse_nonnegative_int(raw)
            if parsed is None:
                continue
            hits += 1
            values.add(parsed)
    if not values:
        return None, False, hits
    if len(values) > 1:
        return None, True, hits
    return next(iter(values)), False, hits


def _stable_group_key(r67: Any, legacy: Any, item: Mapping[str, Any]) -> str:
    return r67._stable_group_key(legacy, item)


def _metadata_from_item(r67: Any, legacy: Any, item: Mapping[str, Any]) -> dict[str, Any]:
    result = r67._metadata_from_item(legacy, item)
    commission = legacy._first(item, "commission", "commissionPercent", "commissionRate")
    if commission is not None:
        result["commission"] = commission
    return result


def reconcile_invoice_shortfalls(
    r67: Any,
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
    product_rows = [item for item in products if isinstance(item, dict)]
    invoice_rows = [dict(item) for item in invoices if isinstance(item, Mapping)]
    catalog, alias_index, duplicate_conflicts = identity["catalog"](
        product_rows, language=language
    )
    resolve = identity["resolve"]

    events: defaultdict[str, list[dict[str, Any]]] = defaultdict(list)
    metadata: dict[str, dict[str, Any]] = {}
    unmapped = 0
    ambiguous = 0
    invalid = 0
    missing_dates = 0
    accepted_records = 0
    accepted_lines = 0
    conflicting_quantity_lines = 0
    nested_quantity_hits = 0
    overaccepted_normalized = 0
    samples: list[str] = []

    for wrapper in invoice_rows:
        header = wrapper.get("header")
        record = header if isinstance(header, Mapping) else wrapper
        if _status(r67, legacy, record) != "ACCEPTED":
            continue
        accepted_records += 1
        event_time = r67._event_time(legacy, {"header": record})
        invoice_label = r67._invoice_label(legacy, {"header": record})
        raw_items = wrapper.get("_r70_items")
        items = raw_items if isinstance(raw_items, list) else _extract_invoice_items(legacy, record)
        for raw_item in items:
            if not isinstance(raw_item, Mapping):
                continue
            item = dict(raw_item)
            to_stock, to_conflict, to_hits = _quantity_from_tree(item, _TO_STOCK_KEYS)
            accepted, accepted_conflict, accepted_hits = _quantity_from_tree(item, _ACCEPTED_KEYS)
            nested_quantity_hits += max(0, to_hits - 1) + max(0, accepted_hits - 1)
            if to_conflict or accepted_conflict:
                conflicting_quantity_lines += 1
                invalid += 1
                continue
            if to_stock is None or accepted is None:
                invalid += 1
                continue
            if accepted > to_stock:
                overaccepted_normalized += 1
                to_stock = accepted
            if to_stock <= 0:
                continue
            accepted_lines += 1

            resolved, is_ambiguous = resolve(item, alias_index)
            if is_ambiguous:
                ambiguous += 1
            stable = _stable_group_key(r67, legacy, item)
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

            source_meta = _metadata_from_item(r67, legacy, item)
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
                        "commission": catalog_meta.get("commission") if catalog_meta.get("commission") is not None else source_meta.get("commission"),
                    }
                )
            current_meta = metadata.setdefault(key, {})
            r67._merge_metadata(current_meta, source_meta)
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
    ignored_unrelated_accept_units = 0

    for key, lines in events.items():
        lines.sort(
            key=lambda row: (
                float(row["time"]) if row.get("time") is not None else math.inf,
                str(row.get("invoice") or ""),
            )
        )
        partial_units = 0
        pending_rejects: list[dict[str, Any]] = []
        full_reject_units = 0
        recovered = 0
        to_stock_total = 0
        accepted_total = 0
        invoice_numbers: list[str] = []
        evidence: list[dict[str, Any]] = []

        for line in lines:
            to_stock = int(line["to_stock"])
            accepted = int(line["accepted"])
            line_time = line.get("time")
            to_stock_total += to_stock
            accepted_total += accepted
            number = str(line.get("invoice") or "")
            if number and number not in invoice_numbers:
                invoice_numbers.append(number)

            if accepted == 0:
                full_reject_units += to_stock
                total_rejected += to_stock
                reject = {**line, "remaining": to_stock}
                pending_rejects.append(reject)
                evidence.append({**line, "kind": "full_reject", "shortfall": to_stock})
                continue

            if accepted < to_stock:
                shortfall = to_stock - accepted
                partial_units += shortfall
                total_partial += shortfall
                evidence.append({**line, "kind": "partial_shortfall", "shortfall": shortfall})
                continue

            # Full acceptance: it may be a re-sort only for *earlier* rejected
            # units. A normal later supply larger than the outstanding rejected
            # balance must never erase old loss history.
            if line_time is None:
                evidence.append({**line, "kind": "full_accept_unlinked", "recovered": 0})
                continue
            eligible = [
                reject
                for reject in pending_rejects
                if int(reject.get("remaining") or 0) > 0
                and reject.get("time") is not None
                and 0 <= float(line_time) - float(reject["time"]) <= RESORT_WINDOW_SECONDS
            ]
            outstanding = sum(int(reject.get("remaining") or 0) for reject in eligible)
            available = accepted
            if outstanding <= 0 or available > outstanding:
                if outstanding > 0 and available > outstanding:
                    ignored_unrelated_accept_units += available
                evidence.append({**line, "kind": "full_accept_unlinked", "recovered": 0})
                continue

            line_recovered = 0
            eligible.sort(key=lambda reject: float(reject.get("time") or 0))
            for reject in eligible:
                remaining = int(reject.get("remaining") or 0)
                if remaining <= 0 or available <= 0:
                    continue
                take = min(remaining, available)
                reject["remaining"] = remaining - take
                available -= take
                recovered += take
                line_recovered += take
            evidence.append({**line, "kind": "resort_accept", "recovered": line_recovered})

        unresolved_reject = 0
        for reject in pending_rejects:
            remaining = int(reject.get("remaining") or 0)
            if remaining <= 0:
                continue
            if reject.get("time") is None:
                missing_date_rejects += remaining
            unresolved_reject += remaining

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
                "source_filters": ["HISTORICAL_FBO", "INVOICE_SHORTFALL", "R70"],
                "loss_all_time": True,
                "loss_only": True,
                "invoiced_to_stock": int(to_stock_total),
                "invoice_accepted": int(accepted_total),
                "invoice_partial_shortfall": int(partial_units),
                "invoice_full_reject_units": int(full_reject_units),
                "invoice_resort_recovered": int(recovered),
                "invoice_unresolved_reject": int(unresolved_reject),
                "invoice_numbers": invoice_numbers[:50],
                "invoice_evidence": evidence[:100],
                "accepted": int(accepted_total),
                "accounted": int(accepted_total + recovered),
                "gap": int(missing),
            }
        )
        rows.append(item)

    inputs_complete = bool(movement_complete)
    mapping_complete = bool(
        unmapped == 0
        and ambiguous == 0
        and invalid == 0
        and conflicting_quantity_lines == 0
    )
    authoritative = bool(inputs_complete and mapping_complete)
    if not movement_complete:
        error = "invoice_history_incomplete"
    elif conflicting_quantity_lines:
        error = "invoice_quantity_conflict"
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
        history_formula_version=FORMULA_VERSION,
        history_mapping_strategy=MAPPING_STRATEGY,
        history_resort_window_days=RESORT_WINDOW_DAYS,
        history_current_products=len(product_rows),
        history_current_skus=len(catalog),
        history_catalog_duplicate_conflicts=duplicate_conflicts,
        history_invoice_records=accepted_records,
        history_invoice_lines=accepted_lines,
        history_invoice_unmapped_lines=unmapped,
        history_invoice_ambiguous_lines=ambiguous,
        history_invoice_invalid_lines=invalid,
        history_invoice_conflicting_quantity_lines=conflicting_quantity_lines,
        history_invoice_nested_quantity_hits=nested_quantity_hits,
        history_invoice_overaccepted_normalized=overaccepted_normalized,
        history_invoice_missing_dates=missing_dates,
        history_invoice_mapping_samples=samples,
        history_invoice_partial_shortfall_units=total_partial,
        history_invoice_full_reject_units=total_rejected,
        history_invoice_resort_recovered_units=total_resorted,
        history_invoice_unresolved_reject_units=total_unresolved_reject,
        history_invoice_undated_reject_units=missing_date_rejects,
        history_invoice_resort_ignored_unrelated_accept_units=ignored_unrelated_accept_units,
        history_candidate_rows=len(rows),
        history_candidate_units=sum(int(row.get("missing") or 0) for row in rows),
    )
    return legacy.HistoricalLossResult(rows, status)


async def load_full_invoice_losses(
    r67: Any,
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
    except Exception as error:  # noqa: BLE001
        legacy.LOGGER.warning(
            "R70 full invoice source unavailable shop=%s error_type=%s",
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
        "history_invoice_duplicate_records": snapshot.duplicate_records,
        "history_invoice_conflicting_duplicates": snapshot.conflicting_duplicates,
        "history_invoice_repeated_pages": snapshot.repeated_pages,
        "history_invoice_pagination_metadata_pages": snapshot.pagination_metadata_pages,
        "history_invoice_pagination_probe_pages": snapshot.pagination_probe_pages,
        "history_manager_invoice_detail_calls": 0,
    }
    result = reconcile_invoice_shortfalls(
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

    if snapshot.wrong_shop_records:
        result.status["history_error"] = "invoice_source_scope_mismatch"
    elif snapshot.empty_accepted_records:
        result.status["history_error"] = "invoice_full_dto_missing_sku_lines"
    elif snapshot.conflicting_duplicates:
        result.status["history_error"] = "invoice_source_duplicate_conflict"
    elif snapshot.repeated_pages:
        result.status["history_error"] = "invoice_source_repeated_page"

    legacy.LOGGER.info(
        "R70 invoice reconciliation shop=%s pages=%s invoices=%s lines=%s rows=%s "
        "units=%s probes=%s duplicates=%s conflicts=%s repeated_pages=%s "
        "ignored_unrelated_accept=%s detail_calls=0 history_error=%s authoritative=%s",
        int(shop_id),
        snapshot.pages,
        snapshot.accepted_records,
        snapshot.accepted_lines,
        len(result.rows),
        sum(int(row.get("missing") or 0) for row in result.rows),
        snapshot.pagination_probe_pages,
        snapshot.duplicate_records,
        snapshot.conflicting_duplicates,
        snapshot.repeated_pages,
        int(result.status.get("history_invoice_resort_ignored_unrelated_accept_units") or 0),
        str(result.status.get("history_error") or "none"),
        bool(result.status.get("history_authoritative")),
    )
    return result


def _clear_stale_calculated_missing(merged: dict[str, dict[str, Any]]) -> tuple[int, int]:
    cleared_rows = 0
    cleared_units = 0
    for row in merged.values():
        if not isinstance(row, dict):
            continue
        source = str(row.get("missing_source") or row.get("data_source") or "")
        if source in _OFFICIAL_MISSING_SOURCES:
            continue
        missing = max(0, int(row.get("missing") or 0))
        if missing > 0:
            cleared_rows += 1
            cleared_units += missing
        row["missing"] = 0
        row["gap"] = 0
        row["invoice_shortfall_missing"] = 0
        if source not in _OFFICIAL_MISSING_SOURCES:
            row["confirmed_loss"] = False
    return cleared_rows, cleared_units


def _merge_authoritative_rows(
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
        current_source = str(
            current.get("missing_source") or current.get("data_source") or ""
        )
        if current_source in _OFFICIAL_MISSING_SOURCES and int(current.get("missing") or 0) > 0:
            current["invoice_shortfall_missing"] = int(row.get("missing") or 0)
            for field in (
                "invoiced_to_stock",
                "invoice_accepted",
                "invoice_partial_shortfall",
                "invoice_full_reject_units",
                "invoice_resort_recovered",
                "invoice_unresolved_reject",
                "invoice_numbers",
                "invoice_evidence",
            ):
                current[field] = row.get(field)
            continue

        preserved_defected = int(current.get("defected") or 0)
        preserved_defected_source = current.get("defected_source")
        current.update(row)
        if preserved_defected > int(current.get("defected") or 0):
            current["defected"] = preserved_defected
            current["defected_source"] = preserved_defected_source


async def merge_full_invoice_report(
    r67: Any,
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

    cleared_rows, cleared_units = _clear_stale_calculated_missing(merged)
    _merge_authoritative_rows(result, merged, row_key)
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
