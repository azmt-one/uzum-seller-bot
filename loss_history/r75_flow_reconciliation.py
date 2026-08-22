from __future__ import annotations

"""R75 FBO movement-conservation loss reconciler.

The production loss quantity is a SKU conservation balance, not a sum of
historical invoice incidents. Public Uzum analytics services describe the same
family of calculation: shipments, sales, current stock, current cancellations
and seller-return invoices.

For one SKU:

    accepted into Uzum FBO custody
    - completed/net FBO sales
    - current physical FBO stock (including defected/archived/pending states)
    - seller return/withdrawal invoices
    - buyer cancellations/returns currently travelling back to the warehouse
    - explicit compensation, when a trustworthy source provides it
    = unresolved loss

`quantityAccepted` is the only custody baseline. The seller-declared
`quantityToStock` remains diagnostic metadata and can never be counted as
inventory held by Uzum. If an accepted quantity is absent or conflicting, that
invoice line is incomplete and cannot prove either a positive loss or zero.

This makes unrelated later supply algebraically neutral: a new supply adds to
both the shipment baseline and current/sold accounting, so an older shortage
cannot disappear merely because the seller replenished the SKU.
"""

import asyncio
import time
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Any

FORMULA_VERSION = 111
MAPPING_STRATEGY = "r111_quantity_accepted_fbo_custody"
SOURCE_NAME = "fbo_movement_conservation"
BUYER_REVERSE_GRACE_DAYS = 25
AUX_CACHE_TTL_SECONDS = 6 * 60 * 60


@dataclass(frozen=True)
class AuxiliarySnapshot:
    returns: tuple[dict[str, Any], ...]
    fbs_orders: tuple[dict[str, Any], ...]
    finance_orders: tuple[dict[str, Any], ...]
    complete: bool
    status: dict[str, Any]


_AuxKey = tuple[str, int, str]
_AUX_CACHE: dict[_AuxKey, tuple[float, AuxiliarySnapshot]] = {}
_AUX_LOCKS: dict[_AuxKey, asyncio.Lock] = {}


def clear_cache() -> None:
    _AUX_CACHE.clear()
    _AUX_LOCKS.clear()


def _cache_key(legacy: Any, client: Any, shop_id: int) -> _AuxKey:
    return (
        str(legacy._client_scope(client)),
        int(shop_id),
        str(getattr(client, "language", "ru") or "ru").lower(),
    )


def _cache_get(key: _AuxKey) -> AuxiliarySnapshot | None:
    value = _AUX_CACHE.get(key)
    if value is None:
        return None
    created, snapshot = value
    if time.monotonic() - created > AUX_CACHE_TTL_SECONDS:
        _AUX_CACHE.pop(key, None)
        _AUX_LOCKS.pop(key, None)
        return None
    return snapshot


def _cache_put(key: _AuxKey, snapshot: AuxiliarySnapshot) -> None:
    _AUX_CACHE[key] = (time.monotonic(), snapshot)
    while len(_AUX_CACHE) > 32:
        oldest = min(_AUX_CACHE, key=lambda item: _AUX_CACHE[item][0])
        _AUX_CACHE.pop(oldest, None)
        _AUX_LOCKS.pop(oldest, None)


def _status(legacy: Any, source: Mapping[str, Any]) -> str:
    return legacy._status_code(
        legacy._first(source, "status", "state", "invoiceStatus", "returnStatus")
    )


def _header(record: Mapping[str, Any]) -> Mapping[str, Any]:
    value = record.get("header")
    return value if isinstance(value, Mapping) else record


def _product_title_key(legacy: Any, source: Mapping[str, Any]) -> tuple[str, str]:
    product_id = legacy._identifier(legacy._first(source, "productId", "product_id"))
    sku_title = legacy._normal_text(
        legacy._first(
            source,
            "skuFullTitle",
            "sku_full_title",
            "skuTitle",
            "sku_title",
        )
    )
    return product_id, sku_title


def _catalog_with_product_title_index(
    legacy: Any,
    products: Iterable[Any],
    *,
    language: str,
) -> tuple[
    dict[str, dict[str, Any]],
    dict[str, set[str]],
    dict[tuple[str, str], set[str]],
    int,
]:
    catalog, alias_index, conflicts = legacy._catalog(products, language=language)
    product_title_index: dict[tuple[str, str], set[str]] = defaultdict(set)
    for key, item in catalog.items():
        product_id = legacy._identifier(item.get("product_id"))
        for title in (
            item.get("sku_full_title"),
            item.get("sku_title"),
        ):
            normalized = legacy._normal_text(title)
            if product_id and normalized:
                product_title_index[(product_id, normalized)].add(key)
    return catalog, alias_index, product_title_index, conflicts


def _resolve(
    legacy: Any,
    source: Mapping[str, Any],
    alias_index: Mapping[str, set[str]],
    product_title_index: Mapping[tuple[str, str], set[str]],
) -> tuple[str | None, bool]:
    key, ambiguous = legacy._resolve_alias(source, alias_index)
    if key is not None:
        return key, False
    product_title = _product_title_key(legacy, source)
    if all(product_title):
        candidates = set(product_title_index.get(product_title, set()))
        if len(candidates) == 1:
            return next(iter(candidates)), False
        if len(candidates) > 1:
            return None, True
    return None, bool(ambiguous)


def _mapping_sample(legacy: Any, source: Mapping[str, Any], source_name: str) -> str:
    values = [source_name]
    for label, names in (
        ("sku", ("skuId", "sku_id")),
        ("product", ("productId", "product_id")),
        ("barcode", ("barcode", "barCode")),
        ("order", ("orderId", "order_id")),
    ):
        value = legacy._identifier(legacy._first(source, *names))
        if value:
            values.append(f"{label}={value[:50]}")
    title = str(legacy._first(source, "skuFullTitle", "skuTitle") or "").strip()
    if title:
        values.append(f"title={title[:70]}")
    return ",".join(values)


async def _load_auxiliary_snapshot(
    legacy: Any,
    client: Any,
    shop_id: int,
) -> AuxiliarySnapshot:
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

    async def load_fbs_source(
        scheme: str,
        status: str,
    ) -> tuple[list[dict[str, Any]], bool, int]:
        return await legacy._load_pages(
            lambda *, page, size: client.get_fbs_orders(
                int(shop_id),
                page=page,
                size=size,
                status=status,
                scheme=scheme,
            ),
            page_size=int(legacy.HISTORY_FBS_PAGE_SIZE),
            max_pages=int(legacy.HISTORY_FBS_MAX_PAGES),
        )

    configured_fbs_statuses = tuple(
        str(value).strip().upper()
        for value in (
            getattr(client, "history_fbs_statuses", None)
            or legacy.FBS_STATUSES
        )
        if str(value).strip()
    )
    fbs_sources = [
        (scheme, status)
        for scheme in legacy.FBS_SCHEMES
        for status in configured_fbs_statuses
    ]
    loaded = await asyncio.gather(
        legacy._load_source("returns", load_return_pages),
        *(
            legacy._load_source(
                f"fbs:{scheme}:{status}",
                lambda scheme=scheme, status=status: load_fbs_source(scheme, status),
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
        lambda return_id: client.get_return(int(shop_id), int(return_id)),
        id_names=("id", "returnId"),
        semaphore=semaphore,
    )

    complete = not (returns_truncated or fbs_truncated or finance_truncated)
    return AuxiliarySnapshot(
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
            "history_fbs_status_scope": list(configured_fbs_statuses),
            "history_finance_pages": int(finance_pages),
            "history_finance_orders": len(finance),
            "history_aux_truncated": not complete,
        },
    )


async def load_auxiliary_snapshot(
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[AuxiliarySnapshot, bool]:
    key = _cache_key(legacy, client, int(shop_id))
    cached = _cache_get(key)
    if cached is not None:
        return cached, True
    lock = _AUX_LOCKS.setdefault(key, asyncio.Lock())
    async with lock:
        cached = _cache_get(key)
        if cached is not None:
            return cached, True
        snapshot = await _load_auxiliary_snapshot(legacy, client, int(shop_id))
        if snapshot.complete:
            _cache_put(key, snapshot)
        return snapshot, False


def _return_amount(legacy: Any, record: Mapping[str, Any], item: Mapping[str, Any]) -> int:
    packed = legacy._quantity(item, "packedAmount")
    requested = legacy._quantity(item, "amount", "quantity")
    header = _header(record)
    status = _status(legacy, header)
    completed = bool(
        legacy._first(header, "completedDate", "executionDate")
        or status in {"COMPLETED", "DONE", "FINISHED", "EXECUTED"}
    )
    if packed is not None and packed > 0:
        return int(packed)
    if completed and requested is not None and requested > 0:
        return int(requested)
    return 0


def _finance_reverse_units(legacy: Any, item: Mapping[str, Any]) -> tuple[int, int, int]:
    """Return (effective reverse units, cancelled units, buyer-return units)."""

    status = _status(legacy, item)
    amount = int(legacy._quantity(item, "amount", "quantity") or 0)
    buyer_returns = int(legacy._quantity(item, "amountReturns", "returnAmount") or 0)
    cancelled_raw = legacy._quantity(item, "cancelled", "canceled", "cancelledAmount")
    cancelled = int(cancelled_raw or 0)
    if status == "CANCELED" and cancelled <= 0:
        cancelled = amount
    # For PARTIALLY_CANCELLED the documented `cancelled` field is required to
    # avoid treating the entire order line as cancelled.
    effective = max(0, buyer_returns, cancelled)
    return effective, max(0, cancelled), max(0, buyer_returns)


def reconcile_flow(
    legacy: Any,
    r70: Any,
    identity: Mapping[str, Any],
    products: Iterable[Any],
    invoice_wrappers: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    fbs_orders: Iterable[Mapping[str, Any]],
    finance_orders: Iterable[Mapping[str, Any]],
    *,
    shop_id: int,
    language: str = "ru",
    movement_complete: bool = True,
    catalog_complete: bool = True,
    now: float | None = None,
    status_seed: Mapping[str, Any] | None = None,
) -> Any:
    product_rows = [dict(row) for row in products if isinstance(row, Mapping)]
    catalog, alias_index, product_title_index, duplicate_conflicts = (
        _catalog_with_product_title_index(
            legacy,
            product_rows,
            language=language,
        )
    )

    shipped: defaultdict[str, int] = defaultdict(int)
    accepted_total: defaultdict[str, int] = defaultdict(int)
    seller_returns: defaultdict[str, int] = defaultdict(int)
    fbs_sold: defaultdict[str, int] = defaultdict(int)
    reverse_in_transit: defaultdict[str, int] = defaultdict(int)
    compensation: defaultdict[str, int] = defaultdict(int)

    invalid_invoice_lines = 0
    accepted_quantity_missing_lines = 0
    accepted_quantity_conflict_lines = 0
    declared_quantity_conflict_lines = 0
    declared_shortfall_units = 0
    shipment_overaccepted_units = 0
    unmapped_invoice_lines = 0
    ambiguous_invoice_lines = 0
    unmapped_outbound = 0
    ambiguous_outbound = 0
    samples: list[str] = []

    def resolve(source: Mapping[str, Any], source_name: str) -> str | None:
        nonlocal unmapped_outbound, ambiguous_outbound
        key, ambiguous = _resolve(
            legacy,
            source,
            alias_index,
            product_title_index,
        )
        if key is not None:
            return key
        if ambiguous:
            ambiguous_outbound += 1
        else:
            unmapped_outbound += 1
        if len(samples) < 12:
            samples.append(_mapping_sample(legacy, source, source_name))
        return None

    for wrapper in invoice_wrappers:
        if not isinstance(wrapper, Mapping):
            continue
        header = _header(wrapper)
        status = r70._status(None, legacy, header) if hasattr(r70, "_status") else _status(legacy, header)
        if status and status != "ACCEPTED":
            continue
        raw_items = wrapper.get("_r70_items")
        items = raw_items if isinstance(raw_items, list) else []
        for raw in items:
            if not isinstance(raw, Mapping):
                continue
            item = dict(raw)
            to_stock, to_conflict, _to_hits = r70._quantity_from_tree(
                item, r70._TO_STOCK_KEYS
            )
            accepted, accepted_conflict, _accepted_hits = r70._quantity_from_tree(
                item, r70._ACCEPTED_KEYS
            )
            if to_conflict:
                declared_quantity_conflict_lines += 1
                to_stock = None
            if accepted_conflict:
                accepted_quantity_conflict_lines += 1
                invalid_invoice_lines += 1
                continue
            if accepted is None:
                accepted_quantity_missing_lines += 1
                invalid_invoice_lines += 1
                continue
            baseline = int(accepted)
            if to_stock is not None:
                declared = int(to_stock)
                if baseline > declared:
                    shipment_overaccepted_units += baseline - declared
                elif declared > baseline:
                    declared_shortfall_units += declared - baseline
            if baseline <= 0:
                continue
            key, ambiguous = _resolve(
                legacy,
                item,
                alias_index,
                product_title_index,
            )
            if key is None:
                if ambiguous:
                    ambiguous_invoice_lines += 1
                else:
                    unmapped_invoice_lines += 1
                if len(samples) < 12:
                    samples.append(_mapping_sample(legacy, item, "invoice"))
                continue
            shipped[key] += baseline
            accepted_total[key] += baseline

    # Seller withdrawals and defect returns remove physical units from Uzum's
    # custody. Count packed units; use requested amount only after the return is
    # explicitly completed.
    for record in returns:
        if not isinstance(record, Mapping):
            continue
        for raw in legacy._return_items(record):
            if not isinstance(raw, Mapping):
                continue
            amount = _return_amount(legacy, record, raw)
            if amount <= 0:
                continue
            key = resolve(raw, "return")
            if key is not None:
                seller_returns[key] += amount

    # Keep every FBS/DBS order id for scheme isolation; only COMPLETED units are
    # subtracted from the documented total quantitySold counter.
    seen_fbs: set[str] = set()
    fbs_order_ids: set[str] = set()
    for index, order in enumerate(fbs_orders):
        if not isinstance(order, Mapping):
            continue
        order_id = legacy._identifier(
            legacy._first(order, "id", "orderId", "customerOrderId")
        ) or f"row:{index}"
        scheme = legacy._status_code(legacy._first(order, "scheme"))
        dedupe = f"{scheme}:{order_id}"
        if dedupe in seen_fbs:
            continue
        seen_fbs.add(dedupe)
        if not order_id.startswith("row:"):
            fbs_order_ids.add(order_id)
        if _status(legacy, order) != "COMPLETED" or legacy._is_canceled(order):
            continue
        for raw in legacy._order_items(order):
            if not isinstance(raw, Mapping):
                continue
            amount = legacy._quantity(raw, "amount", "quantity")
            if amount is None or amount <= 0:
                continue
            key = resolve(raw, "fbs")
            if key is not None:
                fbs_sold[key] += int(amount)

    current_time = float(now if now is not None else time.time())
    grace_cutoff = current_time - BUYER_REVERSE_GRACE_DAYS * 86_400
    finance_reverse_rows = 0
    finance_reverse_units = 0
    finance_cancelled_units = 0
    finance_return_units = 0
    finance_fbs_excluded = 0
    seen_finance: set[str] = set()
    for index, raw in enumerate(finance_orders):
        if not isinstance(raw, Mapping):
            continue
        item = dict(raw)
        row_id = legacy._identifier(legacy._first(item, "id"))
        dedupe = f"id:{row_id}" if row_id else "row:" + "|".join(
            (
                legacy._identifier(legacy._first(item, "orderId", "order_id")),
                legacy._identifier(legacy._first(item, "productId", "product_id")),
                legacy._normal_text(legacy._first(item, "skuTitle", "skuFullTitle")),
                legacy._identifier(legacy._first(item, "date", "dateIssued")),
                str(index) if not item else "",
            )
        )
        if dedupe in seen_finance:
            continue
        seen_finance.add(dedupe)
        order_id = legacy._identifier(legacy._first(item, "orderId", "order_id"))
        if order_id and order_id in fbs_order_ids:
            finance_fbs_excluded += 1
            continue
        event_time = legacy._timestamp(
            legacy._first(item, "date", "dateIssued", "createdAt")
        )
        if event_time is not None and event_time < grace_cutoff:
            continue
        reverse_units, cancelled_units, return_units = _finance_reverse_units(legacy, item)
        if reverse_units <= 0:
            continue
        key = resolve(item, "finance_reverse")
        if key is None:
            continue
        reverse_in_transit[key] += int(reverse_units)
        finance_reverse_rows += 1
        finance_reverse_units += int(reverse_units)
        finance_cancelled_units += int(cancelled_units)
        finance_return_units += int(return_units)

    rows: list[dict[str, Any]] = []
    diagnostics: list[dict[str, Any]] = []
    incomplete_skus = 0
    surplus_skus = 0
    candidate_units = 0

    mapping_complete = bool(
        unmapped_invoice_lines == 0
        and ambiguous_invoice_lines == 0
        and unmapped_outbound == 0
        and ambiguous_outbound == 0
    )
    source_complete = bool(movement_complete and catalog_complete)
    authoritative = bool(source_complete and mapping_complete and shipped)
    # Any invoice line without an unambiguous accepted quantity makes the
    # ledger partial. Positive rows from other accepted lines are diagnostic
    # lower bounds; zero is never authoritative in this state.
    partial = bool(invalid_invoice_lines)

    for key, shipped_qty in shipped.items():
        item = catalog.get(key)
        if item is None or not item.get("complete") or item.get("duplicate_conflict"):
            incomplete_skus += 1
            continue
        counters = item.get("counters") or {}
        sold = int(counters.get("sold") or 0)
        sku_fbs_sold = int(fbs_sold.get(key) or 0)
        if sku_fbs_sold > sold:
            incomplete_skus += 1
            continue
        fbo_sold = sold - sku_fbs_sold
        current_stock = sum(
            int(counters.get(name) or 0)
            for name in (
                "active",
                "photo_studio",
                "archived",
                "defected",
                "additional",
                "pending",
            )
        )
        seller_returned = int(seller_returns.get(key) or 0)
        reverse = int(reverse_in_transit.get(key) or 0)
        compensated = int(compensation.get(key) or 0)
        accounted = fbo_sold + current_stock + seller_returned + reverse + compensated
        raw_gap = int(shipped_qty) - int(accounted)
        if raw_gap < 0:
            surplus_skus += 1
        missing = max(0, raw_gap)
        diag = {
            "sku_key": key,
            "product_id": item.get("product_id"),
            "sku_id": item.get("sku_id"),
            "barcode": item.get("barcode"),
            "seller_item_code": item.get("seller_item_code"),
            "product_title": item.get("product_title"),
            "sku_title": item.get("sku_title"),
            "shipped_to_stock": int(shipped_qty),
            "invoice_accepted": int(accepted_total.get(key) or 0),
            "total_sold": sold,
            "fbs_dbs_sold": sku_fbs_sold,
            "fbo_sold": fbo_sold,
            "current_stock": current_stock,
            "seller_returns": seller_returned,
            "buyer_reverse_in_transit": reverse,
            "compensated": compensated,
            "accounted": accounted,
            "calculated_missing": missing,
            "surplus": max(0, -raw_gap),
            "complete": True,
            "reason": "gap" if missing > 0 else "balanced" if raw_gap == 0 else "surplus",
        }
        diagnostics.append(diag)
        if missing <= 0:
            continue
        candidate_units += missing
        rows.append(
            {
                **diag,
                "product_title": item.get("product_title"),
                "sku_title": item.get("sku_title"),
                "sku_full_title": item.get("sku_full_title"),
                "price": item.get("price"),
                "commission": item.get("commission"),
                "missing": missing,
                "gap": missing,
                "defected": 0,
                "confirmed_loss": False,
                "claim_eligible": bool(authoritative and not partial),
                "reconciliation_complete": bool(authoritative and not partial),
                "evidence_level": "fbo_movement_conservation",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "FBO_FLOW", "R75"],
                "loss_all_time": True,
                "loss_only": True,
                # Compatibility fields consumed by the diagnostic workbook.
                "accepted": int(shipped_qty),
                "sold": sold,
                "fbs_sold": sku_fbs_sold,
                "buyer_returns_in_transit": reverse,
            }
        )

    if incomplete_skus:
        authoritative = False
    if not source_complete:
        error = "flow_sources_incomplete"
    elif not mapping_complete:
        error = "flow_mapping_incomplete"
    elif incomplete_skus:
        error = "flow_sku_balance_incomplete"
    elif partial:
        error = "flow_partial_quantity_baseline"
    else:
        error = ""

    if not authoritative and not partial:
        rows = []
        candidate_units = 0
    # In partial mode positive rows are verified lower bounds only. A zero is
    # never authoritative when any shipment quantity had to fall back.
    if partial and rows:
        for row in rows:
            row["claim_eligible"] = False
            row["reconciliation_complete"] = False
            row["evidence_level"] = "fbo_movement_verified_lower_bound"

    rows.sort(
        key=lambda row: (
            -int(row.get("missing") or 0),
            str(row.get("product_title") or "").casefold(),
            str(row.get("barcode") or row.get("sku_id") or ""),
        )
    )
    diagnostics.sort(
        key=lambda row: str(row.get("barcode") or row.get("sku_id") or "")
    )
    status = dict(status_seed or {})
    status.update(
        history_attempted=True,
        history_sources_loaded=source_complete,
        history_catalog_complete=bool(catalog_complete),
        history_available=bool(authoritative or (partial and rows)),
        history_authoritative=bool(authoritative and not partial),
        history_zero_authoritative=bool(authoritative and not partial),
        history_model_supported=True,
        history_error=error,
        history_shop_id=int(shop_id),
        history_formula_version=FORMULA_VERSION,
        history_mapping_strategy=MAPPING_STRATEGY,
        history_invoice_source="seller_openapi_accepted_invoices_plus_products",
        history_flow_formula=(
            "quantityAccepted-fboOutboundUpperBound-currentFboStock-"
            "sellerReturns-currentBuyerReverse-compensated"
        ),
        history_current_products=len(product_rows),
        history_current_skus=len(catalog),
        history_catalog_duplicate_conflicts=int(duplicate_conflicts),
        history_flow_shipped_skus=len(shipped),
        history_flow_shipped_units=sum(shipped.values()),
        history_flow_invoice_invalid_lines=int(invalid_invoice_lines),
        history_flow_invoice_quantity_fallback_lines=0,
        history_flow_accepted_quantity_missing_lines=int(
            accepted_quantity_missing_lines
        ),
        history_flow_accepted_quantity_conflict_lines=int(
            accepted_quantity_conflict_lines
        ),
        history_flow_declared_quantity_conflict_lines=int(
            declared_quantity_conflict_lines
        ),
        history_flow_declared_shortfall_units=int(declared_shortfall_units),
        history_flow_invoice_overaccepted_units=int(shipment_overaccepted_units),
        history_flow_invoice_unmapped_lines=int(unmapped_invoice_lines),
        history_flow_invoice_ambiguous_lines=int(ambiguous_invoice_lines),
        history_flow_unmapped_outbound=int(unmapped_outbound),
        history_flow_ambiguous_outbound=int(ambiguous_outbound),
        history_flow_mapping_samples=samples,
        history_flow_finance_reverse_rows=int(finance_reverse_rows),
        history_flow_finance_reverse_units=int(finance_reverse_units),
        history_flow_finance_cancelled_units=int(finance_cancelled_units),
        history_flow_finance_return_units=int(finance_return_units),
        history_flow_finance_fbs_excluded_rows=int(finance_fbs_excluded),
        history_flow_seller_return_units=sum(seller_returns.values()),
        history_flow_fbs_dbs_sold_units=sum(fbs_sold.values()),
        history_flow_incomplete_skus=int(incomplete_skus),
        history_flow_surplus_skus=int(surplus_skus),
        history_candidate_rows=len(rows),
        history_candidate_units=int(candidate_units),
        history_diagnostic_rows=len(diagnostics),
        history_diagnostic_units=int(candidate_units),
        history_sku_diagnostics=diagnostics,
        history_partial_verified=bool(partial),
        history_resort_matching="disabled_not_sku_attributable",
    )
    return legacy.HistoricalLossResult(rows, status)


async def merge_flow_report(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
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
    product_rows = list(products)
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    language = str(getattr(client, "language", "ru") or "ru")
    proxy = r72.CachedInvoiceDetailClient(legacy, client, int(shop_id))
    try:
        invoice_snapshot, invoice_cache_hit = await r71.load_snapshot(
            r67,
            r70,
            legacy,
            proxy,
            int(shop_id),
            max_pages=int(getattr(legacy, "HISTORY_MAX_PAGES", 100)),
            language=language,
        )
        aux_snapshot, aux_cache_hit = await load_auxiliary_snapshot(
            legacy, client, int(shop_id)
        )
    except Exception as error:  # noqa: BLE001 - all source failures fail closed
        scan_status.update(
            history_attempted=True,
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error=f"r75_source:{type(error).__name__}",
            history_formula_version=FORMULA_VERSION,
            history_mapping_strategy=MAPPING_STRATEGY,
        )
        legacy.LOGGER.warning(
            "R75 flow source unavailable shop=%s error_type=%s",
            int(shop_id),
            type(error).__name__,
        )
        return [str(value) for value in unavailable_filters]
    finally:
        r72._apply_metrics(scan_status, proxy)

    seed = dict(aux_snapshot.status)
    seed.update(
        {
            "history_invoices": int(invoice_snapshot.accepted_records),
            "history_invoice_pages": int(invoice_snapshot.pages),
            "history_invoice_lines": int(invoice_snapshot.accepted_lines),
            "history_invoice_detail_calls": int(invoice_snapshot.detail_calls),
            "history_invoice_cache_hit": bool(invoice_cache_hit),
            "history_aux_cache_hit": bool(aux_cache_hit),
        }
    )
    movement_complete = bool(invoice_snapshot.complete and aux_snapshot.complete)
    result = reconcile_flow(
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
    scan_status.update(result.status)

    can_merge = bool(
        result.status.get("history_authoritative")
        or (
            result.status.get("history_partial_verified")
            and result.rows
        )
    )
    if not can_merge:
        return [str(value) for value in unavailable_filters]

    cleared_rows, cleared_units = r70._clear_stale_calculated_missing(merged)
    r70._merge_authoritative_rows(result, merged, row_key)
    scan_status["history_stale_calculated_rows_cleared"] = int(cleared_rows)
    scan_status["history_stale_calculated_units_cleared"] = int(cleared_units)
    scan_status["history_authoritative_merge"] = "replace_nonofficial_not_max"
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = False

    legacy.LOGGER.info(
        "R75 FBO flow reconciliation shop=%s shipped_skus=%s shipped_units=%s "
        "reverse_units=%s seller_returns=%s fbs_dbs_sold=%s rows=%s units=%s "
        "partial=%s mapping_unmatched=%s surplus_skus=%s history_error=%s "
        "authoritative=%s",
        int(shop_id),
        int(result.status.get("history_flow_shipped_skus") or 0),
        int(result.status.get("history_flow_shipped_units") or 0),
        int(result.status.get("history_flow_finance_reverse_units") or 0),
        int(result.status.get("history_flow_seller_return_units") or 0),
        int(result.status.get("history_flow_fbs_dbs_sold_units") or 0),
        len(result.rows),
        sum(int(row.get("missing") or 0) for row in result.rows),
        bool(result.status.get("history_partial_verified")),
        int(result.status.get("history_flow_unmapped_outbound") or 0)
        + int(result.status.get("history_flow_invoice_unmapped_lines") or 0),
        int(result.status.get("history_flow_surplus_skus") or 0),
        str(result.status.get("history_error") or "none"),
        bool(result.status.get("history_authoritative")),
    )
    return []
