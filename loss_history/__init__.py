from __future__ import annotations

"""Compatibility layer for historical FBO movement reconciliation.

The legacy implementation remains in ``loss_history.py``. R55 added
documented SKU identity matching. R59 scopes stable IDs that no longer exist
in the current catalogue and maps documented SKU characteristics. R63's
finance-order inference is retained below only for offline investigation. R64
quarantines it from production because the finance endpoint can return a
partial sales history and therefore cannot be subtracted from all-time FBO
acceptance safely.
"""

import importlib.util
import sys
import time
from collections import defaultdict
from collections.abc import Iterable, Mapping
from pathlib import Path
from typing import Any


_LEGACY_NAME = "_sellerpro_loss_history_legacy_r55"
_LEGACY_PATH = Path(__file__).resolve().parents[1] / "loss_history.py"
_spec = importlib.util.spec_from_file_location(_LEGACY_NAME, _LEGACY_PATH)
if _spec is None or _spec.loader is None:  # pragma: no cover - deployment guard
    raise ImportError("Unable to load historical loss implementation")
_legacy = importlib.util.module_from_spec(_spec)
sys.modules[_LEGACY_NAME] = _legacy
_spec.loader.exec_module(_legacy)

_original_aliases = _legacy._aliases
_original_catalog = _legacy._catalog
_original_invoice_items = _legacy._invoice_items
_original_reconcile_historical_fbo = _legacy.reconcile_historical_fbo

_FINANCE_ACTIVE_STATUSES = {
    "TO_WITHDRAW",
    "PROCESSING",
    "PARTIALLY_CANCELLED",
}
_FINANCE_CANCELLED_STATUSES = {"CANCELED", "CANCELLED"}


def _append_alias(aliases: list[str], prefix: str, value: str) -> None:
    value = str(value or "").strip()
    if not value or value in {"-", "—"}:
        return
    alias = f"{prefix}:{value}"
    if alias not in aliases:
        aliases.append(alias)


def _title_values(source: Mapping[str, Any]) -> list[str]:
    values: list[str] = []
    for field in (
        "skuFullTitle",
        "sku_full_title",
        "skuTitle",
        "sku_title",
        "c",
    ):
        value = _legacy._first(source, field)
        normalized = _legacy._normal_text(value)
        if normalized and normalized not in values:
            values.append(normalized)
    return values


def _product_title_values(source: Mapping[str, Any]) -> list[str]:
    values: list[str] = []
    for field in ("productTitle", "product_title"):
        value = _legacy._first(source, field)
        normalized = _legacy._normal_text(value)
        if normalized and normalized not in values:
            values.append(normalized)
    return values


def _characteristic_values(source: Mapping[str, Any]) -> list[str]:
    values: list[str] = []

    def add(value: Any) -> None:
        if isinstance(value, Mapping):
            for nested in value.values():
                add(nested)
            return
        if isinstance(value, (list, tuple, set)):
            for nested in value:
                add(nested)
            return
        normalized = _legacy._normal_text(value)
        if not normalized:
            return
        candidates = [normalized]
        separated = normalized.replace(";", "|").replace(",", "|")
        candidates.extend(part.strip() for part in separated.split("|"))
        for part in list(candidates):
            for separator in (":", "="):
                if separator in part:
                    candidates.append(part.split(separator, 1)[1].strip())
        for candidate in candidates:
            if candidate and candidate not in values:
                values.append(candidate)

    for field in (
        "skuCharValue",
        "sku_char_value",
        "characteristics",
    ):
        add(_legacy._first(source, field))
    return values


def _enhanced_aliases(source: Mapping[str, Any]) -> tuple[str, ...]:
    aliases = list(_original_aliases(source))

    # Keep both short and full SKU titles because catalogue, invoice, FBS and
    # finance endpoints do not always use the same title representation.
    sku_titles = _title_values(source)
    for title in sku_titles:
        _append_alias(aliases, "title", title)

    product_id = _legacy._identifier(
        _legacy._first(source, "productId", "product_id")
    )
    if product_id:
        _append_alias(aliases, "product", product_id)
        for title in sku_titles:
            _append_alias(aliases, "productsku", f"{product_id}|{title}")
        for characteristic in _characteristic_values(source):
            _append_alias(
                aliases,
                "productchar",
                f"{product_id}|{characteristic}",
            )

    # Finance rows document productTitle + skuTitle and can lack skuId.
    for product_title in _product_title_values(source):
        for sku_title in sku_titles:
            _append_alias(
                aliases,
                "titlesku",
                f"{product_title}|{sku_title}",
            )

    return tuple(aliases)


def _candidate_keys(
    aliases: Iterable[str],
    alias_index: Mapping[str, set[str]],
    prefixes: tuple[str, ...],
) -> set[str]:
    candidates: set[str] = set()
    for alias in aliases:
        if alias.startswith(prefixes):
            candidates.update(alias_index.get(alias, set()))
    return candidates


def _enhanced_resolve_alias(
    source: Mapping[str, Any],
    alias_index: Mapping[str, set[str]],
) -> tuple[str | None, bool]:
    aliases = _enhanced_aliases(source)

    strong_aliases = [
        alias
        for alias in aliases
        if alias.startswith(("sku:", "barcode:", "seller:"))
    ]
    strong = _candidate_keys(
        aliases,
        alias_index,
        ("sku:", "barcode:", "seller:"),
    )
    if len(strong) == 1:
        return next(iter(strong)), False
    if len(strong) > 1:
        return None, True
    if strong_aliases:
        # A documented stable SKU identity that is absent from the current
        # catalogue is an old/deleted SKU. Never reattach it to a current SKU
        # merely because a reused title happens to match.
        return None, False

    product_aliases = [
        alias for alias in aliases if alias.startswith("product:")
    ]
    product_candidates = _candidate_keys(
        aliases,
        alias_index,
        ("product:",),
    )
    if product_aliases and not product_candidates:
        return None, False

    ambiguous = False
    for prefixes in (
        ("productsku:",),
        ("productchar:",),
        ("titlesku:",),
        ("photo:",),
        ("title:",),
        ("product:",),
    ):
        candidates = _candidate_keys(aliases, alias_index, prefixes)
        if len(candidates) == 1:
            return next(iter(candidates)), False
        if len(candidates) > 1:
            ambiguous = True
    return None, ambiguous


def _enhanced_catalog(
    products: Iterable[Any],
    *,
    language: str,
) -> tuple[dict[str, dict[str, Any]], dict[str, set[str]], int]:
    """Add product-scoped aliases that the legacy catalogue omitted.

    ``flatten_sku_rows`` keeps product_id on the flattened row but the legacy
    alias input was built from the raw SKU mapping only. Finance rows therefore
    had ``productId + skuTitle`` while the catalogue index had no matching
    product-scoped key. R55 augments the index after the tested legacy catalogue
    has been built; counters and duplicate-conflict semantics remain unchanged.
    """

    product_rows = [item for item in products if isinstance(item, dict)]
    catalog, alias_index, conflicts = _original_catalog(
        product_rows,
        language=language,
    )

    # Preserve defaultdict-like behaviour expected by the resolver while
    # copying the original sets so no caller-owned structure is mutated.
    enhanced_index: dict[str, set[str]] = defaultdict(set)
    for alias, keys in alias_index.items():
        enhanced_index[alias].update(keys)

    for key, item in catalog.items():
        source = dict(item.get("raw") or {})
        source.update(
            {
                "product_id": item.get("product_id"),
                "product_title": item.get("product_title"),
                "sku_id": item.get("sku_id"),
                "barcode": item.get("barcode"),
                "seller_item_code": item.get("seller_item_code"),
                "sku_full_title": item.get("sku_full_title"),
                "sku_title": item.get("sku_title"),
            }
        )
        extra_aliases = list(_enhanced_aliases(source))
        existing = list(item.get("aliases") or [])
        for alias in extra_aliases:
            enhanced_index[alias].add(key)
            if alias not in existing:
                existing.append(alias)
        item["aliases"] = existing

    return catalog, enhanced_index, conflicts


def _enhanced_invoice_items(
    record: Mapping[str, Any],
) -> Iterable[Mapping[str, Any]]:
    for item in _original_invoice_items(record):
        copied = dict(item)
        # SkuForInvoiceDto exposes the SKU identifier as `id` rather than
        # `skuId`. Translate that documented shape into the canonical resolver
        # field. If a deployment uses a different id semantic, no unique match
        # is made and the normal fail-closed path remains active.
        if _legacy._first(copied, "skuId", "sku_id") is None:
            invoice_sku_id = _legacy._first(copied, "id")
            if invoice_sku_id is not None:
                copied["skuId"] = invoice_sku_id
        yield copied


def _movement_candidates(
    source: Mapping[str, Any],
    alias_index: Mapping[str, set[str]],
) -> set[str]:
    candidates: set[str] = set()
    for alias in _enhanced_aliases(source):
        candidates.update(alias_index.get(alias, set()))
    return candidates


def _stable_identity_is_orphan(
    source: Mapping[str, Any],
    alias_index: Mapping[str, set[str]],
) -> bool:
    aliases = _enhanced_aliases(source)
    for prefixes in (
        ("sku:", "barcode:", "seller:"),
        ("product:",),
    ):
        present = [alias for alias in aliases if alias.startswith(prefixes)]
        if present and not _candidate_keys(aliases, alias_index, prefixes):
            return True
    return False


def _movement_sample(source: Mapping[str, Any], source_name: str) -> str:
    parts = [source_name]
    for label, fields in (
        ("sku", ("skuId", "sku_id", "id")),
        ("product", ("productId", "product_id")),
        ("barcode", ("barcode", "barCode")),
        ("seller", ("sellerItemCode", "seller_item_code", "article")),
        ("order", ("orderId", "order_id")),
    ):
        value = _legacy._identifier(_legacy._first(source, *fields))
        if value:
            parts.append(f"{label}={value[:60]}")
    title = _legacy._normal_text(
        _legacy._first(source, "skuFullTitle", "skuTitle", "skuCharValue")
    )
    if title:
        parts.append(f"title={title[:80]}")
    return ",".join(parts)


def _finance_dedupe_key(source: Mapping[str, Any], index: int) -> str:
    row_id = _legacy._identifier(_legacy._first(source, "id"))
    if row_id:
        return f"id:{row_id}"
    values = (
        _legacy._identifier(_legacy._first(source, "orderId", "order_id")),
        _legacy._identifier(_legacy._first(source, "productId", "product_id")),
        _legacy._normal_text(_legacy._first(source, "skuTitle", "skuFullTitle")),
        _legacy._identifier(_legacy._first(source, "dateIssued", "date")),
        _legacy._identifier(_legacy._first(source, "amount", "quantity")),
        _legacy._identifier(_legacy._first(source, "amountReturns", "returnAmount")),
        _legacy._identifier(_legacy._first(source, "cancelled", "canceled")),
    )
    if any(values):
        return "row:" + "|".join(values)
    return f"index:{index}"


def _reconcile_historical_fbo_r63(
    products: Iterable[Any],
    invoices: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    *,
    shop_id: int,
    language: str = "ru",
    fbs_orders: Iterable[Mapping[str, Any]] = (),
    finance_orders: Iterable[Mapping[str, Any]] = (),
    movement_complete: bool = True,
    catalog_complete: bool = True,
    status_seed: Mapping[str, Any] | None = None,
    now: float | None = None,
) -> Any:
    """Reconcile each current SKU from comparable, documented movements.

    The product endpoint's ``quantitySold``/``quantityReturned`` counters are
    intentionally ignored: they are not a lifetime ledger comparable with all
    accepted invoices. Finance order items supply fulfilled and returned units.
    A bad or ambiguous old SKU quarantines only the affected current SKU.
    """

    product_rows = [item for item in products if isinstance(item, Mapping)]
    invoice_rows = [dict(item) for item in invoices if isinstance(item, Mapping)]
    return_rows = [dict(item) for item in returns if isinstance(item, Mapping)]
    fbs_rows = [dict(item) for item in fbs_orders if isinstance(item, Mapping)]
    finance_rows = [dict(item) for item in finance_orders if isinstance(item, Mapping)]
    catalog, alias_index, duplicate_conflicts = _enhanced_catalog(
        product_rows,
        language=language,
    )

    accepted: defaultdict[str, int] = defaultdict(int)
    seller_returns: defaultdict[str, int] = defaultdict(int)
    finance_gross: defaultdict[str, int] = defaultdict(int)
    finance_returns: defaultdict[str, int] = defaultdict(int)
    fbo_net_sold: defaultdict[str, int] = defaultdict(int)
    buyer_returns_in_transit: defaultdict[str, int] = defaultdict(int)
    finance_prices: dict[str, tuple[float, float]] = {}
    incomplete_keys: set[str] = set()
    incomplete_reasons: defaultdict[str, set[str]] = defaultdict(set)
    invoice_unmatched: set[str] = set()
    invoice_orphans: set[str] = set()
    invoice_unmatched_samples: list[str] = []
    invoice_orphan_samples: list[str] = []
    unmatched_samples: list[str] = []
    orphan_samples: list[str] = []
    unmatched_sources: defaultdict[str, int] = defaultdict(int)
    orphan_sources: defaultdict[str, int] = defaultdict(int)
    outbound_unmatched = 0
    outbound_orphans = 0
    ambiguous_movements = 0
    invalid_movements = 0

    def quarantine(keys: Iterable[str], reason: str) -> None:
        for key in keys:
            incomplete_keys.add(key)
            incomplete_reasons[key].add(reason)

    def resolve(
        source: Mapping[str, Any],
        source_name: str,
        *,
        invoice: bool = False,
    ) -> str | None:
        nonlocal outbound_unmatched, outbound_orphans, ambiguous_movements
        key, ambiguous = _enhanced_resolve_alias(source, alias_index)
        if key is not None:
            return key
        sample = _movement_sample(source, source_name)
        candidates = _movement_candidates(source, alias_index)
        orphan = _stable_identity_is_orphan(source, alias_index) or not candidates
        if orphan:
            if invoice:
                invoice_orphans.add(sample)
                if len(invoice_orphan_samples) < 8:
                    invoice_orphan_samples.append(sample)
            else:
                outbound_orphans += 1
                orphan_sources[source_name] += 1
                if len(orphan_samples) < 8:
                    orphan_samples.append(sample)
            return None
        if ambiguous:
            ambiguous_movements += 1
        quarantine(candidates, f"{source_name}_mapping_incomplete")
        if invoice:
            invoice_unmatched.add(sample)
            if len(invoice_unmatched_samples) < 8:
                invoice_unmatched_samples.append(sample)
        else:
            outbound_unmatched += 1
            unmatched_sources[source_name] += 1
            if len(unmatched_samples) < 8:
                unmatched_samples.append(sample)
        return None

    for record in invoice_rows:
        for item in _enhanced_invoice_items(record):
            key = resolve(item, "invoices", invoice=True)
            amount = _legacy._quantity(item, "quantityAccepted")
            if amount is None:
                invalid_movements += 1
                if key is not None:
                    quarantine((key,), "invoice_quantity_invalid")
                continue
            if amount <= 0 or key is None:
                continue
            accepted[key] += amount

    for record in return_rows:
        for item in _legacy._return_items(record):
            key = resolve(item, "returns")
            packed = _legacy._quantity(item, "packedAmount")
            requested = _legacy._quantity(item, "amount", "quantity")
            amount = packed if packed is not None and packed > 0 else requested
            if amount is None:
                invalid_movements += 1
                if key is not None:
                    quarantine((key,), "return_quantity_invalid")
                continue
            if amount <= 0 or key is None:
                continue
            seller_returns[key] += amount

    fbs_order_ids: set[str] = set()
    for order in fbs_rows:
        order_id = _legacy._identifier(
            _legacy._first(order, "id", "orderId", "customerOrderId")
        )
        if order_id:
            fbs_order_ids.add(order_id)

    current_time = float(now if now is not None else time.time())
    grace_cutoff = current_time - _legacy.BUYER_RETURN_GRACE_DAYS * 86_400
    finance_cutoff = current_time - _legacy.HISTORY_FINANCE_KEEP_DAYS * 86_400
    seen_finance: set[str] = set()
    finance_fbo_rows = 0
    finance_fbs_excluded = 0
    finance_cancelled_units = 0
    finance_return_units = 0
    finance_gross_units = 0

    for index, item in enumerate(finance_rows):
        dedupe_key = _finance_dedupe_key(item, index)
        if dedupe_key in seen_finance:
            continue
        seen_finance.add(dedupe_key)
        finance_order_id = _legacy._identifier(
            _legacy._first(item, "orderId", "order_id")
        )
        if finance_order_id and finance_order_id in fbs_order_ids:
            finance_fbs_excluded += 1
            continue

        amount = _legacy._quantity(item, "amount", "quantity")
        returned = _legacy._quantity(item, "amountReturns", "returnAmount")
        cancelled = _legacy._quantity(item, "cancelled", "canceled")
        if amount is None:
            key = resolve(item, "finance")
            invalid_movements += 1
            if key is not None:
                quarantine((key,), "finance_amount_invalid")
            continue
        returned = int(returned or 0)
        cancelled = int(cancelled or 0)
        status = _legacy._status_code(
            _legacy._first(item, "status", "orderStatus", "state")
        )
        if status in _FINANCE_CANCELLED_STATUSES:
            finance_cancelled_units += amount
            continue
        elif status and status not in _FINANCE_ACTIVE_STATUSES:
            key = resolve(item, "finance")
            invalid_movements += 1
            if key is not None:
                quarantine((key,), "finance_status_unknown")
            continue
        if cancelled > amount or returned > amount - cancelled:
            key = resolve(item, "finance")
            invalid_movements += 1
            if key is not None:
                quarantine((key,), "finance_quantity_inconsistent")
            continue
        key = resolve(item, "finance")
        if key is None:
            continue

        fulfilled = amount - cancelled
        net_sold = fulfilled - returned
        finance_fbo_rows += 1
        finance_gross_units += fulfilled
        finance_return_units += returned
        finance_cancelled_units += cancelled
        finance_gross[key] += fulfilled
        finance_returns[key] += returned
        fbo_net_sold[key] += net_sold

        event_time = _legacy._timestamp(
            _legacy._first(item, "dateIssued", "date", "createdAt")
        )
        if returned > 0 and (event_time is None or event_time >= grace_cutoff):
            buyer_returns_in_transit[key] += returned
        price = _legacy._number(item, "sellerPrice", "sellPrice", "price")
        if price and (event_time is None or event_time >= finance_cutoff):
            previous = finance_prices.get(key)
            timestamp = event_time or 0.0
            if previous is None or timestamp >= previous[0]:
                finance_prices[key] = (timestamp, price)

    rows: list[dict[str, Any]] = []
    accepted_skus = len(accepted)
    complete_skus = 0
    inconsistent_skus = 0
    reason_counts: defaultdict[str, int] = defaultdict(int)
    skipped_samples: list[str] = []

    for key, accepted_qty in accepted.items():
        item = catalog.get(key)
        if item is None:
            inconsistent_skus += 1
            reason_counts["catalog_row_missing"] += 1
            continue
        if key in incomplete_keys:
            inconsistent_skus += 1
            for reason in sorted(incomplete_reasons[key]):
                reason_counts[reason] += 1
            if len(skipped_samples) < 8:
                skipped_samples.append(key)
            continue
        if item.get("duplicate_conflict"):
            inconsistent_skus += 1
            reason_counts["duplicate_catalog_conflict"] += 1
            continue

        counters = item.get("counters") or {}
        required_stock = ("active", "photo_studio", "archived", "defected")
        if any(counters.get(name) is None for name in required_stock):
            inconsistent_skus += 1
            reason_counts["stock_counters_incomplete"] += 1
            continue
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
        net_sold = int(fbo_net_sold.get(key) or 0)
        seller_returned = int(seller_returns.get(key) or 0)
        buyer_in_transit = int(buyer_returns_in_transit.get(key) or 0)
        accounted = net_sold + current_stock + seller_returned + buyer_in_transit
        if accounted > accepted_qty:
            inconsistent_skus += 1
            reason_counts["accounted_gt_accepted"] += 1
            continue

        complete_skus += 1
        reason_counts["complete"] += 1
        gap = accepted_qty - accounted
        if gap <= 0:
            continue
        price = finance_prices.get(key, (0.0, 0.0))[1] or item.get("price")
        rows.append(
            {
                "sku_key": key,
                "product_id": item.get("product_id"),
                "product_title": item.get("product_title"),
                "sku_id": item.get("sku_id"),
                "sku_title": item.get("sku_title"),
                "sku_full_title": item.get("sku_full_title"),
                "barcode": item.get("barcode"),
                "seller_item_code": item.get("seller_item_code"),
                "price": price,
                "commission": item.get("commission"),
                "accepted": accepted_qty,
                "sold": net_sold,
                "gross_sold": int(finance_gross.get(key) or 0),
                "buyer_returned": int(finance_returns.get(key) or 0),
                "net_sold": net_sold,
                "fbs_sold": 0,
                "fbs_net_sold": 0,
                "fbo_sold": net_sold,
                "fbo_net_sold": net_sold,
                "current_stock": current_stock,
                "seller_returns": seller_returned,
                "buyer_returns_in_transit": buyer_in_transit,
                "compensated": 0,
                "accounted": accounted,
                "gap": gap,
                "missing": gap,
                "defected": 0,
                "confirmed_loss": False,
                "claim_eligible": True,
                "reconciliation_complete": True,
                "evidence_level": "historical_fbo_reconciliation",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO"],
                "loss_all_time": True,
                "loss_only": True,
            }
        )

    inputs_complete = bool(movement_complete and catalog_complete)
    scope_complete = bool(
        accepted_skus > 0
        and complete_skus == accepted_skus
        and inconsistent_skus == 0
    )
    available = bool(inputs_complete and accepted_skus > 0 and complete_skus > 0)
    zero_authoritative = bool(available and scope_complete)
    if not movement_complete:
        error = str((status_seed or {}).get("history_error") or "movement_incomplete")
    elif not catalog_complete:
        error = "catalog_incomplete"
    elif accepted_skus <= 0:
        error = "accepted_baseline_empty"
    elif complete_skus <= 0:
        error = "sku_coverage_empty"
    elif not scope_complete:
        error = "partial_sku_coverage"
    else:
        error = ""

    diagnostic_rows = list(rows)
    if not inputs_complete:
        rows = []
    rows.sort(
        key=lambda row: (
            -int(row.get("missing") or 0),
            str(row.get("product_title") or "").casefold(),
            str(row.get("sku_id") or row.get("barcode") or ""),
        )
    )
    status = dict(status_seed or {})
    status.update(
        {
            "history_attempted": True,
            "history_sources_loaded": bool(movement_complete),
            "history_catalog_complete": bool(catalog_complete),
            "history_available": available,
            "history_authoritative": available,
            "history_zero_authoritative": zero_authoritative,
            "history_model_supported": True,
            "history_scan_skipped_reason": "",
            "history_error": error,
            "history_shop_id": int(shop_id),
            "history_formula_version": 6,
            "history_mapping_strategy": "r63_finance_order_item_ledger",
            "history_current_products": len(product_rows),
            "history_current_skus": len(catalog),
            "history_accepted_skus": accepted_skus,
            "history_complete_skus": complete_skus,
            "history_inconsistent_skus": inconsistent_skus,
            "history_skipped_skus": inconsistent_skus,
            "history_scope_complete": scope_complete,
            "history_catalog_duplicate_conflicts": duplicate_conflicts,
            "history_balance_reason_counts": dict(sorted(reason_counts.items())),
            "history_missing_invoice_skus": len(invoice_unmatched),
            "history_orphan_invoice_skus": len(invoice_orphans),
            "history_invoice_unmatched_samples": invoice_unmatched_samples,
            "history_invoice_orphan_samples": invoice_orphan_samples,
            "history_unmatched_outbound_rows": outbound_unmatched,
            "history_orphan_outbound_rows": outbound_orphans,
            "history_unmatched_outbound_by_source": dict(sorted(unmatched_sources.items())),
            "history_orphan_outbound_by_source": dict(sorted(orphan_sources.items())),
            "history_unmatched_samples": unmatched_samples,
            "history_orphan_samples": orphan_samples,
            "history_skipped_sku_samples": skipped_samples,
            "history_ambiguous_movements": ambiguous_movements,
            "history_invalid_movements": invalid_movements,
            "history_finance_fbo_rows": finance_fbo_rows,
            "history_finance_fbs_excluded_rows": finance_fbs_excluded,
            "history_finance_gross_units": finance_gross_units,
            "history_finance_return_units": finance_return_units,
            "history_finance_cancelled_units": finance_cancelled_units,
            "history_candidate_rows": len(rows),
            "history_candidate_units": sum(int(row["missing"]) for row in rows),
            "history_diagnostic_rows": len(diagnostic_rows),
            "history_diagnostic_units": sum(
                int(row["missing"]) for row in diagnostic_rows
            ),
        }
    )
    return _legacy.HistoricalLossResult(rows, status)


async def _merge_historical_fbo_report_r63(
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
    """Merge complete per-SKU history into the production loss report."""

    remaining = [str(value) for value in unavailable_filters]
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    result = await _legacy.load_historical_fbo_losses(
        client,
        shop_id,
        products,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )
    scan_status.update(result.status)
    if not result.status.get("history_available"):
        return remaining

    for source in result.rows:
        row = dict(source)
        key = row_key(row)
        current = merged.get(key)
        if current is None:
            merged[key] = row
            continue
        historical_gap = int(row.get("missing") or 0)
        official_gap = int(current.get("missing") or 0)
        current["historical_gap"] = historical_gap
        current["historical_accepted"] = row.get("accepted")
        current["historical_accounted"] = row.get("accounted")
        if historical_gap > official_gap:
            preserved_defected = int(current.get("defected") or 0)
            preserved_defected_source = current.get("defected_source")
            for field, value in row.items():
                if field != "source_filters":
                    current[field] = value
            if preserved_defected > int(current.get("defected") or 0):
                current["defected"] = preserved_defected
                current["defected_source"] = preserved_defected_source
        source_filters = list(current.get("source_filters") or [])
        if "HISTORICAL_FBO" not in source_filters:
            source_filters.append("HISTORICAL_FBO")
        current["source_filters"] = source_filters

    usable_result = bool(result.rows) or bool(
        result.status.get("history_zero_authoritative")
    )
    if not usable_result:
        return remaining
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = False
    return []


# Functions defined in the legacy module resolve these names from that module's
# globals at call time, so patching only the identity helpers leaves the rest of
# the reconciliation implementation untouched.
_legacy._aliases = _enhanced_aliases
_legacy._catalog = _enhanced_catalog
_legacy._resolve_alias = _enhanced_resolve_alias
_legacy._invoice_items = _enhanced_invoice_items
_legacy.reconcile_historical_fbo = _reconcile_historical_fbo_r63
_legacy.HISTORICAL_FBO_REPORT_ENABLED = False

for _name in dir(_legacy):
    if _name.startswith("__"):
        continue
    globals()[_name] = getattr(_legacy, _name)

reconcile_historical_fbo = _reconcile_historical_fbo_r63
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
clear_history_cache = _legacy.clear_history_cache
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback
merge_historical_fbo_report = _legacy.merge_historical_fbo_report

_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R64_LOADED: production_history_inference=False "
    "reason=finance_order_history_incomplete official_quantity_missing_only=True"
)

__all__ = [
    "HistoricalLossResult",
    "FBS_STATUSES",
    "HISTORY_FBS_PAGE_SIZE",
    "HISTORY_FINANCE_PAGE_SIZE",
    "HISTORY_INVOICE_PAGE_SIZE",
    "clear_history_cache",
    "load_historical_fbo_losses",
    "merge_historical_fbo_fallback",
    "merge_historical_fbo_report",
    "reconcile_historical_fbo",
]
