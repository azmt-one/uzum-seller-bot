from __future__ import annotations

"""Loss-only adapter from existing Uzum history snapshots to R97 ledger events.

This module is deliberately conservative.  It reuses the already hardened
invoice/catalog identity mapping from the historical loss pipeline, but it does
not inherit that pipeline's claim that an arithmetic gap is automatically an
exact loss.

Only fields whose semantics are already established in the project are emitted
as ledger events.  Missing primary sources (currently compensation and explicit
warehouse write-off history) remain explicitly incomplete.  Market Plus is not
accepted as an input source here.
"""

import hashlib
import json
import logging
import time
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any

from app.loss_registry import (
    LedgerEvent,
    OperationStatus,
    OperationType,
    ReconciliationResult,
    SourceCompleteness,
    reconcile_shop,
)

LOGGER = logging.getLogger("loss_evidence_adapter")

SELLER_PRODUCTS_ENDPOINT = "/v1/product/shop/:shop_id"
SELLER_INVOICES_ENDPOINT = "/v1/shop/:shop_id/invoice+/invoice/products"
SELLER_RETURNS_ENDPOINT = "/v1/shop/:shop_id/return+/return/:return_id"
SELLER_FINANCE_ENDPOINT = "/v1/finance/orders"
SELLER_FBS_ENDPOINT = "/v2/fbs/orders"


@dataclass(frozen=True, slots=True)
class R97AdapterSnapshot:
    shop_id: int
    events: tuple[LedgerEvent, ...]
    known_skus: tuple[str, ...]
    source_completeness: SourceCompleteness
    diagnostics: Mapping[str, Any]

    def reconcile(self) -> ReconciliationResult:
        return reconcile_shop(
            self.shop_id,
            self.events,
            self.source_completeness,
            known_skus=self.known_skus,
        )


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    return str(value).strip()


def _positive_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = int(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if number >= 0 else None


def _utc_text_from_timestamp(value: float) -> str:
    return datetime.fromtimestamp(float(value), tz=timezone.utc).isoformat()


def _event_time_text(legacy: Any, source: Mapping[str, Any], *names: str) -> str:
    value = legacy._first(source, *names)
    if isinstance(value, str) and value.strip():
        parsed = legacy._timestamp(value)
        if parsed is not None:
            return _utc_text_from_timestamp(parsed)
        return ""
    parsed = legacy._timestamp(value)
    if parsed is None:
        return ""
    return _utc_text_from_timestamp(parsed)


def _catalog_sku(item: Mapping[str, Any], fallback_key: str) -> str:
    for field in ("sku_id", "barcode", "seller_item_code"):
        value = _identifier(item.get(field))
        if value:
            return value
    return "" if fallback_key.startswith("fallback:") else _identifier(fallback_key)


def _source_id(*parts: Any) -> str:
    raw = "\x1f".join(_identifier(value) for value in parts)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]


def _header(record: Mapping[str, Any]) -> Mapping[str, Any]:
    value = record.get("header")
    return value if isinstance(value, Mapping) else record


def _invoice_id(legacy: Any, record: Mapping[str, Any]) -> str:
    header = _header(record)
    return _identifier(legacy._first(header, "id", "invoiceId", "invoice_id"))


def _return_id(legacy: Any, record: Mapping[str, Any]) -> str:
    header = _header(record)
    return _identifier(legacy._first(header, "id", "returnId", "return_id"))


def _catalog_indexes(
    legacy: Any,
    r75: Any,
    products: Iterable[Any],
    *,
    language: str,
) -> tuple[
    dict[str, dict[str, Any]],
    Mapping[str, set[str]],
    Mapping[tuple[str, str], set[str]],
    int,
]:
    return r75._catalog_with_product_title_index(
        legacy,
        [dict(row) for row in products if isinstance(row, Mapping)],
        language=language,
    )


def adapt_r75_history(
    *,
    legacy: Any,
    r70: Any,
    r75: Any,
    shop_id: int,
    products: Iterable[Any],
    invoice_wrappers: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    fbs_orders: Iterable[Mapping[str, Any]],
    finance_orders: Iterable[Mapping[str, Any]],
    invoice_complete: bool,
    auxiliary_complete: bool,
    catalog_complete: bool,
    observed_at: str | None = None,
    language: str = "ru",
    source_errors: Mapping[str, str] | None = None,
) -> R97AdapterSnapshot:
    """Normalize already-fetched Uzum records without inventing missing sources.

    Important publication rule: ``quantityToStock`` is a declared/planned
    reception quantity, not proof that every declared unit entered Uzum custody.
    It is therefore emitted as ``FBO_SENT`` with ``UNKNOWN`` status.  A
    sent-vs-accepted reception discrepancy can become a candidate, never an
    exact confirmed loss, unless a future primary source proves physical handoff.
    """

    shop_id = int(shop_id)
    observed_at = str(observed_at or datetime.now(timezone.utc).isoformat())
    product_rows = [dict(row) for row in products if isinstance(row, Mapping)]
    invoice_rows = [dict(row) for row in invoice_wrappers if isinstance(row, Mapping)]
    return_rows = [dict(row) for row in returns if isinstance(row, Mapping)]
    fbs_rows = [dict(row) for row in fbs_orders if isinstance(row, Mapping)]
    finance_rows = [dict(row) for row in finance_orders if isinstance(row, Mapping)]

    catalog, alias_index, product_title_index, duplicate_conflicts = _catalog_indexes(
        legacy,
        r75,
        product_rows,
        language=language,
    )

    known_skus: set[str] = set()
    key_to_sku: dict[str, str] = {}
    for key, item in catalog.items():
        sku = _catalog_sku(item, str(key))
        if sku:
            known_skus.add(sku)
            key_to_sku[str(key)] = sku

    errors: dict[str, str] = {
        str(key): str(value)
        for key, value in dict(source_errors or {}).items()
        if str(value).strip()
    }
    identity_errors: list[str] = []
    parser_errors: list[str] = []
    events: list[LedgerEvent] = []

    def fail_identity(code: str) -> None:
        if code not in identity_errors:
            identity_errors.append(code)

    def fail_parser(code: str) -> None:
        if code not in parser_errors:
            parser_errors.append(code)

    def resolve_key(source: Mapping[str, Any], source_name: str) -> str | None:
        key, ambiguous = r75._resolve(
            legacy,
            source,
            alias_index,
            product_title_index,
        )
        if key is None:
            fail_identity(
                f"{source_name}:{'ambiguous' if ambiguous else 'unmapped'}"
            )
            return None
        sku = key_to_sku.get(str(key))
        if not sku:
            fail_identity(f"{source_name}:strong_sku_missing")
            return None
        return str(key)

    def add_event(
        *,
        key: str,
        operation_type: OperationType,
        quantity: int,
        occurred_at: str,
        source_endpoint: str,
        source_record_id: str,
        operation_id: str,
        supply_id: str | None = None,
        operation_status: OperationStatus = OperationStatus.FINAL,
        warehouse_id: str | None = None,
    ) -> None:
        if quantity <= 0:
            return
        item = catalog.get(key) or {}
        sku = key_to_sku.get(key, "")
        if not sku:
            fail_identity("event:strong_sku_missing")
            return
        if not occurred_at:
            fail_parser(f"{operation_type.value}:occurred_at_missing")
            return
        events.append(
            LedgerEvent(
                shop_id=shop_id,
                sku=sku,
                barcode=_identifier(item.get("barcode")) or None,
                product_id=_identifier(item.get("product_id")) or None,
                product_name=str(item.get("product_title") or "").strip() or None,
                operation_id=operation_id,
                supply_id=supply_id,
                warehouse_id=warehouse_id,
                operation_type=operation_type,
                operation_status=operation_status,
                quantity=int(quantity),
                occurred_at=occurred_at,
                source_endpoint=source_endpoint,
                source_record_id=source_record_id,
            )
        )

    # FBO invoices: accepted quantity is proven custody. quantityToStock is only
    # a declaration/planned quantity and must never auto-confirm a reception loss.
    invoice_lines = 0
    for wrapper in invoice_rows:
        header = _header(wrapper)
        status = r75._status(legacy, header)
        if status and status != "ACCEPTED":
            continue
        invoice_id = _invoice_id(legacy, wrapper)
        if not invoice_id:
            fail_identity("invoice:id_missing")
            continue
        occurred_at = _event_time_text(
            legacy,
            header,
            "dateAccepted",
            "acceptedDate",
            "acceptedAt",
            "updatedAt",
            "dateUpdated",
            "dateCreated",
            "createdAt",
        )
        raw_items = wrapper.get("_r70_items")
        if not isinstance(raw_items, list):
            fail_parser(f"invoice:{invoice_id}:items_missing")
            continue
        for position, raw in enumerate(raw_items):
            if not isinstance(raw, Mapping):
                fail_parser(f"invoice:{invoice_id}:item_invalid")
                continue
            item = dict(raw)
            key = resolve_key(item, "invoice")
            if key is None:
                continue
            invoice_lines += 1
            to_stock, to_conflict, _ = r70._quantity_from_tree(
                item,
                r70._TO_STOCK_KEYS,
            )
            accepted, accepted_conflict, _ = r70._quantity_from_tree(
                item,
                r70._ACCEPTED_KEYS,
            )
            if to_conflict or accepted_conflict:
                fail_parser(f"invoice:{invoice_id}:quantity_conflict")
                continue
            if accepted is None:
                fail_parser(f"invoice:{invoice_id}:accepted_missing")
                continue
            accepted_qty = max(0, int(accepted))
            declared_qty = None if to_stock is None else max(0, int(to_stock))
            record_base = f"invoice:{invoice_id}:sku:{key}:line:{position}"
            if declared_qty is not None and declared_qty > 0:
                add_event(
                    key=key,
                    operation_type=OperationType.FBO_SENT,
                    quantity=declared_qty,
                    occurred_at=occurred_at,
                    source_endpoint=SELLER_INVOICES_ENDPOINT,
                    source_record_id=record_base + ":declared",
                    operation_id=invoice_id,
                    supply_id=invoice_id,
                    operation_status=OperationStatus.UNKNOWN,
                )
            if accepted_qty > 0:
                add_event(
                    key=key,
                    operation_type=OperationType.FBO_ACCEPTED,
                    quantity=accepted_qty,
                    occurred_at=occurred_at,
                    source_endpoint=SELLER_INVOICES_ENDPOINT,
                    source_record_id=record_base + ":accepted",
                    operation_id=invoice_id,
                    supply_id=invoice_id,
                    operation_status=OperationStatus.FINAL,
                )

            defected = max(
                _positive_int(legacy._first(
                    item,
                    "quantityDefected",
                    "defectedQuantity",
                    "defectiveQuantity",
                    "damagedQuantity",
                )) or 0,
                0,
            )
            rejected = max(
                _positive_int(legacy._first(
                    item,
                    "quantityNotAccepted",
                    "notAcceptedQuantity",
                    "quantityRejected",
                    "rejectedQuantity",
                    "rejectQuantity",
                )) or 0,
                _positive_int(legacy._first(
                    item,
                    "quantityMissing",
                    "missingQuantity",
                    "shortageQuantity",
                )) or 0,
                defected,
            )
            if defected:
                add_event(
                    key=key,
                    operation_type=OperationType.FBO_ACCEPTANCE_DEFECT,
                    quantity=defected,
                    occurred_at=occurred_at,
                    source_endpoint=SELLER_INVOICES_ENDPOINT,
                    source_record_id=record_base + ":defected",
                    operation_id=invoice_id,
                    supply_id=invoice_id,
                )
            if rejected > defected:
                add_event(
                    key=key,
                    operation_type=OperationType.FBO_ACCEPTANCE_REJECTED,
                    quantity=rejected - defected,
                    occurred_at=occurred_at,
                    source_endpoint=SELLER_INVOICES_ENDPOINT,
                    source_record_id=record_base + ":rejected",
                    operation_id=invoice_id,
                    supply_id=invoice_id,
                )

    # FBS/DBS order history is needed only to isolate FBO units from the
    # documented aggregate quantitySold counter. It is not emitted as FBO sales.
    seen_fbs: set[str] = set()
    fbs_order_ids: set[str] = set()
    fbs_sold: defaultdict[str, int] = defaultdict(int)
    for index, order in enumerate(fbs_rows):
        order_id = _identifier(
            legacy._first(order, "id", "orderId", "customerOrderId")
        )
        if not order_id:
            fail_identity("fbs:order_id_missing")
            continue
        scheme = legacy._status_code(legacy._first(order, "scheme"))
        status = r75._status(legacy, order)
        if not status:
            fail_parser(f"fbs:{order_id}:status_missing")
            continue
        dedupe = f"{scheme}:{order_id}"
        if dedupe in seen_fbs:
            continue
        seen_fbs.add(dedupe)
        fbs_order_ids.add(order_id)
        if status != "COMPLETED" or legacy._is_canceled(order):
            continue
        for raw in legacy._order_items(order):
            if not isinstance(raw, Mapping):
                fail_parser(f"fbs:{order_id}:item_invalid")
                continue
            amount = legacy._quantity(raw, "amount", "quantity")
            if amount is None or amount <= 0:
                continue
            key = resolve_key(raw, "fbs")
            if key is not None:
                fbs_sold[key] += int(amount)

    # Current product rows provide a current physical FBO snapshot plus a
    # documented aggregate quantitySold. FBS/DBS history is subtracted first.
    stock_events = 0
    sale_events = 0
    for key, item in catalog.items():
        sku = key_to_sku.get(str(key))
        if not sku:
            continue
        counters = item.get("counters")
        if not isinstance(counters, Mapping):
            fail_parser(f"catalog:{sku}:counters_missing")
            continue
        sold_total = _positive_int(counters.get("sold"))
        if sold_total is None:
            fail_parser(f"catalog:{sku}:sold_missing")
        else:
            fbs_qty = int(fbs_sold.get(str(key)) or 0)
            if fbs_qty > sold_total:
                fail_parser(f"catalog:{sku}:fbs_sold_gt_total_sold")
            else:
                fbo_sold = int(sold_total) - fbs_qty
                if fbo_sold > 0:
                    add_event(
                        key=str(key),
                        operation_type=OperationType.SALE,
                        quantity=fbo_sold,
                        occurred_at=observed_at,
                        source_endpoint=(
                            SELLER_PRODUCTS_ENDPOINT + "+" + SELLER_FBS_ENDPOINT
                        ),
                        source_record_id=f"aggregate-fbo-sold:{shop_id}:{sku}:{observed_at}",
                        operation_id=f"aggregate-fbo-sold:{sku}",
                        supply_id=None,
                    )
                    sale_events += 1
        stock_names = (
            "active",
            "photo_studio",
            "archived",
            "defected",
            "additional",
            "pending",
        )
        stock_values: list[int] = []
        for name in stock_names:
            value = _positive_int(counters.get(name))
            if value is None:
                fail_parser(f"catalog:{sku}:stock_{name}_missing")
                break
            stock_values.append(value)
        else:
            add_event(
                key=str(key),
                operation_type=OperationType.STOCK_SNAPSHOT,
                quantity=sum(stock_values),
                occurred_at=observed_at,
                source_endpoint=SELLER_PRODUCTS_ENDPOINT,
                source_record_id=f"fbo-stock:{shop_id}:{sku}:{observed_at}",
                operation_id=f"fbo-stock:{sku}",
                supply_id=None,
                warehouse_id="__ALL_FBO__",
            )
            stock_events += 1

    # Completed seller returns are proven movements out of Uzum custody.
    return_events = 0
    for record in return_rows:
        return_id = _return_id(legacy, record)
        if not return_id:
            fail_identity("return:id_missing")
            continue
        header = _header(record)
        occurred_at = _event_time_text(
            legacy,
            header,
            "completedDate",
            "executionDate",
            "updatedAt",
            "dateUpdated",
            "dateCreated",
            "createdAt",
        )
        for position, raw in enumerate(legacy._return_items(record)):
            if not isinstance(raw, Mapping):
                fail_parser(f"return:{return_id}:item_invalid")
                continue
            amount = r75._return_amount(legacy, record, raw)
            if amount <= 0:
                continue
            key = resolve_key(raw, "return")
            if key is None:
                continue
            add_event(
                key=key,
                operation_type=OperationType.SELLER_RETURN_FROM_WAREHOUSE,
                quantity=int(amount),
                occurred_at=occurred_at,
                source_endpoint=SELLER_RETURNS_ENDPOINT,
                source_record_id=f"return:{return_id}:sku:{key}:line:{position}",
                operation_id=return_id,
                supply_id=None,
            )
            return_events += 1

    # Recent buyer cancellations/returns are still physically outside current
    # FBO stock. Map them as a known out-of-warehouse movement. This intentionally
    # uses OTHER_CONFIRMED_OUT because the current registry core does not yet
    # include CUSTOMER_RETURN_IN_TRANSIT in expected-stock arithmetic.
    reverse_events = 0
    grace_cutoff = time.time() - int(r75.BUYER_REVERSE_GRACE_DAYS) * 86_400
    seen_finance: set[str] = set()
    for index, raw in enumerate(finance_rows):
        row_id = _identifier(legacy._first(raw, "id"))
        order_id = _identifier(legacy._first(raw, "orderId", "order_id"))
        dedupe = row_id or _source_id(
            order_id,
            legacy._first(raw, "productId", "product_id"),
            legacy._first(raw, "skuTitle", "skuFullTitle"),
            legacy._first(raw, "date", "dateIssued", "createdAt"),
            index,
        )
        if dedupe in seen_finance:
            continue
        seen_finance.add(dedupe)
        if order_id and order_id in fbs_order_ids:
            continue
        event_ts = legacy._timestamp(
            legacy._first(raw, "date", "dateIssued", "createdAt")
        )
        if event_ts is not None and event_ts < grace_cutoff:
            continue
        reverse_units, _cancelled, _buyer_returns = r75._finance_reverse_units(
            legacy,
            raw,
        )
        if reverse_units <= 0:
            continue
        key = resolve_key(raw, "finance_reverse")
        if key is None:
            continue
        occurred_at = (
            _utc_text_from_timestamp(event_ts) if event_ts is not None else ""
        )
        add_event(
            key=key,
            operation_type=OperationType.OTHER_CONFIRMED_OUT,
            quantity=int(reverse_units),
            occurred_at=occurred_at,
            source_endpoint=SELLER_FINANCE_ENDPOINT,
            source_record_id=f"finance-reverse:{dedupe}:sku:{key}",
            operation_id=row_id or order_id or dedupe,
            supply_id=None,
        )
        reverse_events += 1

    # These two source classes are intentionally unresolved in the current
    # production contract.  A zero observed in existing code is not evidence
    # that no compensation/write-off happened.
    errors.setdefault(
        "compensations",
        "NO_PROVEN_SKU_LEVEL_COMPENSATION_SOURCE",
    )
    errors.setdefault(
        "defects_writeoffs",
        "NO_PROVEN_SKU_LEVEL_WRITE_OFF_SOURCE",
    )

    if duplicate_conflicts:
        fail_identity(f"catalog:duplicate_conflicts={int(duplicate_conflicts)}")
    if not catalog:
        fail_parser("catalog:empty")

    sources = {
        "fbo_supplies": bool(invoice_complete and invoice_lines > 0),
        "sales": bool(catalog_complete and auxiliary_complete and catalog),
        "returns": bool(auxiliary_complete),
        "defects_writeoffs": False,
        "compensations": False,
        "stock": bool(catalog_complete and stock_events == len(catalog) and catalog),
    }
    if not invoice_complete:
        errors.setdefault("fbo_supplies", "INVOICE_HISTORY_INCOMPLETE")
    if not auxiliary_complete:
        errors.setdefault("auxiliary", "AUXILIARY_HISTORY_INCOMPLETE")
    if not catalog_complete:
        errors.setdefault("stock", "CATALOG_SCOPE_INCOMPLETE")
    if identity_errors:
        errors.setdefault("identity", ";".join(identity_errors[:12]))
    if parser_errors:
        errors.setdefault("parser", ";".join(parser_errors[:12]))

    completeness = SourceCompleteness(
        api_ok=not any(
            value.startswith("HTTP_") or value.startswith("API_")
            for value in errors.values()
        ),
        pagination_complete=bool(
            invoice_complete and auxiliary_complete and catalog_complete
        ),
        identity_complete=not identity_errors,
        parser_complete=not parser_errors,
        sources=sources,
        errors=errors,
    )
    diagnostics = {
        "events": len(events),
        "known_skus": len(known_skus),
        "invoice_lines": invoice_lines,
        "stock_events": stock_events,
        "sale_events": sale_events,
        "return_events": return_events,
        "buyer_reverse_events": reverse_events,
        "identity_errors": tuple(identity_errors),
        "parser_errors": tuple(parser_errors),
        "source_status": dict(sources),
        "exact_registry_ready": completeness.check()[0],
        "exact_registry_block_reason": completeness.check()[1],
        "market_plus_allowed": False,
    }
    LOGGER.info(
        "LOSS_R97_ADAPTER shop=%s events=%s skus=%s exact_ready=%s reason=%s",
        shop_id,
        len(events),
        len(known_skus),
        diagnostics["exact_registry_ready"],
        diagnostics["exact_registry_block_reason"] or "none",
    )
    return R97AdapterSnapshot(
        shop_id=shop_id,
        events=tuple(events),
        known_skus=tuple(sorted(known_skus)),
        source_completeness=completeness,
        diagnostics=diagnostics,
    )


__all__ = [
    "R97AdapterSnapshot",
    "adapt_r75_history",
]
