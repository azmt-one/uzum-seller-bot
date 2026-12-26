from __future__ import annotations

"""Strict, evidence-first loss registry.

This module deliberately does not know Uzum field names.  API-specific adapters
must normalize verified source records into :class:`LedgerEvent` instances.
That boundary prevents a suggestive field name or an arithmetic stock gap from
becoming client-visible proof by accident.

Only complete source sets can produce reportable losses.  A failed/partial scan
is persisted for diagnostics but never replaces the last verified registry.
"""

import hashlib
import json
import logging
import sqlite3
import uuid
from collections import defaultdict
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from enum import Enum
from pathlib import Path
from typing import Any

from .sqlite_connection import ClosingConnection

LOGGER = logging.getLogger(__name__)


class LossState(str, Enum):
    NOT_LOST = "NOT_LOST"
    LOSS_CANDIDATE = "LOSS_CANDIDATE"
    CONFIRMED_LOSS = "CONFIRMED_LOSS"
    CONFIRMED_LOSS_COMPENSATED = "CONFIRMED_LOSS_COMPENSATED"
    DATA_INCOMPLETE = "DATA_INCOMPLETE"


class ScanState(str, Enum):
    VERIFIED = "VERIFIED"
    DATA_INCOMPLETE = "DATA_INCOMPLETE"
    DATA_MISMATCH = "DATA_MISMATCH"


class OperationStatus(str, Enum):
    """Normalized operation/supply status.

    Adapters must map an Uzum status only after its semantics are established
    from a real response/contract.  The reconciler never guesses that mapping.
    """

    FINAL = "FINAL"
    OPEN = "OPEN"
    CANCELED = "CANCELED"
    UNKNOWN = "UNKNOWN"


class OperationType(str, Enum):
    FBO_SENT = "FBO_SENT"
    FBO_ACCEPTED = "FBO_ACCEPTED"
    FBO_ACCEPTANCE_DEFECT = "FBO_ACCEPTANCE_DEFECT"
    FBO_ACCEPTANCE_REJECTED = "FBO_ACCEPTANCE_REJECTED"
    FBO_ACCEPTANCE_RETURN = "FBO_ACCEPTANCE_RETURN"
    SALE = "SALE"
    CUSTOMER_RETURN_TO_WAREHOUSE = "CUSTOMER_RETURN_TO_WAREHOUSE"
    CUSTOMER_RETURN_IN_TRANSIT = "CUSTOMER_RETURN_IN_TRANSIT"
    SELLER_RETURN_FROM_WAREHOUSE = "SELLER_RETURN_FROM_WAREHOUSE"
    DEFECT_WRITE_OFF = "DEFECT_WRITE_OFF"
    WRITE_OFF = "WRITE_OFF"
    TRANSFER_IN = "TRANSFER_IN"
    TRANSFER_OUT = "TRANSFER_OUT"
    OTHER_CONFIRMED_IN = "OTHER_CONFIRMED_IN"
    OTHER_CONFIRMED_OUT = "OTHER_CONFIRMED_OUT"
    STOCK_SNAPSHOT = "STOCK_SNAPSHOT"
    COMPENSATION = "COMPENSATION"


DEFAULT_REQUIRED_SOURCES: tuple[str, ...] = (
    "fbo_supplies",
    "sales",
    "returns",
    "defects_writeoffs",
    "compensations",
    "stock",
)


@dataclass(frozen=True, slots=True)
class SourceCompleteness:
    """Completeness contract for one shop scan."""

    api_ok: bool = True
    pagination_complete: bool = True
    identity_complete: bool = True
    parser_complete: bool = True
    sources: Mapping[str, bool] = field(default_factory=dict)
    errors: Mapping[str, str] = field(default_factory=dict)

    def check(
        self,
        required_sources: Sequence[str] = DEFAULT_REQUIRED_SOURCES,
    ) -> tuple[bool, str]:
        if not self.api_ok:
            return False, self._error_reason("API_ERROR")
        if not self.pagination_complete:
            if self.errors.get("coverage") == "PAGE_COMPLETION_UNKNOWN":
                return False, self._error_reason("COVERAGE_INCOMPLETE")
            return False, self._error_reason("PAGINATION_INCOMPLETE")
        if not self.identity_complete:
            return False, self._error_reason("IDENTITY_INCOMPLETE")
        if not self.parser_complete:
            return False, self._error_reason("PARSER_INCOMPLETE")
        missing = [name for name in required_sources if not bool(self.sources.get(name))]
        if missing:
            return False, "SOURCE_INCOMPLETE:" + ",".join(sorted(missing))
        return True, ""

    def _error_reason(self, fallback: str) -> str:
        if not self.errors:
            return fallback
        safe = ",".join(
            f"{key}={value}" for key, value in sorted(self.errors.items()) if value
        )
        return f"{fallback}:{safe}" if safe else fallback


@dataclass(frozen=True, slots=True)
class LedgerEvent:
    shop_id: int
    sku: str
    barcode: str | None
    product_id: str | None
    product_name: str | None
    operation_id: str | None
    supply_id: str | None
    warehouse_id: str | None
    operation_type: OperationType
    operation_status: OperationStatus
    quantity: int
    occurred_at: str
    source_endpoint: str
    source_record_id: str | None

    def validate(self) -> tuple[bool, str]:
        if int(self.shop_id) <= 0:
            return False, "INVALID_SHOP_ID"
        if not str(self.sku or "").strip():
            return False, "SKU_MISSING"
        if isinstance(self.quantity, bool) or int(self.quantity) < 0:
            return False, "INVALID_QUANTITY"
        if not str(self.source_endpoint or "").strip():
            return False, "SOURCE_ENDPOINT_MISSING"
        if not str(self.occurred_at or "").strip():
            return False, "OCCURRED_AT_MISSING"
        if not (str(self.operation_id or "").strip() or str(self.source_record_id or "").strip()):
            return False, "STABLE_SOURCE_ID_MISSING"
        return True, ""

    @property
    def event_uid(self) -> str:
        stable_id = str(self.source_record_id or self.operation_id or "").strip()
        raw = "\x1f".join(
            (
                str(int(self.shop_id)),
                self.source_endpoint.strip(),
                stable_id,
                str(self.operation_id or "").strip(),
                self.sku.strip(),
                self.operation_type.value,
            )
        )
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()

    def canonical_dict(self) -> dict[str, Any]:
        payload = asdict(self)
        payload["operation_type"] = self.operation_type.value
        payload["operation_status"] = self.operation_status.value
        payload["event_uid"] = self.event_uid
        return payload


@dataclass(frozen=True, slots=True)
class LossEvidence:
    shop_id: int
    product_name: str | None
    sku: str
    barcode: str | None
    product_id: str | None
    quantity_lost: int
    candidate_quantity: int
    compensated_quantity: int
    supply_ids: tuple[str, ...]
    warehouse_ids: tuple[str, ...]
    first_seen_at: str | None
    confirmed_at: str | None
    sent_quantity: int
    accepted_quantity: int
    sales_quantity: int
    returns_quantity: int
    defects_quantity: int
    write_off_quantity: int
    other_known_out_quantity: int
    expected_quantity: int | None
    actual_quantity: int | None
    unexplained_quantity: int
    source_endpoints: tuple[str, ...]
    evidence_status: LossState
    reason: str
    event_uids: tuple[str, ...]

    @property
    def reportable(self) -> bool:
        return self.evidence_status in {
            LossState.CONFIRMED_LOSS,
            LossState.CONFIRMED_LOSS_COMPENSATED,
        } and self.quantity_lost > 0


@dataclass(frozen=True, slots=True)
class ReconciliationResult:
    shop_id: int
    scan_state: ScanState
    reason: str
    items: tuple[LossEvidence, ...]
    events: tuple[LedgerEvent, ...]
    source_completeness: SourceCompleteness

    @property
    def confirmed_losses(self) -> tuple[LossEvidence, ...]:
        return tuple(item for item in self.items if item.reportable)

    @property
    def confirmed_units(self) -> int:
        return sum(item.quantity_lost for item in self.confirmed_losses)

    @property
    def candidate_items(self) -> tuple[LossEvidence, ...]:
        return tuple(
            item
            for item in self.items
            if item.evidence_status is LossState.LOSS_CANDIDATE
            or item.candidate_quantity > 0
        )


@dataclass(frozen=True, slots=True)
class RegistrySnapshot:
    shop_id: int
    scan_state: ScanState
    reason: str
    run_id: str | None
    truth_fingerprint: str | None
    items: tuple[LossEvidence, ...]

    @property
    def reportable(self) -> bool:
        return self.scan_state is ScanState.VERIFIED

    @property
    def total_units(self) -> int:
        return sum(item.quantity_lost for item in self.items if item.reportable)


@dataclass(frozen=True, slots=True)
class NotificationReconciliation:
    ok: bool
    reason: str
    registry_units: int
    notification_units: int
    mismatched_skus: tuple[str, ...]


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _event_signature(event: LedgerEvent) -> str:
    payload = event.canonical_dict()
    payload.pop("event_uid", None)
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def _latest_stock(events: Sequence[LedgerEvent]) -> tuple[int | None, tuple[str, ...], str | None]:
    """Return latest confirmed stock across warehouses.

    Every warehouse is evaluated independently.  Two snapshots for the same
    warehouse and timestamp with different quantities are a source conflict and
    make the SKU incomplete.
    """

    by_warehouse: dict[str, list[LedgerEvent]] = defaultdict(list)
    for event in events:
        if event.operation_type is OperationType.STOCK_SNAPSHOT:
            by_warehouse[str(event.warehouse_id or "__ALL__")].append(event)
    if not by_warehouse:
        return None, (), None

    total = 0
    chosen: list[LedgerEvent] = []
    for warehouse, rows in by_warehouse.items():
        latest_at = max(row.occurred_at for row in rows)
        latest = [row for row in rows if row.occurred_at == latest_at]
        quantities = {row.quantity for row in latest}
        if len(quantities) != 1:
            return None, (), f"STOCK_SNAPSHOT_CONFLICT:{warehouse}:{latest_at}"
        chosen.append(min(latest, key=lambda row: row.event_uid))
        total += next(iter(quantities))
    return total, tuple(event.event_uid for event in chosen), None


def _metadata(events: Sequence[LedgerEvent]) -> tuple[str | None, str | None, str | None]:
    product_name = next((e.product_name for e in reversed(events) if e.product_name), None)
    barcode = next((e.barcode for e in reversed(events) if e.barcode), None)
    product_id = next((e.product_id for e in reversed(events) if e.product_id), None)
    return product_name, barcode, product_id


def _incomplete_evidence(
    shop_id: int,
    sku: str,
    events: Sequence[LedgerEvent],
    reason: str,
) -> LossEvidence:
    product_name, barcode, product_id = _metadata(events)
    return LossEvidence(
        shop_id=shop_id,
        product_name=product_name,
        sku=sku,
        barcode=barcode,
        product_id=product_id,
        quantity_lost=0,
        candidate_quantity=0,
        compensated_quantity=0,
        supply_ids=tuple(sorted({e.supply_id for e in events if e.supply_id})),
        warehouse_ids=tuple(sorted({e.warehouse_id for e in events if e.warehouse_id})),
        first_seen_at=min((e.occurred_at for e in events), default=None),
        confirmed_at=None,
        sent_quantity=0,
        accepted_quantity=0,
        sales_quantity=0,
        returns_quantity=0,
        defects_quantity=0,
        write_off_quantity=0,
        other_known_out_quantity=0,
        expected_quantity=None,
        actual_quantity=None,
        unexplained_quantity=0,
        source_endpoints=tuple(sorted({e.source_endpoint for e in events})),
        evidence_status=LossState.DATA_INCOMPLETE,
        reason=reason,
        event_uids=tuple(sorted({e.event_uid for e in events})),
    )


def reconcile_sku(
    shop_id: int,
    sku: str,
    raw_events: Iterable[LedgerEvent],
    source_completeness: SourceCompleteness,
    *,
    required_sources: Sequence[str] = DEFAULT_REQUIRED_SOURCES,
    confirmed_at: str | None = None,
) -> LossEvidence:
    """Reconcile one SKU from normalized primary events.

    The reconciliation has two independent residuals:
    1. final FBO acceptance residual (sent but neither accepted nor explicitly
       rejected/defected/returned at acceptance);
    2. post-acceptance custody residual (accepted/inbound less known outbound
       versus the latest confirmed physical stock).

    Because post-acceptance custody starts from *accepted* units, the two
    residuals cannot count the same unit twice.
    """

    sku = str(sku or "").strip()
    events = sorted(
        (event for event in raw_events if int(event.shop_id) == int(shop_id) and event.sku == sku),
        key=lambda event: (event.occurred_at, event.event_uid),
    )
    if not sku:
        return _incomplete_evidence(int(shop_id), sku, events, "SKU_MISSING")

    complete, source_reason = source_completeness.check(required_sources)
    if not complete:
        LOGGER.debug(
            "LOSS_DATA_INCOMPLETE shop=%s sku=%s reason=%s",
            shop_id,
            sku,
            source_reason,
        )
        return _incomplete_evidence(int(shop_id), sku, events, source_reason)

    deduped: dict[str, LedgerEvent] = {}
    signatures: dict[str, str] = {}
    for event in events:
        valid, reason = event.validate()
        if not valid:
            LOGGER.warning(
                "LOSS_DATA_INCOMPLETE shop=%s sku=%s reason=%s",
                shop_id,
                sku,
                reason,
            )
            return _incomplete_evidence(int(shop_id), sku, events, reason)
        uid = event.event_uid
        signature = _event_signature(event)
        if uid in signatures and signatures[uid] != signature:
            reason = f"DUPLICATE_EVENT_CONFLICT:{uid[:12]}"
            LOGGER.warning(
                "LOSS_DATA_INCOMPLETE shop=%s sku=%s reason=%s",
                shop_id,
                sku,
                reason,
            )
            return _incomplete_evidence(int(shop_id), sku, events, reason)
        signatures[uid] = signature
        deduped[uid] = event
    events = sorted(deduped.values(), key=lambda event: (event.occurred_at, event.event_uid))

    product_name, barcode, product_id = _metadata(events)
    supply_ids = tuple(sorted({event.supply_id for event in events if event.supply_id}))
    warehouse_ids = tuple(sorted({event.warehouse_id for event in events if event.warehouse_id}))
    source_endpoints = tuple(sorted({event.source_endpoint for event in events}))

    sent = sum(e.quantity for e in events if e.operation_type is OperationType.FBO_SENT)
    accepted = sum(e.quantity for e in events if e.operation_type is OperationType.FBO_ACCEPTED)
    acceptance_defect = sum(
        e.quantity for e in events if e.operation_type is OperationType.FBO_ACCEPTANCE_DEFECT
    )
    acceptance_rejected = sum(
        e.quantity for e in events if e.operation_type is OperationType.FBO_ACCEPTANCE_REJECTED
    )
    acceptance_return = sum(
        e.quantity for e in events if e.operation_type is OperationType.FBO_ACCEPTANCE_RETURN
    )

    candidate_acceptance = 0
    confirmed_acceptance = 0
    acceptance_reasons: list[str] = []
    supplies = sorted({e.supply_id for e in events if e.supply_id and e.operation_type is OperationType.FBO_SENT})
    for supply_id in supplies:
        supply_events = [e for e in events if e.supply_id == supply_id]
        sent_qty = sum(e.quantity for e in supply_events if e.operation_type is OperationType.FBO_SENT)
        accepted_qty = sum(e.quantity for e in supply_events if e.operation_type is OperationType.FBO_ACCEPTED)
        explained_at_acceptance = sum(
            e.quantity
            for e in supply_events
            if e.operation_type
            in {
                OperationType.FBO_ACCEPTANCE_DEFECT,
                OperationType.FBO_ACCEPTANCE_REJECTED,
                OperationType.FBO_ACCEPTANCE_RETURN,
            }
        )
        residual = sent_qty - accepted_qty - explained_at_acceptance
        if residual < 0:
            return _incomplete_evidence(
                int(shop_id),
                sku,
                events,
                f"SUPPLY_ACCOUNTED_GT_SENT:{supply_id}",
            )
        if residual <= 0:
            continue
        sent_rows = [e for e in supply_events if e.operation_type is OperationType.FBO_SENT]
        statuses = {e.operation_status for e in sent_rows}
        if OperationStatus.UNKNOWN in statuses or not statuses:
            candidate_acceptance += residual
            acceptance_reasons.append(f"SUPPLY_STATUS_UNKNOWN:{supply_id}:{residual}")
            LOGGER.info(
                "LOSS_CANDIDATE_FOUND shop=%s sku=%s supply=%s qty=%s reason=SUPPLY_STATUS_UNKNOWN",
                shop_id,
                sku,
                supply_id,
                residual,
            )
        elif statuses == {OperationStatus.FINAL}:
            confirmed_acceptance += residual
            acceptance_reasons.append(f"FINAL_SUPPLY_UNEXPLAINED:{supply_id}:{residual}")
        else:
            candidate_acceptance += residual
            acceptance_reasons.append(f"SUPPLY_NOT_COMPLETED:{supply_id}:{residual}")
            LOGGER.info(
                "LOSS_CANDIDATE_FOUND shop=%s sku=%s supply=%s qty=%s reason=SUPPLY_NOT_COMPLETED",
                shop_id,
                sku,
                supply_id,
                residual,
            )

    sales = sum(e.quantity for e in events if e.operation_type is OperationType.SALE)
    returned_to_warehouse = sum(
        e.quantity for e in events if e.operation_type is OperationType.CUSTOMER_RETURN_TO_WAREHOUSE
    )
    seller_returns = sum(
        e.quantity for e in events if e.operation_type is OperationType.SELLER_RETURN_FROM_WAREHOUSE
    )
    defects = sum(e.quantity for e in events if e.operation_type is OperationType.DEFECT_WRITE_OFF)
    write_off = sum(e.quantity for e in events if e.operation_type is OperationType.WRITE_OFF)
    transfer_in = sum(e.quantity for e in events if e.operation_type is OperationType.TRANSFER_IN)
    transfer_out = sum(e.quantity for e in events if e.operation_type is OperationType.TRANSFER_OUT)
    other_in = sum(e.quantity for e in events if e.operation_type is OperationType.OTHER_CONFIRMED_IN)
    other_out = sum(e.quantity for e in events if e.operation_type is OperationType.OTHER_CONFIRMED_OUT)
    compensation = sum(e.quantity for e in events if e.operation_type is OperationType.COMPENSATION)

    actual_stock, stock_event_uids, stock_error = _latest_stock(events)
    if stock_error:
        return _incomplete_evidence(int(shop_id), sku, events, stock_error)

    expected_stock: int | None = None
    custody_gap = 0
    if accepted > 0 or any(
        e.operation_type
        in {
            OperationType.CUSTOMER_RETURN_TO_WAREHOUSE,
            OperationType.TRANSFER_IN,
            OperationType.TRANSFER_OUT,
            OperationType.OTHER_CONFIRMED_IN,
            OperationType.OTHER_CONFIRMED_OUT,
            OperationType.SALE,
            OperationType.SELLER_RETURN_FROM_WAREHOUSE,
            OperationType.DEFECT_WRITE_OFF,
            OperationType.WRITE_OFF,
        }
        for e in events
    ):
        if actual_stock is None:
            return _incomplete_evidence(int(shop_id), sku, events, "CURRENT_STOCK_MISSING")
        expected_stock = (
            accepted
            + returned_to_warehouse
            + transfer_in
            + other_in
            - sales
            - seller_returns
            - defects
            - write_off
            - transfer_out
            - other_out
        )
        if expected_stock < 0:
            return _incomplete_evidence(int(shop_id), sku, events, "KNOWN_OUT_GT_ACCEPTED_AND_IN")
        custody_gap = expected_stock - actual_stock
        if custody_gap < 0:
            return _incomplete_evidence(int(shop_id), sku, events, "ACTUAL_STOCK_GT_EXPECTED")

    confirmed_loss = confirmed_acceptance + custody_gap
    candidate_quantity = candidate_acceptance
    compensated_quantity = min(compensation, confirmed_loss)
    unexplained = confirmed_loss + candidate_quantity

    if confirmed_loss > 0:
        state = (
            LossState.CONFIRMED_LOSS_COMPENSATED
            if compensated_quantity >= confirmed_loss
            else LossState.CONFIRMED_LOSS
        )
        reason_parts = list(acceptance_reasons)
        if custody_gap:
            reason_parts.append(f"WAREHOUSE_CUSTODY_UNEXPLAINED:{custody_gap}")
        if compensated_quantity:
            reason_parts.append(f"COMPENSATED:{compensated_quantity}")
        reason = ";".join(reason_parts) or "UNEXPLAINED_CONFIRMED_MOVEMENT"
        LOGGER.info(
            "LOSS_CONFIRMED shop=%s sku=%s qty=%s compensated=%s reason=%s",
            shop_id,
            sku,
            confirmed_loss,
            compensated_quantity,
            reason,
        )
    elif candidate_quantity > 0:
        state = LossState.LOSS_CANDIDATE
        reason = ";".join(acceptance_reasons) or "UNRESOLVED_CANDIDATE"
    else:
        state = LossState.NOT_LOST
        reason = "ALL_MOVEMENTS_EXPLAINED"
        if sent and (acceptance_defect or acceptance_rejected or acceptance_return):
            LOGGER.info(
                "LOSS_CANDIDATE_REJECTED shop=%s sku=%s reason=ACCEPTANCE_EXCEPTION_EXPLAINS_GAP",
                shop_id,
                sku,
            )
        elif sales:
            LOGGER.info(
                "LOSS_CANDIDATE_REJECTED shop=%s sku=%s reason=SALE_FOUND",
                shop_id,
                sku,
            )

    first_seen = None
    if unexplained > 0:
        relevant_times = [
            event.occurred_at
            for event in events
            if event.operation_type in {OperationType.FBO_SENT, OperationType.STOCK_SNAPSHOT}
        ]
        first_seen = min(relevant_times or [event.occurred_at for event in events], default=None)

    event_uids = tuple(sorted({event.event_uid for event in events} | set(stock_event_uids)))
    return LossEvidence(
        shop_id=int(shop_id),
        product_name=product_name,
        sku=sku,
        barcode=barcode,
        product_id=product_id,
        quantity_lost=confirmed_loss,
        candidate_quantity=candidate_quantity,
        compensated_quantity=compensated_quantity,
        supply_ids=supply_ids,
        warehouse_ids=warehouse_ids,
        first_seen_at=first_seen,
        confirmed_at=(confirmed_at or _now_iso()) if confirmed_loss > 0 else None,
        sent_quantity=sent,
        accepted_quantity=accepted,
        sales_quantity=sales,
        returns_quantity=returned_to_warehouse + seller_returns + acceptance_return,
        defects_quantity=defects + acceptance_defect + acceptance_rejected,
        write_off_quantity=write_off,
        other_known_out_quantity=transfer_out + other_out,
        expected_quantity=expected_stock,
        actual_quantity=actual_stock,
        unexplained_quantity=unexplained,
        source_endpoints=source_endpoints,
        evidence_status=state,
        reason=reason,
        event_uids=event_uids,
    )


def reconcile_shop(
    shop_id: int,
    raw_events: Iterable[LedgerEvent],
    source_completeness: SourceCompleteness,
    *,
    known_skus: Iterable[str] = (),
    required_sources: Sequence[str] = DEFAULT_REQUIRED_SOURCES,
    confirmed_at: str | None = None,
) -> ReconciliationResult:
    """Build an isolated, deduplicated ledger for one shop."""

    shop_id = int(shop_id)
    LOGGER.info("LOSS_SCAN_STARTED shop=%s", shop_id)
    complete, reason = source_completeness.check(required_sources)
    for source in required_sources:
        LOGGER.info(
            "LOSS_SOURCE_FETCHED shop=%s source=%s complete=%s",
            shop_id,
            source,
            bool(source_completeness.sources.get(source)),
        )
    LOGGER.info(
        "LOSS_PAGINATION_COMPLETE shop=%s complete=%s",
        shop_id,
        source_completeness.pagination_complete,
    )

    events = tuple(event for event in raw_events if int(event.shop_id) == shop_id)
    sku_set = {str(sku).strip() for sku in known_skus if str(sku).strip()}
    sku_set.update(event.sku for event in events if event.sku)
    items = tuple(
        reconcile_sku(
            shop_id,
            sku,
            events,
            source_completeness,
            required_sources=required_sources,
            confirmed_at=confirmed_at,
        )
        for sku in sorted(sku_set)
    )
    LOGGER.info(
        "LOSS_LEDGER_BUILT shop=%s events=%s skus=%s",
        shop_id,
        len(events),
        len(items),
    )

    if not complete or any(item.evidence_status is LossState.DATA_INCOMPLETE for item in items):
        scan_state = ScanState.DATA_INCOMPLETE
        item_reasons = sorted(
            {item.reason for item in items if item.evidence_status is LossState.DATA_INCOMPLETE}
        )
        final_reason = reason or ("SKU_INCOMPLETE:" + ";".join(item_reasons))
        LOGGER.warning("LOSS_DATA_INCOMPLETE shop=%s reason=%s", shop_id, final_reason)
    else:
        scan_state = ScanState.VERIFIED
        final_reason = "VERIFIED"

    return ReconciliationResult(
        shop_id=shop_id,
        scan_state=scan_state,
        reason=final_reason,
        items=items,
        events=events,
        source_completeness=source_completeness,
    )


def _evidence_from_mapping(row: Mapping[str, Any]) -> LossEvidence:
    return LossEvidence(
        shop_id=int(row["shop_id"]),
        product_name=row.get("product_name"),
        sku=str(row["sku"]),
        barcode=row.get("barcode"),
        product_id=row.get("product_id"),
        quantity_lost=int(row.get("quantity_lost") or 0),
        candidate_quantity=int(row.get("candidate_quantity") or 0),
        compensated_quantity=int(row.get("compensated_quantity") or 0),
        supply_ids=tuple(row.get("supply_ids") or ()),
        warehouse_ids=tuple(row.get("warehouse_ids") or ()),
        first_seen_at=row.get("first_seen_at"),
        confirmed_at=row.get("confirmed_at"),
        sent_quantity=int(row.get("sent_quantity") or 0),
        accepted_quantity=int(row.get("accepted_quantity") or 0),
        sales_quantity=int(row.get("sales_quantity") or 0),
        returns_quantity=int(row.get("returns_quantity") or 0),
        defects_quantity=int(row.get("defects_quantity") or 0),
        write_off_quantity=int(row.get("write_off_quantity") or 0),
        other_known_out_quantity=int(row.get("other_known_out_quantity") or 0),
        expected_quantity=(None if row.get("expected_quantity") is None else int(row["expected_quantity"])),
        actual_quantity=(None if row.get("actual_quantity") is None else int(row["actual_quantity"])),
        unexplained_quantity=int(row.get("unexplained_quantity") or 0),
        source_endpoints=tuple(row.get("source_endpoints") or ()),
        evidence_status=LossState(str(row["evidence_status"])),
        reason=str(row.get("reason") or ""),
        event_uids=tuple(row.get("event_uids") or ()),
    )


class LossRegistryStore:
    """Durable SQLite registry with fail-closed replacement semantics."""

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = str(db_path)
        self._ensure_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30, factory=ClosingConnection)
        try:
            conn.row_factory = sqlite3.Row
            conn.execute("PRAGMA foreign_keys=ON")
        except Exception:
            conn.close()
            raise
        return conn

    def _ensure_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS loss_registry_runs (
                    run_id TEXT PRIMARY KEY,
                    shop_id INTEGER NOT NULL,
                    scan_state TEXT NOT NULL,
                    reason TEXT NOT NULL,
                    truth_fingerprint TEXT,
                    source_status_json TEXT NOT NULL,
                    started_at TEXT NOT NULL,
                    completed_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_loss_registry_runs_shop_time
                    ON loss_registry_runs(shop_id, completed_at DESC);

                CREATE TABLE IF NOT EXISTS loss_registry_items (
                    shop_id INTEGER NOT NULL,
                    sku TEXT NOT NULL,
                    evidence_json TEXT NOT NULL,
                    run_id TEXT NOT NULL,
                    truth_fingerprint TEXT,
                    first_seen_at TEXT,
                    confirmed_at TEXT,
                    PRIMARY KEY(shop_id, sku)
                );
                CREATE INDEX IF NOT EXISTS idx_loss_registry_items_run
                    ON loss_registry_items(run_id);

                CREATE TABLE IF NOT EXISTS loss_ledger_events (
                    run_id TEXT NOT NULL,
                    shop_id INTEGER NOT NULL,
                    sku TEXT NOT NULL,
                    event_uid TEXT NOT NULL,
                    event_json TEXT NOT NULL,
                    PRIMARY KEY(run_id, event_uid)
                );
                CREATE INDEX IF NOT EXISTS idx_loss_ledger_shop_sku
                    ON loss_ledger_events(shop_id, sku, run_id);
                """
            )

    def commit_result(
        self,
        result: ReconciliationResult,
        *,
        truth_fingerprint: str | None = None,
        run_id: str | None = None,
        started_at: str | None = None,
        completed_at: str | None = None,
    ) -> str:
        run_id = run_id or str(uuid.uuid4())
        started_at = started_at or _now_iso()
        completed_at = completed_at or _now_iso()
        source_payload = {
            "api_ok": result.source_completeness.api_ok,
            "pagination_complete": result.source_completeness.pagination_complete,
            "identity_complete": result.source_completeness.identity_complete,
            "parser_complete": result.source_completeness.parser_complete,
            "sources": dict(result.source_completeness.sources),
            "errors": dict(result.source_completeness.errors),
        }
        with self._connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            conn.execute(
                """
                INSERT INTO loss_registry_runs(
                    run_id, shop_id, scan_state, reason, truth_fingerprint,
                    source_status_json, started_at, completed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    run_id,
                    result.shop_id,
                    result.scan_state.value,
                    result.reason,
                    truth_fingerprint,
                    json.dumps(source_payload, ensure_ascii=False, sort_keys=True),
                    started_at,
                    completed_at,
                ),
            )
            for event in result.events:
                conn.execute(
                    """
                    INSERT OR REPLACE INTO loss_ledger_events(
                        run_id, shop_id, sku, event_uid, event_json
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        run_id,
                        event.shop_id,
                        event.sku,
                        event.event_uid,
                        json.dumps(event.canonical_dict(), ensure_ascii=False, sort_keys=True),
                    ),
                )

            # Critical invariant: only a verified, complete scan may replace the
            # current client-visible registry.  Incomplete scans are audit-only.
            if result.scan_state is ScanState.VERIFIED:
                previous_first_seen = {
                    str(row["sku"]): row["first_seen_at"]
                    for row in conn.execute(
                        "SELECT sku, first_seen_at FROM loss_registry_items WHERE shop_id=?",
                        (result.shop_id,),
                    )
                }
                conn.execute(
                    "DELETE FROM loss_registry_items WHERE shop_id=?",
                    (result.shop_id,),
                )
                for item in result.confirmed_losses:
                    payload = asdict(item)
                    payload["evidence_status"] = item.evidence_status.value
                    payload["supply_ids"] = list(item.supply_ids)
                    payload["warehouse_ids"] = list(item.warehouse_ids)
                    payload["source_endpoints"] = list(item.source_endpoints)
                    payload["event_uids"] = list(item.event_uids)
                    preserved_first_seen = previous_first_seen.get(item.sku) or item.first_seen_at
                    payload["first_seen_at"] = preserved_first_seen
                    conn.execute(
                        """
                        INSERT INTO loss_registry_items(
                            shop_id, sku, evidence_json, run_id,
                            truth_fingerprint, first_seen_at, confirmed_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            result.shop_id,
                            item.sku,
                            json.dumps(payload, ensure_ascii=False, sort_keys=True),
                            run_id,
                            truth_fingerprint,
                            preserved_first_seen,
                            item.confirmed_at,
                        ),
                    )
        return run_id

    def get_reportable_snapshot(self, shop_id: int) -> RegistrySnapshot:
        """Return current registry only if the latest scan itself is verified."""

        with self._connect() as conn:
            latest = conn.execute(
                """
                SELECT * FROM loss_registry_runs
                WHERE shop_id=?
                ORDER BY completed_at DESC, rowid DESC
                LIMIT 1
                """,
                (int(shop_id),),
            ).fetchone()
            if latest is None:
                return RegistrySnapshot(
                    int(shop_id), ScanState.DATA_INCOMPLETE, "NO_SCAN", None, None, ()
                )
            state = ScanState(str(latest["scan_state"]))
            if state is not ScanState.VERIFIED:
                return RegistrySnapshot(
                    int(shop_id),
                    state,
                    str(latest["reason"]),
                    str(latest["run_id"]),
                    latest["truth_fingerprint"],
                    (),
                )
            rows = conn.execute(
                "SELECT evidence_json FROM loss_registry_items WHERE shop_id=? ORDER BY sku",
                (int(shop_id),),
            ).fetchall()
        items = tuple(_evidence_from_mapping(json.loads(row["evidence_json"])) for row in rows)
        return RegistrySnapshot(
            int(shop_id),
            ScanState.VERIFIED,
            "VERIFIED",
            str(latest["run_id"]),
            latest["truth_fingerprint"],
            items,
        )

    def get_last_verified_snapshot(self, shop_id: int) -> RegistrySnapshot:
        """Audit/restart view; unlike client view it may precede an incomplete scan."""

        with self._connect() as conn:
            latest = conn.execute(
                """
                SELECT * FROM loss_registry_runs
                WHERE shop_id=? AND scan_state=?
                ORDER BY completed_at DESC, rowid DESC
                LIMIT 1
                """,
                (int(shop_id), ScanState.VERIFIED.value),
            ).fetchone()
            if latest is None:
                return RegistrySnapshot(
                    int(shop_id), ScanState.DATA_INCOMPLETE, "NO_VERIFIED_SCAN", None, None, ()
                )
            rows = conn.execute(
                "SELECT evidence_json FROM loss_registry_items WHERE shop_id=? ORDER BY sku",
                (int(shop_id),),
            ).fetchall()
        items = tuple(_evidence_from_mapping(json.loads(row["evidence_json"])) for row in rows)
        return RegistrySnapshot(
            int(shop_id),
            ScanState.VERIFIED,
            "LAST_VERIFIED",
            str(latest["run_id"]),
            latest["truth_fingerprint"],
            items,
        )

    def trace_sku(self, shop_id: int, sku: str) -> dict[str, Any]:
        snapshot = self.get_last_verified_snapshot(shop_id)
        item = next((row for row in snapshot.items if row.sku == str(sku)), None)
        with self._connect() as conn:
            run_id = snapshot.run_id
            event_rows = []
            if run_id:
                event_rows = conn.execute(
                    """
                    SELECT event_json FROM loss_ledger_events
                    WHERE run_id=? AND shop_id=? AND sku=?
                    ORDER BY event_uid
                    """,
                    (run_id, int(shop_id), str(sku)),
                ).fetchall()
        return {
            "shop_id": int(shop_id),
            "sku": str(sku),
            "scan_state": snapshot.scan_state.value,
            "reason": item.reason if item else snapshot.reason,
            "evidence": asdict(item) if item else None,
            "events": [json.loads(row["event_json"]) for row in event_rows],
        }

    def shop_summary(self, shop_id: int) -> dict[str, Any]:
        snapshot = self.get_reportable_snapshot(shop_id)
        return {
            "shop_id": int(shop_id),
            "scan_state": snapshot.scan_state.value,
            "reason": snapshot.reason,
            "confirmed_loss_skus": len(snapshot.items) if snapshot.reportable else 0,
            "confirmed_loss_units": snapshot.total_units if snapshot.reportable else 0,
            "run_id": snapshot.run_id,
            "truth_fingerprint": snapshot.truth_fingerprint,
        }


def reconcile_notification_items(
    snapshot: RegistrySnapshot,
    notification_items: Iterable[Mapping[str, Any]],
) -> NotificationReconciliation:
    """Require exact per-SKU parity before a loss notification is sent."""

    if not snapshot.reportable:
        result = NotificationReconciliation(
            False,
            "DATA_INCOMPLETE",
            0,
            0,
            (),
        )
        LOGGER.warning(
            "LOSS_RECONCILIATION_FAILED shop=%s reason=%s",
            snapshot.shop_id,
            result.reason,
        )
        return result

    registry = {item.sku: int(item.quantity_lost) for item in snapshot.items if item.reportable}
    notification: defaultdict[str, int] = defaultdict(int)
    invalid = False
    for raw in notification_items:
        sku = str(raw.get("sku") or raw.get("sku_id") or "").strip()
        value = raw.get("quantity_lost", raw.get("missing", raw.get("quantity")))
        try:
            quantity = int(value)
        except (TypeError, ValueError):
            invalid = True
            continue
        if not sku or quantity <= 0:
            invalid = True
            continue
        notification[sku] += quantity

    registry_units = sum(registry.values())
    notification_units = sum(notification.values())
    mismatched = tuple(
        sorted(
            sku
            for sku in set(registry) | set(notification)
            if registry.get(sku, 0) != notification.get(sku, 0)
        )
    )
    ok = not invalid and not mismatched and registry_units == notification_units
    reason = "OK" if ok else "DATA_MISMATCH"
    if ok:
        LOGGER.info(
            "LOSS_RECONCILIATION_OK shop=%s skus=%s units=%s",
            snapshot.shop_id,
            len(registry),
            registry_units,
        )
    else:
        LOGGER.warning(
            "LOSS_RECONCILIATION_FAILED shop=%s registry_units=%s notification_units=%s mismatched=%s",
            snapshot.shop_id,
            registry_units,
            notification_units,
            ",".join(mismatched) or "invalid_rows",
        )
    return NotificationReconciliation(
        ok,
        reason,
        registry_units,
        notification_units,
        mismatched,
    )


__all__ = [
    "DEFAULT_REQUIRED_SOURCES",
    "LedgerEvent",
    "LossEvidence",
    "LossRegistryStore",
    "LossState",
    "NotificationReconciliation",
    "OperationStatus",
    "OperationType",
    "ReconciliationResult",
    "RegistrySnapshot",
    "ScanState",
    "SourceCompleteness",
    "reconcile_notification_items",
    "reconcile_shop",
    "reconcile_sku",
]
