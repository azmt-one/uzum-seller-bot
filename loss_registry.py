from __future__ import annotations

import hashlib
import json
import logging
import sqlite3
import threading
import uuid
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from enum import Enum
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

LOGGER = logging.getLogger(__name__)

LOSS_SCAN_STARTED = "LOSS_SCAN_STARTED"
LOSS_SOURCE_FETCHED = "LOSS_SOURCE_FETCHED"
LOSS_PAGINATION_COMPLETE = "LOSS_PAGINATION_COMPLETE"
LOSS_LEDGER_BUILT = "LOSS_LEDGER_BUILT"
LOSS_CANDIDATE_FOUND = "LOSS_CANDIDATE_FOUND"
LOSS_CANDIDATE_REJECTED = "LOSS_CANDIDATE_REJECTED"
LOSS_CONFIRMED = "LOSS_CONFIRMED"
LOSS_DATA_INCOMPLETE = "LOSS_DATA_INCOMPLETE"
LOSS_RECONCILIATION_OK = "LOSS_RECONCILIATION_OK"
LOSS_RECONCILIATION_FAILED = "LOSS_RECONCILIATION_FAILED"
DATA_INCOMPLETE_MESSAGE_RU = "Точный статус определить невозможно: источник данных неполный."


class LossStatus(str, Enum):
    NOT_LOST = "NOT_LOST"
    LOSS_CANDIDATE = "LOSS_CANDIDATE"
    CONFIRMED_LOSS = "CONFIRMED_LOSS"
    CONFIRMED_LOSS_COMPENSATED = "CONFIRMED_LOSS_COMPENSATED"
    DATA_INCOMPLETE = "DATA_INCOMPLETE"
    DATA_MISMATCH = "DATA_MISMATCH"


CONFIRMED_LOSS_STATUSES = {
    LossStatus.CONFIRMED_LOSS,
    LossStatus.CONFIRMED_LOSS_COMPENSATED,
}


@dataclass(frozen=True)
class SourceIntegrity:
    """Completeness proof for one source used by reconciliation."""

    name: str
    endpoint: str
    success: bool = True
    pagination_complete: bool = True
    verified_contract: bool = True
    fetched_count: int | None = None
    expected_total: int | None = None
    error: str | None = None

    @property
    def complete(self) -> bool:
        if not self.success or not self.pagination_complete or not self.verified_contract:
            return False
        if self.expected_total is not None:
            if self.fetched_count is None:
                return False
            if int(self.fetched_count) < int(self.expected_total):
                return False
        return True

    @property
    def reason(self) -> str | None:
        if self.complete:
            return None
        if self.error:
            return self.error
        if not self.success:
            return "REQUEST_FAILED"
        if not self.verified_contract:
            return "UNVERIFIED_SOURCE_CONTRACT"
        if not self.pagination_complete:
            return "PAGINATION_INCOMPLETE"
        if self.expected_total is not None and (
            self.fetched_count is None or self.fetched_count < self.expected_total
        ):
            return f"PAGINATION_COUNT_MISMATCH:{self.fetched_count}/{self.expected_total}"
        return "SOURCE_INCOMPLETE"


@dataclass(frozen=True)
class LedgerEvent:
    shop_id: int
    sku: str
    operation_type: str
    quantity: int
    occurred_at: str
    source_endpoint: str
    source_record_id: str | None = None
    operation_id: str | None = None
    barcode: str | None = None
    product_id: str | None = None
    product_name: str | None = None
    supply_id: str | None = None
    warehouse_id: str | None = None
    operation_status: str | None = None

    def stable_id(self) -> str:
        if self.operation_id:
            return str(self.operation_id)
        if not self.source_record_id:
            raise ValueError("ledger event has no stable source identity")
        payload = "|".join(
            (
                str(self.shop_id),
                self.source_endpoint,
                str(self.source_record_id),
                self.sku,
                self.operation_type,
                str(self.supply_id or ""),
                str(self.warehouse_id or ""),
            )
        )
        return hashlib.sha256(payload.encode("utf-8")).hexdigest()


@dataclass(frozen=True)
class SkuReconciliationInput:
    shop_id: int
    sku: str
    product_name: str = ""
    barcode: str | None = None
    product_id: str | None = None
    supply_id: str | None = None
    warehouse: str | None = None
    sent_quantity: int = 0
    accepted_quantity: int = 0
    supply_completed: bool = True
    sales_quantity: int = 0
    returns_quantity: int = 0
    defects_quantity: int = 0
    write_off_quantity: int = 0
    other_known_out_quantity: int = 0
    compensation_quantity: int = 0
    expected_quantity: int | None = None
    actual_quantity: int | None = None
    balance_reconciliation_proven: bool = False
    first_seen_at: str | None = None
    source_integrity: tuple[SourceIntegrity, ...] = ()
    ledger_events: tuple[LedgerEvent, ...] = ()


@dataclass(frozen=True)
class LossDecision:
    shop_id: int
    sku: str
    status: LossStatus
    quantity_lost: int
    product_name: str = ""
    barcode: str | None = None
    product_id: str | None = None
    supply_id: str | None = None
    warehouse: str | None = None
    first_seen_at: str | None = None
    confirmed_at: str | None = None
    sent_quantity: int = 0
    accepted_quantity: int = 0
    sales_quantity: int = 0
    returns_quantity: int = 0
    defects_quantity: int = 0
    write_off_quantity: int = 0
    other_known_out_quantity: int = 0
    compensation_quantity: int = 0
    expected_quantity: int | None = None
    actual_quantity: int | None = None
    unexplained_quantity: int = 0
    source_endpoints: tuple[str, ...] = ()
    evidence_status: str = "UNCONFIRMED"
    reason: str = ""
    evidence_hash: str = ""

    @property
    def registry_key(self) -> str:
        scope = self.supply_id or "BALANCE"
        return f"{self.sku}|{scope}"

    def as_row(self) -> dict[str, Any]:
        row = asdict(self)
        row["status"] = self.status.value
        row["source_endpoints"] = list(self.source_endpoints)
        row["registry_key"] = self.registry_key
        return row


@dataclass(frozen=True)
class NotificationReconciliation:
    status: LossStatus
    registry_total: int
    notification_total: int
    registry_items: Mapping[str, int] = field(default_factory=dict)
    notification_items: Mapping[str, int] = field(default_factory=dict)
    reason: str = ""

    @property
    def ok(self) -> bool:
        return self.status == LossStatus.NOT_LOST


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _nonnegative(value: int | None) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError):
        return 0


def _log(event: str, **fields: Any) -> None:
    LOGGER.info("%s", json.dumps({"event": event, **fields}, ensure_ascii=False, sort_keys=True))


def _evidence_hash(payload: Mapping[str, Any]) -> str:
    data = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)
    return hashlib.sha256(data.encode("utf-8")).hexdigest()


def _dedupe_events(shop_id: int, sku: str, events: Iterable[LedgerEvent]) -> tuple[LedgerEvent, ...]:
    unique: dict[str, LedgerEvent] = {}
    for event in events:
        if int(event.shop_id) != int(shop_id):
            raise ValueError(f"cross-shop ledger event: expected {shop_id}, got {event.shop_id}")
        if str(event.sku) != str(sku):
            raise ValueError(f"cross-SKU ledger event: expected {sku}, got {event.sku}")
        event_id = event.stable_id()
        previous = unique.get(event_id)
        if previous is not None and previous != event:
            raise ValueError(f"operation id collision: {event_id}")
        unique[event_id] = event
    return tuple(unique.values())


def reconcile_sku(item: SkuReconciliationInput) -> LossDecision:
    if int(item.shop_id) <= 0:
        raise ValueError("shop_id must be positive")
    sku = str(item.sku or "").strip()
    if not sku:
        raise ValueError("sku is required")

    _log(LOSS_SCAN_STARTED, shop_id=int(item.shop_id), sku=sku)

    incomplete = [source for source in item.source_integrity if not source.complete]
    for source in item.source_integrity:
        _log(
            LOSS_SOURCE_FETCHED,
            shop_id=int(item.shop_id),
            sku=sku,
            source=source.name,
            endpoint=source.endpoint,
            success=source.success,
            fetched_count=source.fetched_count,
            expected_total=source.expected_total,
        )
        if source.pagination_complete and source.complete:
            _log(
                LOSS_PAGINATION_COMPLETE,
                shop_id=int(item.shop_id),
                sku=sku,
                source=source.name,
                fetched_count=source.fetched_count,
                expected_total=source.expected_total,
            )

    try:
        events = _dedupe_events(item.shop_id, sku, item.ledger_events)
    except ValueError as exc:
        incomplete_reason = f"LEDGER_IDENTITY_ERROR:{exc}"
        _log(LOSS_DATA_INCOMPLETE, shop_id=int(item.shop_id), sku=sku, reason=incomplete_reason)
        return _decision(item, LossStatus.DATA_INCOMPLETE, 0, 0, incomplete_reason, "INCOMPLETE")

    _log(LOSS_LEDGER_BUILT, shop_id=int(item.shop_id), sku=sku, events=len(events))

    sent = _nonnegative(item.sent_quantity)
    accepted = _nonnegative(item.accepted_quantity)
    raw_supply_gap = max(0, sent - accepted)
    # Only quantities explicitly linked by the adapter to this supply may
    # explain sent-vs-accepted. Sales are deliberately excluded here.
    supply_explained = min(
        raw_supply_gap,
        _nonnegative(item.returns_quantity)
        + _nonnegative(item.defects_quantity)
        + _nonnegative(item.write_off_quantity)
        + _nonnegative(item.other_known_out_quantity),
    )
    supply_unexplained = max(0, raw_supply_gap - supply_explained)

    balance_unexplained = 0
    if item.expected_quantity is not None and item.actual_quantity is not None:
        balance_unexplained = max(0, int(item.expected_quantity) - int(item.actual_quantity))

    preliminary_gap = max(supply_unexplained, balance_unexplained if item.balance_reconciliation_proven else 0)

    if incomplete:
        reason = ";".join(f"{src.name}:{src.reason}" for src in incomplete)
        _log(LOSS_DATA_INCOMPLETE, shop_id=int(item.shop_id), sku=sku, reason=reason)
        return _decision(item, LossStatus.DATA_INCOMPLETE, 0, preliminary_gap, reason, "INCOMPLETE")

    if raw_supply_gap > 0 and not item.supply_completed:
        reason = "SUPPLY_NOT_COMPLETED"
        _log(LOSS_CANDIDATE_FOUND, shop_id=int(item.shop_id), sku=sku, quantity=supply_unexplained, reason=reason)
        return _decision(item, LossStatus.LOSS_CANDIDATE, 0, supply_unexplained, reason, "CANDIDATE")

    if supply_unexplained <= 0 and raw_supply_gap > 0:
        if _nonnegative(item.defects_quantity) > 0:
            reject_reason = "DEFECT_FOUND"
        elif _nonnegative(item.returns_quantity) > 0:
            reject_reason = "SELLER_RETURN_FOUND"
        elif _nonnegative(item.write_off_quantity) > 0:
            reject_reason = "WRITE_OFF_FOUND"
        else:
            reject_reason = "KNOWN_OPERATION_EXPLAINS_GAP"
        _log(LOSS_CANDIDATE_REJECTED, shop_id=int(item.shop_id), sku=sku, reason=reject_reason)

    if balance_unexplained > 0 and not item.balance_reconciliation_proven:
        reason = "BALANCE_NOT_PROVEN"
        _log(LOSS_CANDIDATE_FOUND, shop_id=int(item.shop_id), sku=sku, quantity=balance_unexplained, reason=reason)
        return _decision(item, LossStatus.LOSS_CANDIDATE, 0, balance_unexplained, reason, "CANDIDATE")

    unexplained = max(supply_unexplained, balance_unexplained)
    if unexplained <= 0:
        reason = "ALL_MOVEMENT_EXPLAINED"
        _log(LOSS_RECONCILIATION_OK, shop_id=int(item.shop_id), sku=sku, quantity=0)
        return _decision(item, LossStatus.NOT_LOST, 0, 0, reason, "CONFIRMED_ZERO")

    status = (
        LossStatus.CONFIRMED_LOSS_COMPENSATED
        if _nonnegative(item.compensation_quantity) >= unexplained and unexplained > 0
        else LossStatus.CONFIRMED_LOSS
    )
    reason_parts = [
        "SUPPLY_COMPLETED" if raw_supply_gap > 0 else "BALANCE_RECONCILED",
        f"UNEXPLAINED={unexplained}",
    ]
    if item.compensation_quantity:
        reason_parts.append(f"COMPENSATION={_nonnegative(item.compensation_quantity)}")
    reason = ";".join(reason_parts)
    _log(LOSS_CONFIRMED, shop_id=int(item.shop_id), sku=sku, quantity=unexplained, status=status.value)
    return _decision(item, status, unexplained, unexplained, reason, "CONFIRMED")


def _decision(
    item: SkuReconciliationInput,
    status: LossStatus,
    quantity_lost: int,
    unexplained_quantity: int,
    reason: str,
    evidence_status: str,
) -> LossDecision:
    endpoints = tuple(sorted({source.endpoint for source in item.source_integrity if source.endpoint}))
    confirmed_at = _utc_now() if status in CONFIRMED_LOSS_STATUSES else None
    payload = {
        "shop_id": int(item.shop_id),
        "sku": str(item.sku),
        "supply_id": item.supply_id,
        "sent_quantity": _nonnegative(item.sent_quantity),
        "accepted_quantity": _nonnegative(item.accepted_quantity),
        "sales_quantity": _nonnegative(item.sales_quantity),
        "returns_quantity": _nonnegative(item.returns_quantity),
        "defects_quantity": _nonnegative(item.defects_quantity),
        "write_off_quantity": _nonnegative(item.write_off_quantity),
        "other_known_out_quantity": _nonnegative(item.other_known_out_quantity),
        "compensation_quantity": _nonnegative(item.compensation_quantity),
        "expected_quantity": item.expected_quantity,
        "actual_quantity": item.actual_quantity,
        "unexplained_quantity": int(unexplained_quantity),
        "status": status.value,
        "reason": reason,
        "source_endpoints": endpoints,
    }
    return LossDecision(
        shop_id=int(item.shop_id),
        sku=str(item.sku),
        status=status,
        quantity_lost=int(quantity_lost),
        product_name=item.product_name,
        barcode=item.barcode,
        product_id=item.product_id,
        supply_id=item.supply_id,
        warehouse=item.warehouse,
        first_seen_at=item.first_seen_at or _utc_now(),
        confirmed_at=confirmed_at,
        sent_quantity=_nonnegative(item.sent_quantity),
        accepted_quantity=_nonnegative(item.accepted_quantity),
        sales_quantity=_nonnegative(item.sales_quantity),
        returns_quantity=_nonnegative(item.returns_quantity),
        defects_quantity=_nonnegative(item.defects_quantity),
        write_off_quantity=_nonnegative(item.write_off_quantity),
        other_known_out_quantity=_nonnegative(item.other_known_out_quantity),
        compensation_quantity=_nonnegative(item.compensation_quantity),
        expected_quantity=item.expected_quantity,
        actual_quantity=item.actual_quantity,
        unexplained_quantity=int(unexplained_quantity),
        source_endpoints=endpoints,
        evidence_status=evidence_status,
        reason=reason,
        evidence_hash=_evidence_hash(payload),
    )


class LossRegistryService:
    """Durable, shop-isolated registry of confirmed losses.

    Complete scans atomically replace the active registry for one shop.
    Incomplete scans are persisted as diagnostics but never clear or overwrite
    the last confirmed registry.
    """

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = str(db_path)
        self._lock = threading.RLock()
        self._ensure_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30)
        conn.row_factory = sqlite3.Row
        return conn

    def _ensure_schema(self) -> None:
        with self._lock, self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS loss_registry (
                    shop_id INTEGER NOT NULL,
                    registry_key TEXT NOT NULL,
                    sku TEXT NOT NULL,
                    product_name TEXT NOT NULL DEFAULT '',
                    barcode TEXT,
                    product_id TEXT,
                    quantity_lost INTEGER NOT NULL,
                    supply_id TEXT,
                    warehouse TEXT,
                    first_seen_at TEXT NOT NULL,
                    confirmed_at TEXT NOT NULL,
                    sent_quantity INTEGER NOT NULL DEFAULT 0,
                    accepted_quantity INTEGER NOT NULL DEFAULT 0,
                    sales_quantity INTEGER NOT NULL DEFAULT 0,
                    returns_quantity INTEGER NOT NULL DEFAULT 0,
                    defects_quantity INTEGER NOT NULL DEFAULT 0,
                    write_off_quantity INTEGER NOT NULL DEFAULT 0,
                    other_known_out_quantity INTEGER NOT NULL DEFAULT 0,
                    compensation_quantity INTEGER NOT NULL DEFAULT 0,
                    expected_quantity INTEGER,
                    actual_quantity INTEGER,
                    unexplained_quantity INTEGER NOT NULL DEFAULT 0,
                    source_endpoints_json TEXT NOT NULL DEFAULT '[]',
                    evidence_status TEXT NOT NULL,
                    status TEXT NOT NULL,
                    reason TEXT NOT NULL,
                    evidence_hash TEXT NOT NULL,
                    scan_id TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (shop_id, registry_key)
                );

                CREATE TABLE IF NOT EXISTS loss_scan_state (
                    scan_id TEXT PRIMARY KEY,
                    shop_id INTEGER NOT NULL,
                    status TEXT NOT NULL,
                    started_at TEXT NOT NULL,
                    completed_at TEXT NOT NULL,
                    confirmed_sku_count INTEGER NOT NULL DEFAULT 0,
                    confirmed_quantity INTEGER NOT NULL DEFAULT 0,
                    candidate_sku_count INTEGER NOT NULL DEFAULT 0,
                    data_incomplete_sku_count INTEGER NOT NULL DEFAULT 0,
                    reason TEXT NOT NULL DEFAULT ''
                );
                CREATE INDEX IF NOT EXISTS idx_loss_scan_state_shop
                    ON loss_scan_state(shop_id, completed_at DESC);

                CREATE TABLE IF NOT EXISTS loss_scan_items (
                    scan_id TEXT NOT NULL,
                    shop_id INTEGER NOT NULL,
                    registry_key TEXT NOT NULL,
                    sku TEXT NOT NULL,
                    status TEXT NOT NULL,
                    quantity_lost INTEGER NOT NULL DEFAULT 0,
                    unexplained_quantity INTEGER NOT NULL DEFAULT 0,
                    reason TEXT NOT NULL DEFAULT '',
                    evidence_hash TEXT NOT NULL DEFAULT '',
                    PRIMARY KEY (scan_id, shop_id, registry_key)
                );

                CREATE TABLE IF NOT EXISTS loss_ledger (
                    shop_id INTEGER NOT NULL,
                    operation_id TEXT NOT NULL,
                    sku TEXT NOT NULL,
                    barcode TEXT,
                    product_id TEXT,
                    product_name TEXT,
                    supply_id TEXT,
                    warehouse_id TEXT,
                    operation_type TEXT NOT NULL,
                    operation_status TEXT,
                    quantity INTEGER NOT NULL,
                    occurred_at TEXT NOT NULL,
                    source_endpoint TEXT NOT NULL,
                    source_record_id TEXT,
                    scan_id TEXT NOT NULL,
                    PRIMARY KEY (shop_id, operation_id)
                );
                CREATE INDEX IF NOT EXISTS idx_loss_ledger_shop_sku
                    ON loss_ledger(shop_id, sku, occurred_at);
                """
            )

    def persist_scan(
        self,
        shop_id: int,
        decisions: Sequence[LossDecision],
        *,
        ledger_events: Sequence[LedgerEvent] = (),
        scan_complete: bool,
        reason: str = "",
        scan_id: str | None = None,
    ) -> str:
        shop_id = int(shop_id)
        if shop_id <= 0:
            raise ValueError("shop_id must be positive")
        for decision in decisions:
            if int(decision.shop_id) != shop_id:
                raise ValueError("cross-shop decision in persist_scan")
        for event in ledger_events:
            if int(event.shop_id) != shop_id:
                raise ValueError("cross-shop ledger event in persist_scan")

        scan_id = scan_id or uuid.uuid4().hex
        started_at = _utc_now()
        status = LossStatus.NOT_LOST
        if not scan_complete or any(d.status == LossStatus.DATA_INCOMPLETE for d in decisions):
            status = LossStatus.DATA_INCOMPLETE
        elif any(d.status == LossStatus.DATA_MISMATCH for d in decisions):
            status = LossStatus.DATA_MISMATCH

        confirmed = [d for d in decisions if d.status in CONFIRMED_LOSS_STATUSES]
        candidate_count = sum(d.status == LossStatus.LOSS_CANDIDATE for d in decisions)
        incomplete_count = sum(d.status == LossStatus.DATA_INCOMPLETE for d in decisions)

        with self._lock, self._connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            for decision in decisions:
                conn.execute(
                    """
                    INSERT OR REPLACE INTO loss_scan_items (
                        scan_id, shop_id, registry_key, sku, status,
                        quantity_lost, unexplained_quantity, reason, evidence_hash
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        scan_id,
                        shop_id,
                        decision.registry_key,
                        decision.sku,
                        decision.status.value,
                        decision.quantity_lost,
                        decision.unexplained_quantity,
                        decision.reason,
                        decision.evidence_hash,
                    ),
                )

            for event in ledger_events:
                operation_id = event.stable_id()
                conn.execute(
                    """
                    INSERT INTO loss_ledger (
                        shop_id, operation_id, sku, barcode, product_id,
                        product_name, supply_id, warehouse_id, operation_type,
                        operation_status, quantity, occurred_at, source_endpoint,
                        source_record_id, scan_id
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(shop_id, operation_id) DO UPDATE SET
                        sku=excluded.sku,
                        barcode=excluded.barcode,
                        product_id=excluded.product_id,
                        product_name=excluded.product_name,
                        supply_id=excluded.supply_id,
                        warehouse_id=excluded.warehouse_id,
                        operation_type=excluded.operation_type,
                        operation_status=excluded.operation_status,
                        quantity=excluded.quantity,
                        occurred_at=excluded.occurred_at,
                        source_endpoint=excluded.source_endpoint,
                        source_record_id=excluded.source_record_id,
                        scan_id=excluded.scan_id
                    """,
                    (
                        shop_id,
                        operation_id,
                        event.sku,
                        event.barcode,
                        event.product_id,
                        event.product_name,
                        event.supply_id,
                        event.warehouse_id,
                        event.operation_type,
                        event.operation_status,
                        int(event.quantity),
                        event.occurred_at,
                        event.source_endpoint,
                        event.source_record_id,
                        scan_id,
                    ),
                )

            authoritative = status not in {LossStatus.DATA_INCOMPLETE, LossStatus.DATA_MISMATCH}
            if authoritative:
                existing_first_seen = {
                    row["registry_key"]: row["first_seen_at"]
                    for row in conn.execute(
                        "SELECT registry_key, first_seen_at FROM loss_registry WHERE shop_id=?",
                        (shop_id,),
                    ).fetchall()
                }
                conn.execute("DELETE FROM loss_registry WHERE shop_id=?", (shop_id,))
                for decision in confirmed:
                    first_seen_at = existing_first_seen.get(decision.registry_key) or decision.first_seen_at or started_at
                    conn.execute(
                        """
                        INSERT INTO loss_registry (
                            shop_id, registry_key, sku, product_name, barcode,
                            product_id, quantity_lost, supply_id, warehouse,
                            first_seen_at, confirmed_at, sent_quantity,
                            accepted_quantity, sales_quantity, returns_quantity,
                            defects_quantity, write_off_quantity,
                            other_known_out_quantity, compensation_quantity,
                            expected_quantity, actual_quantity,
                            unexplained_quantity, source_endpoints_json,
                            evidence_status, status, reason, evidence_hash,
                            scan_id, updated_at
                        ) VALUES (
                            ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                        )
                        """,
                        (
                            shop_id,
                            decision.registry_key,
                            decision.sku,
                            decision.product_name,
                            decision.barcode,
                            decision.product_id,
                            decision.quantity_lost,
                            decision.supply_id,
                            decision.warehouse,
                            first_seen_at,
                            decision.confirmed_at or started_at,
                            decision.sent_quantity,
                            decision.accepted_quantity,
                            decision.sales_quantity,
                            decision.returns_quantity,
                            decision.defects_quantity,
                            decision.write_off_quantity,
                            decision.other_known_out_quantity,
                            decision.compensation_quantity,
                            decision.expected_quantity,
                            decision.actual_quantity,
                            decision.unexplained_quantity,
                            json.dumps(list(decision.source_endpoints), ensure_ascii=False),
                            decision.evidence_status,
                            decision.status.value,
                            decision.reason,
                            decision.evidence_hash,
                            scan_id,
                            started_at,
                        ),
                    )

            conn.execute(
                """
                INSERT INTO loss_scan_state (
                    scan_id, shop_id, status, started_at, completed_at,
                    confirmed_sku_count, confirmed_quantity,
                    candidate_sku_count, data_incomplete_sku_count, reason
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    scan_id,
                    shop_id,
                    status.value,
                    started_at,
                    _utc_now(),
                    len(confirmed),
                    sum(d.quantity_lost for d in confirmed),
                    candidate_count,
                    incomplete_count,
                    reason,
                ),
            )
            conn.commit()

        if status == LossStatus.DATA_INCOMPLETE:
            _log(LOSS_DATA_INCOMPLETE, shop_id=shop_id, scan_id=scan_id, reason=reason)
        else:
            _log(
                LOSS_RECONCILIATION_OK,
                shop_id=shop_id,
                scan_id=scan_id,
                confirmed_sku=len(confirmed),
                confirmed_quantity=sum(d.quantity_lost for d in confirmed),
            )
        return scan_id

    def get_confirmed_losses(self, shop_id: int) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM loss_registry
                WHERE shop_id=? AND status IN (?, ?)
                ORDER BY sku, supply_id, registry_key
                """,
                (
                    int(shop_id),
                    LossStatus.CONFIRMED_LOSS.value,
                    LossStatus.CONFIRMED_LOSS_COMPENSATED.value,
                ),
            ).fetchall()
        result: list[dict[str, Any]] = []
        for row in rows:
            item = dict(row)
            try:
                item["source_endpoints"] = json.loads(item.pop("source_endpoints_json"))
            except Exception:
                item["source_endpoints"] = []
                item.pop("source_endpoints_json", None)
            result.append(item)
        return result

    def latest_scan(self, shop_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT * FROM loss_scan_state
                WHERE shop_id=? ORDER BY completed_at DESC LIMIT 1
                """,
                (int(shop_id),),
            ).fetchone()
        return dict(row) if row else None

    def diagnose_shop(self, shop_id: int) -> dict[str, Any]:
        latest = self.latest_scan(shop_id)
        registry = self.get_confirmed_losses(shop_id)
        if not latest:
            return {
                "shop_id": int(shop_id),
                "status": LossStatus.DATA_INCOMPLETE.value,
                "reason": "NO_RECONCILIATION_SCAN",
                "confirmed_losses": registry,
            }
        with self._connect() as conn:
            scan_items = [
                dict(row)
                for row in conn.execute(
                    "SELECT * FROM loss_scan_items WHERE scan_id=? AND shop_id=? ORDER BY sku, registry_key",
                    (latest["scan_id"], int(shop_id)),
                ).fetchall()
            ]
        return {
            "shop_id": int(shop_id),
            "status": latest["status"],
            "scan": latest,
            "confirmed_losses": registry,
            "items": scan_items,
        }

    def trace_sku(self, shop_id: int, sku: str) -> dict[str, Any]:
        with self._connect() as conn:
            ledger = [
                dict(row)
                for row in conn.execute(
                    """
                    SELECT shop_id, operation_id, sku, barcode, product_id,
                           product_name, supply_id, warehouse_id, operation_type,
                           operation_status, quantity, occurred_at,
                           source_endpoint, source_record_id, scan_id
                    FROM loss_ledger
                    WHERE shop_id=? AND sku=?
                    ORDER BY occurred_at, operation_id
                    """,
                    (int(shop_id), str(sku)),
                ).fetchall()
            ]
            registry = [
                dict(row)
                for row in conn.execute(
                    "SELECT * FROM loss_registry WHERE shop_id=? AND sku=? ORDER BY registry_key",
                    (int(shop_id), str(sku)),
                ).fetchall()
            ]
            latest_item = conn.execute(
                """
                SELECT i.* FROM loss_scan_items i
                JOIN loss_scan_state s ON s.scan_id=i.scan_id
                WHERE i.shop_id=? AND i.sku=?
                ORDER BY s.completed_at DESC LIMIT 1
                """,
                (int(shop_id), str(sku)),
            ).fetchone()
        final_status = (
            registry[0]["status"]
            if registry
            else (dict(latest_item)["status"] if latest_item else LossStatus.DATA_INCOMPLETE.value)
        )
        return {
            "shop_id": int(shop_id),
            "sku": str(sku),
            "ledger": ledger,
            "registry": registry,
            "final_status": final_status,
            "reason": (
                registry[0]["reason"]
                if registry
                else (dict(latest_item)["reason"] if latest_item else "NO_RECONCILIATION_SCAN")
            ),
        }

    def reconcile_notification(
        self,
        shop_id: int,
        notification_rows: Sequence[Mapping[str, Any]],
    ) -> NotificationReconciliation:
        registry_rows = self.get_confirmed_losses(shop_id)

        def keyed(rows: Sequence[Mapping[str, Any]]) -> dict[str, int]:
            result: dict[str, int] = {}
            for row in rows:
                row_shop = int(row.get("shop_id", shop_id))
                if row_shop != int(shop_id):
                    raise ValueError("cross-shop notification row")
                sku = str(row.get("sku") or "").strip()
                if not sku:
                    raise ValueError("notification row missing sku")
                supply_id = str(row.get("supply_id") or "BALANCE")
                key = str(row.get("registry_key") or f"{sku}|{supply_id}")
                qty = _nonnegative(row.get("quantity_lost", row.get("quantity", 0)))
                result[key] = result.get(key, 0) + qty
            return result

        registry_items = keyed(registry_rows)
        notification_items = keyed(notification_rows)
        registry_total = sum(registry_items.values())
        notification_total = sum(notification_items.values())
        if registry_total != notification_total or registry_items != notification_items:
            reason = "REGISTRY_NOTIFICATION_MISMATCH"
            _log(
                LOSS_RECONCILIATION_FAILED,
                shop_id=int(shop_id),
                registry_total=registry_total,
                notification_total=notification_total,
                reason=reason,
            )
            return NotificationReconciliation(
                status=LossStatus.DATA_MISMATCH,
                registry_total=registry_total,
                notification_total=notification_total,
                registry_items=registry_items,
                notification_items=notification_items,
                reason=reason,
            )
        _log(
            LOSS_RECONCILIATION_OK,
            shop_id=int(shop_id),
            registry_total=registry_total,
            notification_total=notification_total,
        )
        return NotificationReconciliation(
            status=LossStatus.NOT_LOST,
            registry_total=registry_total,
            notification_total=notification_total,
            registry_items=registry_items,
            notification_items=notification_items,
            reason="REGISTRY_NOTIFICATION_MATCH",
        )


__all__ = [
    "CONFIRMED_LOSS_STATUSES",
    "DATA_INCOMPLETE_MESSAGE_RU",
    "LedgerEvent",
    "LossDecision",
    "LossRegistryService",
    "LossStatus",
    "NotificationReconciliation",
    "SkuReconciliationInput",
    "SourceIntegrity",
    "reconcile_sku",
]
