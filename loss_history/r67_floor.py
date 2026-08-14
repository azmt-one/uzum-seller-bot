from __future__ import annotations

import json
import logging
import os
import sqlite3
import threading
from collections.abc import Callable, Mapping
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

LOGGER = logging.getLogger(__name__)
_LOCK = threading.Lock()
_TABLE = "historical_loss_floor"

_ROW_FIELDS = (
    "sku_key",
    "product_id",
    "product_title",
    "sku_id",
    "sku_title",
    "sku_full_title",
    "barcode",
    "seller_item_code",
    "price",
    "commission",
    "accepted",
    "sold",
    "gross_sold",
    "fbs_sold",
    "fbo_sold",
    "current_stock",
    "seller_returns",
    "buyer_returns_in_transit",
    "compensated",
    "accounted",
)


def _database_path() -> Path:
    raw = (
        os.getenv("DB_PATH", "").strip()
        or os.getenv("BOT_DB_PATH", "").strip()
        or "bot.db"
    )
    return Path(raw)


def _connect_existing() -> sqlite3.Connection | None:
    path = _database_path()
    # main.py creates the production database before any loss report is run.
    # Do not create surprise bot.db files for isolated unit/import tests.
    if not path.exists():
        return None
    timeout = max(
        1.0,
        min(
            60.0,
            float(os.getenv("SQLITE_BUSY_TIMEOUT_MS", "10000") or "10000")
            / 1000.0,
        ),
    )
    conn = sqlite3.connect(str(path), timeout=timeout)
    conn.row_factory = sqlite3.Row
    conn.execute(f"PRAGMA busy_timeout={int(timeout * 1000)}")
    return conn


def _ensure_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        f"""
        CREATE TABLE IF NOT EXISTS {_TABLE} (
            shop_id INTEGER NOT NULL,
            sku_key TEXT NOT NULL,
            unresolved_qty INTEGER NOT NULL DEFAULT 0,
            compensated_seen INTEGER NOT NULL DEFAULT 0,
            row_json TEXT NOT NULL DEFAULT '{{}}',
            first_seen_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (shop_id, sku_key)
        )
        """
    )


def _safe_int(value: Any) -> int:
    if value is None or isinstance(value, bool):
        return 0
    try:
        return max(0, int(value))
    except (TypeError, ValueError, OverflowError):
        return 0


def _safe_float(value: Any) -> float:
    if value is None or isinstance(value, bool):
        return 0.0
    try:
        result = float(value)
    except (TypeError, ValueError, OverflowError):
        return 0.0
    if result < 0:
        return 0.0
    return result


def _utc_text() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _stored_row(source: Mapping[str, Any], *, sku_key: str, qty: int) -> dict[str, Any]:
    row = {field: source.get(field) for field in _ROW_FIELDS}
    row["sku_key"] = sku_key
    row["missing"] = _safe_int(qty)
    row["defected"] = 0
    row["confirmed_loss"] = False
    row["claim_eligible"] = True
    row["reconciliation_complete"] = False
    row["evidence_level"] = "historical_fbo_persistent_floor"
    row["data_source"] = "historical_fbo_reconciliation"
    row["missing_source"] = "historical_fbo_reconciliation"
    row["source_filters"] = ["HISTORICAL_FBO", "PERSISTENT_FLOOR"]
    row["loss_all_time"] = True
    row["loss_only"] = True
    row["historical_floor_applied"] = True
    return row


def _decode_row(value: Any, *, sku_key: str, qty: int) -> dict[str, Any]:
    try:
        decoded = json.loads(str(value or "{}"))
    except (TypeError, ValueError, json.JSONDecodeError):
        decoded = {}
    source = decoded if isinstance(decoded, Mapping) else {}
    return _stored_row(source, sku_key=sku_key, qty=qty)


def _diagnostics(status: Mapping[str, Any]) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    raw = status.get("history_sku_diagnostics")
    if not isinstance(raw, (list, tuple)):
        return result
    for item in raw:
        if not isinstance(item, Mapping):
            continue
        key = str(item.get("sku_key") or "").strip()
        if key:
            result[key] = dict(item)
    return result


def _load_durable_floor(
    conn: sqlite3.Connection,
    shop_id: int,
) -> dict[str, dict[str, Any]]:
    rows = conn.execute(
        f"""
        SELECT sku_key, unresolved_qty, compensated_seen, row_json,
               first_seen_at, updated_at
        FROM {_TABLE}
        WHERE shop_id = ? AND unresolved_qty > 0
        """,
        (int(shop_id),),
    ).fetchall()
    result: dict[str, dict[str, Any]] = {}
    for record in rows:
        key = str(record["sku_key"] or "").strip()
        qty = _safe_int(record["unresolved_qty"])
        if not key or qty <= 0:
            continue
        result[key] = {
            "qty": qty,
            "compensated_seen": _safe_int(record["compensated_seen"]),
            "row": _decode_row(record["row_json"], sku_key=key, qty=qty),
            "first_seen_at": str(record["first_seen_at"] or ""),
            "durable": True,
        }
    return result


def _load_existing_snapshot_floor(
    conn: sqlite3.Connection,
    shop_id: int,
) -> dict[str, dict[str, Any]]:
    """Bootstrap R67 from the already deployed per-user loss snapshot.

    We deliberately do not bootstrap from loss_defect_events: older releases
    produced known false-positive events, so taking a historical MAX from that
    table would permanently revive bad quantities.
    """

    exists = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='product_loss_snapshot'"
    ).fetchone()
    if not exists:
        return {}
    rows = conn.execute(
        """
        SELECT sku_key, product_title, sku_title, sku_id, barcode,
               missing_qty, price, updated_at
        FROM product_loss_snapshot
        WHERE shop_id = ? AND missing_qty > 0
        """,
        (int(shop_id),),
    ).fetchall()
    result: dict[str, dict[str, Any]] = {}
    for record in rows:
        key = str(record["sku_key"] or "").strip()
        qty = _safe_int(record["missing_qty"])
        if not key or qty <= 0:
            continue
        previous = result.get(key)
        if previous is not None and _safe_int(previous.get("qty")) >= qty:
            continue
        source = {
            "sku_key": key,
            "product_title": str(record["product_title"] or ""),
            "sku_title": str(record["sku_title"] or ""),
            "sku_id": str(record["sku_id"] or ""),
            "barcode": str(record["barcode"] or ""),
            "price": _safe_float(record["price"]),
        }
        result[key] = {
            "qty": qty,
            "compensated_seen": 0,
            "row": _stored_row(source, sku_key=key, qty=qty),
            "first_seen_at": str(record["updated_at"] or ""),
            "durable": False,
        }
    return result


def _upsert_floor(
    conn: sqlite3.Connection,
    *,
    shop_id: int,
    sku_key: str,
    qty: int,
    compensated_seen: int,
    row: Mapping[str, Any],
    first_seen_at: str,
) -> None:
    now = _utc_text()
    if qty <= 0:
        conn.execute(
            f"DELETE FROM {_TABLE} WHERE shop_id = ? AND sku_key = ?",
            (int(shop_id), str(sku_key)),
        )
        return
    payload = json.dumps(
        _stored_row(row, sku_key=sku_key, qty=qty),
        ensure_ascii=False,
        separators=(",", ":"),
        default=str,
    )
    conn.execute(
        f"""
        INSERT INTO {_TABLE} (
            shop_id, sku_key, unresolved_qty, compensated_seen, row_json,
            first_seen_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT (shop_id, sku_key) DO UPDATE SET
            unresolved_qty = excluded.unresolved_qty,
            compensated_seen = excluded.compensated_seen,
            row_json = excluded.row_json,
            updated_at = excluded.updated_at
        """,
        (
            int(shop_id),
            str(sku_key),
            int(qty),
            int(compensated_seen),
            payload,
            str(first_seen_at or now),
            now,
        ),
    )


def stabilize_historical_losses(
    *,
    shop_id: int,
    merged: dict[str, dict[str, Any]],
    scan_status: dict[str, Any],
    row_key: Callable[[dict[str, Any]], str],
) -> dict[str, int]:
    """Make already observed losses monotonic until explicit compensation.

    Current stock, a later invoice, or later sales can change the reconstructed
    all-time balance, but they cannot prove that an earlier missing unit was
    recovered. R67 therefore keeps a durable unresolved floor. The only
    automatic decrement accepted here is a *new* compensation unit observed
    after the floor was established. Other resolution signals can be added
    later only when they can be tied unambiguously to the missing SKU.
    """

    stats = {
        "loaded_rows": 0,
        "loaded_units": 0,
        "restored_rows": 0,
        "restored_units": 0,
        "raised_rows": 0,
        "raised_units": 0,
        "resolved_units": 0,
        "persisted_rows": 0,
    }
    conn = _connect_existing()
    if conn is None:
        scan_status["history_floor_available"] = False
        return stats

    with _LOCK:
        try:
            _ensure_schema(conn)
            durable = _load_durable_floor(conn, int(shop_id))
            snapshot = _load_existing_snapshot_floor(conn, int(shop_id))
            diagnostics = _diagnostics(scan_status)

            floors = dict(durable)
            for key, candidate in snapshot.items():
                existing = floors.get(key)
                if existing is None or _safe_int(candidate.get("qty")) > _safe_int(
                    existing.get("qty")
                ):
                    # Snapshot bootstrap starts with the current compensation
                    # total as its baseline so old compensation is not applied
                    # retroactively a second time.
                    candidate = dict(candidate)
                    candidate["compensated_seen"] = _safe_int(
                        diagnostics.get(key, {}).get("compensated")
                    )
                    floors[key] = candidate

            stats["loaded_rows"] = len(floors)
            stats["loaded_units"] = sum(
                _safe_int(item.get("qty")) for item in floors.values()
            )

            current_by_key: dict[str, dict[str, Any]] = {}
            for key_hint, item in list(merged.items()):
                if not isinstance(item, dict):
                    continue
                try:
                    key = str(row_key(item) or key_hint).strip()
                except Exception:  # noqa: BLE001 - diagnostic identity fallback
                    key = str(key_hint).strip()
                if key:
                    current_by_key[key] = item

            # First resolve only with compensation that appeared after the
            # floor baseline, then restore any quantity a fresh balance tried
            # to erase.
            for key, floor in list(floors.items()):
                floor_qty = _safe_int(floor.get("qty"))
                diag_comp = _safe_int(diagnostics.get(key, {}).get("compensated"))
                compensated_seen = _safe_int(floor.get("compensated_seen"))
                if diag_comp > compensated_seen:
                    resolved = min(floor_qty, diag_comp - compensated_seen)
                    floor_qty -= resolved
                    compensated_seen = diag_comp
                    stats["resolved_units"] += resolved
                if floor_qty <= 0:
                    _upsert_floor(
                        conn,
                        shop_id=int(shop_id),
                        sku_key=key,
                        qty=0,
                        compensated_seen=compensated_seen,
                        row=floor.get("row") or {},
                        first_seen_at=str(floor.get("first_seen_at") or ""),
                    )
                    floors.pop(key, None)
                    continue

                current = current_by_key.get(key)
                current_qty = _safe_int((current or {}).get("missing"))
                if current_qty < floor_qty:
                    delta = floor_qty - current_qty
                    if current is None:
                        restored = _stored_row(
                            floor.get("row") or {}, sku_key=key, qty=floor_qty
                        )
                        merged[key] = restored
                        current_by_key[key] = restored
                    else:
                        current["current_reconciled_missing"] = current_qty
                        current["missing"] = floor_qty
                        current["historical_floor_applied"] = True
                        current["evidence_level"] = "historical_fbo_persistent_floor"
                        current["data_source"] = "historical_fbo_reconciliation"
                        current["missing_source"] = "historical_fbo_reconciliation"
                        filters = list(current.get("source_filters") or [])
                        if "PERSISTENT_FLOOR" not in filters:
                            filters.append("PERSISTENT_FLOOR")
                        current["source_filters"] = filters
                    stats["restored_rows"] += 1
                    stats["restored_units"] += delta

                floor["qty"] = floor_qty
                floor["compensated_seen"] = compensated_seen

            # Persist the maximum unresolved quantity now visible. This makes
            # the next scan/restart independent of current stock changes.
            for key, current in current_by_key.items():
                qty = _safe_int(current.get("missing"))
                if qty <= 0:
                    continue
                diag_comp = _safe_int(diagnostics.get(key, {}).get("compensated"))
                existing = floors.get(key)
                old_qty = _safe_int((existing or {}).get("qty"))
                if qty > old_qty:
                    stats["raised_rows"] += 1
                    stats["raised_units"] += qty - old_qty
                first_seen = str((existing or {}).get("first_seen_at") or _utc_text())
                compensated_seen = (
                    _safe_int((existing or {}).get("compensated_seen"))
                    if existing is not None
                    else diag_comp
                )
                _upsert_floor(
                    conn,
                    shop_id=int(shop_id),
                    sku_key=key,
                    qty=max(qty, old_qty),
                    compensated_seen=compensated_seen,
                    row=current,
                    first_seen_at=first_seen,
                )
                stats["persisted_rows"] += 1

            # Persist bootstrap/restored floors even when the fresh ledger had
            # no positive row for that SKU.
            for key, floor in floors.items():
                if key in current_by_key:
                    continue
                qty = _safe_int(floor.get("qty"))
                if qty <= 0:
                    continue
                _upsert_floor(
                    conn,
                    shop_id=int(shop_id),
                    sku_key=key,
                    qty=qty,
                    compensated_seen=_safe_int(floor.get("compensated_seen")),
                    row=floor.get("row") or {},
                    first_seen_at=str(floor.get("first_seen_at") or _utc_text()),
                )
                stats["persisted_rows"] += 1

            conn.commit()
        except sqlite3.Error as error:
            conn.rollback()
            LOGGER.warning(
                "R67 persistent loss floor unavailable shop=%s error=%s",
                shop_id,
                type(error).__name__,
            )
            scan_status["history_floor_available"] = False
            return stats
        finally:
            conn.close()

    scan_status.update(
        history_floor_available=True,
        history_floor_formula_version=9,
        history_floor_loaded_rows=stats["loaded_rows"],
        history_floor_loaded_units=stats["loaded_units"],
        history_floor_restored_rows=stats["restored_rows"],
        history_floor_restored_units=stats["restored_units"],
        history_floor_raised_rows=stats["raised_rows"],
        history_floor_raised_units=stats["raised_units"],
        history_floor_resolved_units=stats["resolved_units"],
        history_floor_persisted_rows=stats["persisted_rows"],
    )
    if stats["restored_rows"] or stats["raised_rows"] or stats["loaded_rows"]:
        scan_status["history_formula_version"] = max(
            9, _safe_int(scan_status.get("history_formula_version"))
        )
        scan_status["history_mapping_strategy"] = (
            "r67_persistent_unresolved_loss_floor"
        )
    if any(_safe_int(item.get("missing")) > 0 for item in merged.values()):
        scan_status["missing_data_available"] = True
        source = str(scan_status.get("missing_source") or "unavailable")
        if source == "unavailable":
            scan_status["missing_source"] = "historical_fbo_reconciliation"

    LOGGER.info(
        "R67 persistent loss floor shop=%s loaded=%s/%s restored=%s/%s "
        "raised=%s/%s resolved=%s persisted=%s",
        shop_id,
        stats["loaded_rows"],
        stats["loaded_units"],
        stats["restored_rows"],
        stats["restored_units"],
        stats["raised_rows"],
        stats["raised_units"],
        stats["resolved_units"],
        stats["persisted_rows"],
    )
    return stats
