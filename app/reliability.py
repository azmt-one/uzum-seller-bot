"""Small, process-local guards for expensive reads and bounded maintenance."""
from __future__ import annotations

import asyncio
import sqlite3
from functools import wraps
from typing import Any


def serialize_loss_reads(scope):
    # Re-check permissions and the existing cache inside the lock. Never share
    # mutable results or exception objects between independent callers.
    locks: dict[tuple[Any, ...], tuple[asyncio.Lock, int]] = {}

    def decorate(load):
        @wraps(load)
        async def guarded(client, shop_id, *, telegram_id=None, force_refresh=False):
            key = (asyncio.get_running_loop(), telegram_id, scope(client, shop_id))
            lock, count = locks.get(key, (asyncio.Lock(), 0))
            locks[key] = (lock, count + 1)
            try:
                async with lock:
                    return await load(client, shop_id, telegram_id=telegram_id,
                                      force_refresh=force_refresh)
            finally:
                remaining = locks[key][1] - 1
                if remaining:
                    locks[key] = (lock, remaining)
                else:
                    del locks[key]
        return guarded
    return decorate


def prune_audit(conn: sqlite3.Connection, cutoff: str) -> None:
    conn.execute(
        """DELETE FROM cabinet_api_audit WHERE id IN (
            SELECT id FROM cabinet_api_audit WHERE created_at < ?
            ORDER BY created_at LIMIT 512
        )""", (cutoff,)
    )


def reject_streak(row: dict[str, Any], status: int) -> int:
    if status not in (400, 404) or row.get("status") != "checking" or row.get("write_attempts"):
        return 0
    prefix = f"search_rejected:{status}:"
    previous = str(row.get("last_error") or "")
    return 2 if previous == prefix + "1" else 3 if previous == prefix + "2" else 1


_probe_cursor = 0


async def verify_forbidden(client, rows, eligible, resume, now, api_error):
    """Probe only paused reads. A successful directory call proves no slot rights."""
    from .slot_diagnostics import SlotStats
    from .slot_policy import identity_matches

    global _probe_cursor
    # Rotate through denied requests across successive manager checks.
    rows = sorted(rows, key=lambda r: (r["id"] <= _probe_cursor, r["id"]))
    resumed = 0
    probes = 0
    for row in rows:
        if probes >= 3:
            break
        if not await asyncio.to_thread(eligible, row):
            continue
        probes += 1
        _probe_cursor = row["id"]
        try:
            invoice = await asyncio.wait_for(
                client.get_invoice(int(row["shop_id"]), int(row["invoice_id"])), 15)
            if not isinstance(invoice, dict) or not identity_matches(row, invoice):
                continue
            slots = await asyncio.wait_for(client.get_time_slots(*SlotStats().query(row, now())), 15)
            if isinstance(slots, list):
                resumed += int(await asyncio.to_thread(resume, row))
        except api_error as error:
            if error.status in (401, 429):
                break
        except (OSError, ValueError, TypeError, KeyError):
            continue
    return resumed


def resume_paused(connect, row, timestamp):
    with connect() as conn:
        changed = conn.execute(
            """UPDATE fbo_slot_requests SET status='searching', next_check_at=?,
               updated_at=?, consecutive_errors=0, last_error=NULL
               WHERE id=? AND telegram_id=? AND shop_id=? AND invoice_id=?
               AND status='paused' AND write_attempts=0 AND last_error=? AND updated_at=?""",
            (timestamp, timestamp, row["id"], row["telegram_id"], row["shop_id"],
             row["invoice_id"], row["last_error"], row["updated_at"]),
        ).rowcount
        conn.commit()
        return changed == 1
