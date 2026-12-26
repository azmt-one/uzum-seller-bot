"""SQLite ownership and retry rules for Telegram background deliveries."""

from __future__ import annotations

import asyncio
import math
import sqlite3
from datetime import UTC, datetime, timedelta
from typing import Any
from uuid import uuid4


def ensure_claim_column(conn: sqlite3.Connection) -> None:
    if "delivery_lease" not in {
        r[1] for r in conn.execute("PRAGMA table_info(notification_outbox)")
    }:
        conn.execute("ALTER TABLE notification_outbox ADD COLUMN delivery_lease TEXT")


def claim(connect, limit: int, now: datetime) -> list[dict[str, Any]]:
    stamp = now.isoformat(timespec="seconds")
    cutoff = (now - timedelta(minutes=5)).isoformat(timespec="seconds")
    with connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        conn.execute(
            """UPDATE notification_outbox SET status='pending', updated_at=?, delivery_lease=NULL
               WHERE status='processing' AND updated_at < ?""",
            (stamp, cutoff),
        )
        rows = conn.execute(
            """SELECT * FROM notification_outbox
               WHERE status='pending' AND (next_attempt_at IS NULL OR next_attempt_at <= ?)
               ORDER BY CASE WHEN event_type='access_issue' THEN 0 ELSE 1 END, id LIMIT ?""",
            (stamp, max(1, int(limit))),
        ).fetchall()
        claimed = []
        for row in rows:
            lease = uuid4().hex
            conn.execute(
                """UPDATE notification_outbox SET status='processing', updated_at=?, delivery_lease=?
                   WHERE id=? AND status='pending'""",
                (stamp, lease, row["id"]),
            )
            claimed.append(
                dict(row, status="processing", updated_at=stamp, delivery_lease=lease)
            )
        conn.commit()
    return claimed


def renew(connect, row) -> bool:
    with connect() as conn:
        changed = conn.execute(
            """UPDATE notification_outbox SET updated_at=?
               WHERE id=? AND delivery_lease=? AND status='processing'""",
            (
                datetime.now(UTC).isoformat(timespec="seconds"),
                row["id"],
                row["delivery_lease"],
            ),
        ).rowcount
        conn.commit()
    return changed == 1


async def deliver(connect, row, sender, *args, **kwargs):
    # Rows read from SQLite always have a lease. An explicitly empty one cannot send.
    if "delivery_lease" in row and (
        not row["delivery_lease"] or not await asyncio.to_thread(renew, connect, row)
    ):
        raise LostLease
    # Keep one network operation strictly shorter than the five-minute reclaim window.
    async with asyncio.timeout(120):
        return await sender(*args, **kwargs)


class LostLease(Exception):
    """The row was removed, cancelled or reassigned while the batch was waiting."""


def retry_deadline(now: datetime, seconds: float) -> str:
    # SQL timestamps have second precision. Round up so we never retry early.
    return (now + timedelta(seconds=max(1, math.ceil(seconds)) + 1)).isoformat(
        timespec="seconds"
    )


def pause_campaign(connect, campaign_id, target, now, seconds):
    with connect() as conn:
        conn.execute(
            """UPDATE broadcast_recipients SET status='retry',attempts=MAX(0,attempts-1),
               last_error='telegram_retry_after',updated_at=?
               WHERE campaign_id=? AND telegram_id=? AND status='sending'""",
            (retry_deadline(now, seconds), campaign_id, target),
        )
        conn.commit()


def campaign_paused(conn, campaign_id, now):
    return (
        conn.execute(
            """SELECT 1 FROM broadcast_recipients WHERE campaign_id=? AND status='retry'
           AND last_error='telegram_retry_after' AND updated_at>? LIMIT 1""",
            (campaign_id, now.isoformat(timespec="seconds")),
        ).fetchone()
        is not None
    )


def weak_locks():
    from weakref import WeakValueDictionary

    return WeakValueDictionary()


_writes = weak_locks()


def slot_write_lock() -> asyncio.Lock:
    return _writes.setdefault(asyncio.get_running_loop(), asyncio.Lock())


def acquire_instance(path: str):
    """Hold until process exit. Never unlink the inode while a peer may see it."""
    import os
    from pathlib import Path

    if path == ":memory:":
        return None
    target = Path(path).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    stream = target.with_name(target.name + ".instance.lock").open("a+b")
    try:
        if os.name == "nt":
            import msvcrt

            stream.seek(0)
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError as error:
        stream.close()
        raise RuntimeError(
            "SQLite instance lock unavailable. Check for an active bot or unsupported volume."
        ) from error
    return stream


def pause_recipient(connect, row, batch, now, seconds):
    """Postpone the same recipient's queued work without touching other leases."""
    deadline = retry_deadline(now, seconds)
    uid = int(row["telegram_id"])
    stamp = now.isoformat(timespec="seconds")
    with connect() as conn:
        conn.execute(
            """UPDATE notification_outbox SET next_attempt_at=?, updated_at=?
               WHERE status='pending' AND telegram_id=? AND
               (next_attempt_at IS NULL OR next_attempt_at<?)""",
            (deadline, stamp, uid, deadline),
        )
        conn.executemany(
            """UPDATE notification_outbox SET status='pending',delivery_lease=NULL,
               next_attempt_at=?,updated_at=?,last_error='telegram_retry_after'
               WHERE status='processing' AND id=? AND telegram_id=? AND delivery_lease=?""",
            [
                (deadline, stamp, item["id"], uid, item["delivery_lease"])
                for item in batch
                if item.get("delivery_lease") and int(item["telegram_id"]) == uid
            ],
        )
        conn.commit()
