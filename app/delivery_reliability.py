from __future__ import annotations

import sqlite3
from collections.abc import Callable
from datetime import datetime, timedelta, timezone
from typing import Any

Connect = Callable[[], sqlite3.Connection]
Enqueue = Callable[[str, int, int, str, dict[str, Any]], bool]


def ensure_outbox_event(
    enqueue: Enqueue,
    connect: Connect,
    *,
    event_type: str,
    telegram_id: int,
    shop_id: int,
    event_key: str,
    payload: dict[str, Any],
) -> bool:
    """Insert an event once or confirm that its durable row already exists."""

    if enqueue(event_type, telegram_id, shop_id, event_key, payload):
        return True
    with connect() as connection:
        row = connection.execute(
            """
            SELECT 1 FROM notification_outbox
            WHERE event_type = ? AND telegram_id = ?
              AND shop_id = ? AND event_key = ?
            LIMIT 1
            """,
            (event_type, telegram_id, shop_id, event_key),
        ).fetchone()
    return row is not None


def recover_stale_subscription_claims(
    connect: Connect,
    *,
    now: datetime,
    lease_seconds: int,
) -> int:
    """Return abandoned manual reminder claims to the visible admin queue."""

    now_utc = now.astimezone(timezone.utc)
    now_text = now_utc.isoformat(timespec="seconds")
    stale_before = (
        now_utc - timedelta(seconds=max(1, lease_seconds))
    ).isoformat(timespec="seconds")
    with connect() as connection:
        changed = connection.execute(
            """
            UPDATE subscription_reminder_queue
            SET status = 'pending', reviewed_by = NULL, reviewed_at = NULL,
                updated_at = ?, last_error = 'stale_sending_recovered'
            WHERE status = 'sending' AND updated_at < ?
            """,
            (now_text, stale_before),
        ).rowcount
        connection.commit()
    return max(0, int(changed or 0))


def recover_stale_fbo_checks(
    connection: sqlite3.Connection,
    *,
    now: datetime,
    lease_seconds: int,
) -> int:
    """Release only expired read-only FBO check leases inside a transaction."""

    now_utc = now.astimezone(timezone.utc)
    now_text = now_utc.isoformat(timespec="seconds")
    stale_before = (
        now_utc - timedelta(seconds=max(1, lease_seconds))
    ).isoformat(timespec="seconds")
    changed = connection.execute(
        """
        UPDATE fbo_slot_requests
        SET status = 'searching', next_check_at = ?, updated_at = ?,
            last_error = COALESCE(last_error, 'stale_check_recovered')
        WHERE status = 'checking' AND updated_at < ?
        """,
        (now_text, now_text, stale_before),
    ).rowcount
    return max(0, int(changed or 0))
