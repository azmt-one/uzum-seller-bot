"""Atomic handoff of hourly sales snapshots to the existing durable outbox."""
from __future__ import annotations

import json
import sqlite3
from collections.abc import Callable, Sequence
from datetime import datetime, timezone
from typing import Any


def stage_hourly_digest(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    period_start: datetime,
    period_end: datetime,
    summaries: Sequence[dict[str, Any]],
    text: str,
) -> bool:
    """Persist the message, acknowledge exactly its rows, advance the schedule.

    The schedule comparison serializes competing workers. A crash cannot leave
    cleared sales without a durable message. Telegram itself has no idempotency
    key: a crash after delivery but before its acknowledgement is still ambiguous.
    """
    start = period_start.astimezone(timezone.utc).isoformat(timespec="seconds")
    end = period_end.astimezone(timezone.utc).isoformat(timespec="seconds")
    keys = [(int(telegram_id), int(summary["shop_id"]), str(key))
            for summary in summaries for key in summary["event_keys"]]
    if not keys or not text.strip():
        raise ValueError("Hourly digest has no snapshot or message")
    with connect() as connection:
        connection.execute("BEGIN IMMEDIATE")
        row = connection.execute(
            "SELECT last_sent_at FROM sales_digest_user_state WHERE telegram_id = ?",
            (int(telegram_id),),
        ).fetchone()
        if row is None or row[0] != start:
            return False
        connection.execute(
            """INSERT INTO notification_outbox
            (event_type, telegram_id, shop_id, event_key, payload_json,
             status, attempts, created_at, updated_at)
            VALUES ('hourly_sales_digest', ?, 0, ?, ?, 'pending', 0, ?, ?)""",
            (int(telegram_id), f"hourly:{start}:{end}",
             json.dumps({"text": text, "auto_translate": False,
                         "shop_ids": sorted({shop_id for _, shop_id, _ in keys})}, ensure_ascii=False), end, end),
        )
        connection.executemany(
            "DELETE FROM sales_digest_queue WHERE telegram_id = ? AND shop_id = ? AND event_key = ?",
            keys,
        )
        connection.execute(
            "UPDATE sales_digest_user_state SET last_sent_at = ?, updated_at = ? WHERE telegram_id = ?",
            (end, end, int(telegram_id)),
        )
        connection.executemany(
            """INSERT INTO sales_digest_state (telegram_id, shop_id, last_sent_at, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id) DO UPDATE SET
                last_sent_at = excluded.last_sent_at, updated_at = excluded.updated_at""",
            [(int(telegram_id), int(summary["shop_id"]), end, end) for summary in summaries],
        )
    return True
