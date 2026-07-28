from __future__ import annotations

import json
import sqlite3
import statistics
from collections import Counter, defaultdict
from collections.abc import Callable
from datetime import datetime, timedelta, timezone
from typing import Any


def utc_now_text() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def init_analytics_tables(connection: sqlite3.Connection) -> None:
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS product_events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL DEFAULT 0,
            event_name TEXT NOT NULL,
            properties_json TEXT NOT NULL DEFAULT '{}',
            created_at TEXT NOT NULL
        )
        """
    )
    connection.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_product_events_funnel
        ON product_events (event_name, created_at, telegram_id)
        """
    )
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS first_value_state (
            telegram_id INTEGER PRIMARY KEY,
            first_value_event TEXT NOT NULL,
            first_value_at TEXT NOT NULL
        )
        """
    )


def record_event(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    event_name: str,
    shop_id: int | None = None,
    properties: dict[str, Any] | None = None,
    first_value: bool = False,
) -> None:
    with connect() as connection:
        init_analytics_tables(connection)
        now = utc_now_text()
        connection.execute(
            """
            INSERT INTO product_events (
                telegram_id, shop_id, event_name, properties_json, created_at
            ) VALUES (?, ?, ?, ?, ?)
            """,
            (
                int(telegram_id),
                int(shop_id or 0),
                str(event_name),
                json.dumps(properties or {}, ensure_ascii=False, default=str),
                now,
            ),
        )
        if first_value:
            connection.execute(
                """
                INSERT OR IGNORE INTO first_value_state (
                    telegram_id, first_value_event, first_value_at
                ) VALUES (?, ?, ?)
                """,
                (int(telegram_id), str(event_name), now),
            )
        connection.commit()


def product_metrics_snapshot(
    connect: Callable[[], sqlite3.Connection],
    *,
    now: datetime | None = None,
) -> dict[str, Any]:
    """Return privacy-preserving aggregate funnel and retention metrics."""

    current = (now or datetime.now(timezone.utc)).astimezone(timezone.utc)
    with connect() as connection:
        init_analytics_tables(connection)
        rows = connection.execute(
            """
            SELECT telegram_id, event_name, properties_json, created_at
            FROM product_events
            WHERE created_at >= ?
            ORDER BY telegram_id, created_at
            """,
            (
                (current - timedelta(days=90)).isoformat(timespec="seconds"),
            ),
        ).fetchall()
        first_value_count = int(
            connection.execute(
                "SELECT COUNT(*) FROM first_value_state"
            ).fetchone()[0]
        )
        first_value_rows = connection.execute(
            """
            SELECT f.first_value_at, MIN(p.created_at) AS started_at
            FROM first_value_state AS f
            LEFT JOIN product_events AS p
              ON p.telegram_id = f.telegram_id
             AND p.event_name = 'bot.started'
            GROUP BY f.telegram_id, f.first_value_at
            """
        ).fetchall()
        table_names = {
            str(row[0])
            for row in connection.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table'"
            ).fetchall()
        }
        notification_delivery: dict[str, int] = {}
        notification_preferences = {"enabled": 0, "disabled": 0}
        if "notification_outbox" in table_names:
            notification_delivery = {
                str(row[0]): int(row[1])
                for row in connection.execute(
                    """
                    SELECT status, COUNT(*)
                    FROM notification_outbox
                    GROUP BY status
                    """
                ).fetchall()
            }
        if "product_settings" in table_names:
            preference_rows = connection.execute(
                """
                SELECT notify_sales, notify_orders, notify_reviews,
                       notify_cancellations, notify_low_stock,
                       notify_out_of_stock
                FROM product_settings
                """
            ).fetchall()
            for preference_row in preference_rows:
                for value in preference_row:
                    if int(value or 0) == 1:
                        notification_preferences["enabled"] += 1
                    else:
                        notification_preferences["disabled"] += 1

    events_by_user: dict[int, list[tuple[str, datetime]]] = defaultdict(list)
    event_users: dict[str, set[int]] = defaultdict(set)
    nonrenewal_reasons: Counter[str] = Counter()
    feature_access_users: dict[tuple[str, str], set[int]] = defaultdict(set)
    for row in rows:
        telegram_id = int(
            row["telegram_id"] if hasattr(row, "keys") else row[0]
        )
        event_name = str(
            row["event_name"] if hasattr(row, "keys") else row[1]
        )
        raw_properties = (
            row["properties_json"] if hasattr(row, "keys") else row[2]
        )
        raw_time = row["created_at"] if hasattr(row, "keys") else row[3]
        try:
            event_time = datetime.fromisoformat(
                str(raw_time).replace("Z", "+00:00")
            )
        except (TypeError, ValueError):
            continue
        if event_time.tzinfo is None:
            event_time = event_time.replace(tzinfo=timezone.utc)
        event_time = event_time.astimezone(timezone.utc)
        events_by_user[telegram_id].append((event_name, event_time))
        event_users[event_name].add(telegram_id)
        try:
            properties = json.loads(str(raw_properties or "{}"))
        except json.JSONDecodeError:
            properties = {}
        if event_name in {
            "dashboard.today.opened",
            "review.queue.opened",
            "review.reply.published",
            "payment.plan_selected",
        }:
            access_level = str(
                properties.get("access_level")
                if isinstance(properties, dict)
                else ""
            ) or "unknown"
            feature_access_users[(event_name, access_level)].add(telegram_id)
        if event_name == "subscription.nonrenewal_reason":
            reason = str(
                properties.get("reason") if isinstance(properties, dict) else ""
            )
            if reason:
                nonrenewal_reasons[reason] += 1

    retention: dict[str, dict[str, int]] = {}
    for days in (1, 7, 30):
        eligible = 0
        retained = 0
        for user_events in events_by_user.values():
            starts = [
                value
                for name, value in user_events
                if name == "bot.started"
            ]
            if not starts:
                continue
            first = min(starts)
            if first + timedelta(days=days + 1) > current:
                continue
            eligible += 1
            window_start = first + timedelta(days=days)
            window_end = window_start + timedelta(days=1)
            if any(
                window_start <= value < window_end
                for _, value in user_events
            ):
                retained += 1
        retention[f"d{days}"] = {
            "eligible": eligible,
            "retained": retained,
        }

    feature_counts = Counter(
        {
            name: len(users)
            for name, users in event_users.items()
            if name
            in {
                "dashboard.today.opened",
                "review.queue.opened",
                "review.reply.published",
                "payment.plan_selected",
            }
        }
    )
    trial_users = event_users.get("trial.started", set())
    paid_users = event_users.get("subscription.payment_approved", set())
    first_value_seconds: list[float] = []
    for row in first_value_rows:
        raw_value = (
            row["first_value_at"] if hasattr(row, "keys") else row[0]
        )
        raw_start = row["started_at"] if hasattr(row, "keys") else row[1]
        if not raw_value or not raw_start:
            continue
        try:
            value_at = datetime.fromisoformat(
                str(raw_value).replace("Z", "+00:00")
            )
            started_at = datetime.fromisoformat(
                str(raw_start).replace("Z", "+00:00")
            )
        except (TypeError, ValueError):
            continue
        if value_at.tzinfo is None:
            value_at = value_at.replace(tzinfo=timezone.utc)
        if started_at.tzinfo is None:
            started_at = started_at.replace(tzinfo=timezone.utc)
        seconds = (value_at - started_at).total_seconds()
        if seconds >= 0:
            first_value_seconds.append(seconds)
    return {
        "events": {name: len(users) for name, users in event_users.items()},
        "first_value_users": first_value_count,
        "median_time_to_first_value_seconds": (
            statistics.median(first_value_seconds)
            if first_value_seconds
            else None
        ),
        "trial_users": len(trial_users),
        "trial_to_paid_users": len(trial_users & paid_users),
        "retention": retention,
        "features": dict(feature_counts),
        "features_by_access": {
            f"{name}:{access}": len(users)
            for (name, access), users in feature_access_users.items()
        },
        "nonrenewal_reasons": dict(nonrenewal_reasons),
        "notification_delivery": notification_delivery,
        "notification_preferences": notification_preferences,
    }
