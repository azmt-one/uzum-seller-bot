from __future__ import annotations

import sqlite3
from collections.abc import Callable, Iterable
from datetime import datetime, timedelta, timezone
from typing import Any

FULL_TRIAL_MIGRATION_KEY = "full_feature_trial_reset_2026_08_09_r48"
LEGACY_FULL_TRIAL_KEYS = (
    "full_trial_reset_20260808_v1",
    "full_trial_reset_2026_08_08",
)


def _utc(value: datetime) -> datetime:
    if value.tzinfo is None:
        return value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc)


def _to_db(value: datetime) -> str:
    return _utc(value).isoformat(timespec="seconds")


def _from_db(value: Any) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return None
    return _utc(parsed)


def _table_names(connection: sqlite3.Connection) -> set[str]:
    return {
        str(row[0])
        for row in connection.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table'"
        ).fetchall()
    }


def reset_historical_trials_once(
    connect: Callable[[], sqlite3.Connection],
    *,
    trial_days: int = 3,
    excluded_telegram_ids: Iterable[int] = (),
    now: datetime | None = None,
    migration_key: str = FULL_TRIAL_MIGRATION_KEY,
) -> dict[str, int | bool]:
    """Give historical demo users one fresh full trial exactly once.

    Active paid subscriptions, blocked users, administrators and users who
    never started a demo are left unchanged. The marker and all resets share a
    single immediate transaction, so restarts cannot partially apply the reset.
    """
    if int(trial_days) < 1:
        raise ValueError("trial_days must be at least one")
    migration_key = str(migration_key).strip()
    if not migration_key:
        raise ValueError("migration_key must not be empty")

    current = _utc(now or datetime.now(timezone.utc))
    current_text = _to_db(current)
    trial_until_text = _to_db(current + timedelta(days=int(trial_days)))
    excluded = {int(value) for value in excluded_telegram_ids}
    stats: dict[str, int | bool] = {
        "applied": False,
        "candidates": 0,
        "reset": 0,
        "skipped_paid": 0,
        "skipped_blocked": 0,
        "skipped_admin": 0,
    }

    connection = connect()
    try:
        connection.execute("BEGIN IMMEDIATE")
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS full_trial_migrations (
                migration_key TEXT PRIMARY KEY,
                applied_at TEXT NOT NULL
            )
            """
        )
        if connection.execute(
            "SELECT 1 FROM full_trial_migrations WHERE migration_key = ?",
            (migration_key,),
        ).fetchone():
            connection.commit()
            return stats

        tables = _table_names(connection)
        legacy_applied = False
        if "trial_policy_migrations" in tables:
            legacy_applied = bool(
                connection.execute(
                    """
                    SELECT 1 FROM trial_policy_migrations
                    WHERE migration_key IN (?, ?)
                    """,
                    LEGACY_FULL_TRIAL_KEYS,
                ).fetchone()
            )
        if not legacy_applied and "trial_upgrade_migrations" in tables:
            legacy_columns = {
                str(row[1])
                for row in connection.execute(
                    "PRAGMA table_info(trial_upgrade_migrations)"
                ).fetchall()
            }
            if "key" in legacy_columns:
                legacy_applied = bool(
                    connection.execute(
                        """
                        SELECT 1 FROM trial_upgrade_migrations
                        WHERE key IN (?, ?)
                        """,
                        LEGACY_FULL_TRIAL_KEYS,
                    ).fetchone()
                )
            elif "migration_key" in legacy_columns:
                legacy_applied = bool(
                    connection.execute(
                        """
                        SELECT 1 FROM trial_upgrade_migrations
                        WHERE migration_key IN (?, ?)
                        """,
                        LEGACY_FULL_TRIAL_KEYS,
                    ).fetchone()
                )
        if legacy_applied:
            connection.execute(
                """
                INSERT INTO full_trial_migrations (migration_key, applied_at)
                VALUES (?, ?)
                """,
                (migration_key, current_text),
            )
            connection.commit()
            return stats

        required = {"subscriptions", "trial_redemptions", "trial_notice_state"}
        missing = sorted(required - tables)
        if missing:
            raise RuntimeError(
                "Full-trial reset requires initialized tables: " + ", ".join(missing)
            )

        historical: dict[int, tuple[str, str]] = {}
        legacy_paid_until: dict[int, datetime] = {}
        if "users" in tables:
            cursor = connection.execute("SELECT * FROM users")
            user_columns = [
                str(description[0]) for description in (cursor.description or ())
            ]
            if "telegram_id" in user_columns:
                for raw in cursor.fetchall():
                    row = dict(zip(user_columns, raw, strict=True))
                    telegram_id = int(row["telegram_id"])
                    paid_until = _from_db(row.get("subscription_until"))
                    if paid_until is not None:
                        legacy_paid_until[telegram_id] = paid_until
                    has_history = bool(
                        row.get("trial_started_at")
                        or row.get("trial_until")
                        or int(row.get("trial_used") or 0) == 1
                    )
                    if has_history:
                        historical[telegram_id] = (
                            str(row.get("trial_started_at") or current_text),
                            str(row.get("trial_until") or current_text),
                        )

        for raw in connection.execute(
            "SELECT telegram_id, started_at, trial_until FROM trial_redemptions"
        ).fetchall():
            telegram_id = int(raw[0])
            historical.setdefault(
                telegram_id,
                (str(raw[1] or current_text), str(raw[2] or current_text)),
            )

        subscription_rows: dict[int, dict[str, Any]] = {}
        for raw in connection.execute(
            """
            SELECT telegram_id, trial_started_at, trial_until,
                   subscription_until, blocked
            FROM subscriptions
            """
        ).fetchall():
            row = {
                "telegram_id": raw[0],
                "trial_started_at": raw[1],
                "trial_until": raw[2],
                "subscription_until": raw[3],
                "blocked": raw[4],
            }
            telegram_id = int(row["telegram_id"])
            subscription_rows[telegram_id] = row
            if row.get("trial_started_at") or row.get("trial_until"):
                historical.setdefault(
                    telegram_id,
                    (
                        str(row.get("trial_started_at") or current_text),
                        str(row.get("trial_until") or current_text),
                    ),
                )

        stats["candidates"] = len(historical)
        reset_ids: list[int] = []
        for telegram_id in sorted(historical):
            row = subscription_rows.get(telegram_id)
            if telegram_id in excluded:
                stats["skipped_admin"] = int(stats["skipped_admin"]) + 1
                continue
            if row is not None and int(row.get("blocked") or 0) == 1:
                stats["skipped_blocked"] = int(stats["skipped_blocked"]) + 1
                continue
            paid_until = _from_db(row.get("subscription_until")) if row else None
            legacy_until = legacy_paid_until.get(telegram_id)
            if any(value is not None and value > current for value in (paid_until, legacy_until)):
                stats["skipped_paid"] = int(stats["skipped_paid"]) + 1
                continue

            if row is None:
                old_started, old_until = historical[telegram_id]
                connection.execute(
                    """
                    INSERT INTO subscriptions (
                        telegram_id, trial_started_at, trial_until,
                        subscription_until, blocked, created_at, updated_at
                    ) VALUES (?, ?, ?, NULL, 0, ?, ?)
                    """,
                    (
                        telegram_id,
                        old_started,
                        old_until,
                        current_text,
                        current_text,
                    ),
                )
            reset_ids.append(telegram_id)

        for telegram_id in reset_ids:
            connection.execute(
                """
                UPDATE subscriptions
                SET trial_started_at = ?, trial_until = ?, updated_at = ?
                WHERE telegram_id = ?
                """,
                (current_text, trial_until_text, current_text, telegram_id),
            )
            connection.execute(
                """
                INSERT INTO trial_redemptions (telegram_id, started_at, trial_until)
                VALUES (?, ?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    started_at = excluded.started_at,
                    trial_until = excluded.trial_until
                """,
                (telegram_id, current_text, trial_until_text),
            )
            connection.execute(
                """
                INSERT INTO trial_notice_state (telegram_id, updated_at)
                VALUES (?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    connected_notice_sent_at = NULL,
                    day_before_notice_sent_at = NULL,
                    expired_notice_sent_at = NULL,
                    updated_at = excluded.updated_at
                """,
                (telegram_id, current_text),
            )

        connection.execute(
            """
            INSERT INTO full_trial_migrations (migration_key, applied_at)
            VALUES (?, ?)
            """,
            (migration_key, current_text),
        )
        connection.commit()
        stats["applied"] = True
        stats["reset"] = len(reset_ids)
        return stats
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()
