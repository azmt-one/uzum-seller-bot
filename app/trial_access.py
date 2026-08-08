from __future__ import annotations

import sqlite3
from collections.abc import Callable, Iterable
from datetime import datetime, timedelta, timezone
from typing import Any


FULL_TRIAL_RESET_KEY = "full_trial_reset_20260808_v1"


def _utc_now() -> datetime:
    return datetime.now(timezone.utc)


def _to_db(value: datetime) -> str:
    return value.astimezone(timezone.utc).isoformat(timespec="seconds")


def _from_db(value: Any) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def _row_dict(row: Any, columns: tuple[str, ...]) -> dict[str, Any]:
    if hasattr(row, "keys"):
        return {str(key): row[key] for key in row.keys()}
    return dict(zip(columns, row, strict=False))


def reset_legacy_trials_once(
    connect: Callable[[], sqlite3.Connection],
    *,
    trial_days: int = 3,
    excluded_telegram_ids: Iterable[int] = (),
    now: datetime | None = None,
    migration_key: str = FULL_TRIAL_RESET_KEY,
) -> dict[str, int | bool]:
    """Restart historical demo periods once without touching paid/admin blocks.

    Only users who already have trial history are eligible. Active paid users,
    manually blocked users and explicitly excluded staff/admin IDs are skipped.
    A durable marker makes the reset idempotent across process restarts.
    """

    current = now or _utc_now()
    if current.tzinfo is None:
        current = current.replace(tzinfo=timezone.utc)
    current = current.astimezone(timezone.utc)
    days = max(1, int(trial_days))
    started_text = _to_db(current)
    until_text = _to_db(current + timedelta(days=days))
    excluded = {int(value) for value in excluded_telegram_ids}

    summary: dict[str, int | bool] = {
        "applied": False,
        "reset": 0,
        "skipped_paid": 0,
        "skipped_blocked": 0,
        "skipped_admin": 0,
    }

    with connect() as connection:
        connection.execute("BEGIN IMMEDIATE")
        try:
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS trial_policy_migrations (
                    migration_key TEXT PRIMARY KEY,
                    applied_at TEXT NOT NULL
                )
                """
            )
            already_applied = connection.execute(
                "SELECT 1 FROM trial_policy_migrations WHERE migration_key = ?",
                (str(migration_key),),
            ).fetchone()
            if already_applied:
                connection.commit()
                return summary

            required_tables = {
                "subscriptions",
                "trial_redemptions",
                "trial_notice_state",
            }
            existing_tables = {
                str(row[0])
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type = 'table'"
                ).fetchall()
            }
            missing = required_tables - existing_tables
            if missing:
                raise RuntimeError(
                    "Trial reset requires initialized subscription tables: "
                    + ", ".join(sorted(missing))
                )

            columns = (
                "telegram_id",
                "trial_started_at",
                "trial_until",
                "subscription_until",
                "blocked",
            )
            rows = connection.execute(
                """
                SELECT telegram_id, trial_started_at, trial_until,
                       subscription_until, blocked
                FROM subscriptions
                WHERE trial_started_at IS NOT NULL
                   OR trial_until IS NOT NULL
                ORDER BY telegram_id
                """
            ).fetchall()

            for raw_row in rows:
                row = _row_dict(raw_row, columns)
                telegram_id = int(row["telegram_id"])
                if telegram_id in excluded:
                    summary["skipped_admin"] = int(summary["skipped_admin"]) + 1
                    continue
                if int(row.get("blocked") or 0) == 1:
                    summary["skipped_blocked"] = int(summary["skipped_blocked"]) + 1
                    continue
                paid_until = _from_db(row.get("subscription_until"))
                if paid_until is not None and paid_until > current:
                    summary["skipped_paid"] = int(summary["skipped_paid"]) + 1
                    continue

                connection.execute(
                    """
                    UPDATE subscriptions
                    SET trial_started_at = ?, trial_until = ?, updated_at = ?
                    WHERE telegram_id = ?
                    """,
                    (started_text, until_text, started_text, telegram_id),
                )
                connection.execute(
                    """
                    INSERT INTO trial_redemptions
                        (telegram_id, started_at, trial_until)
                    VALUES (?, ?, ?)
                    ON CONFLICT(telegram_id) DO UPDATE SET
                        started_at = excluded.started_at,
                        trial_until = excluded.trial_until
                    """,
                    (telegram_id, started_text, until_text),
                )
                connection.execute(
                    """
                    INSERT INTO trial_notice_state (
                        telegram_id,
                        day_before_notice_sent_at,
                        expired_notice_sent_at,
                        updated_at
                    ) VALUES (?, NULL, NULL, ?)
                    ON CONFLICT(telegram_id) DO UPDATE SET
                        day_before_notice_sent_at = NULL,
                        expired_notice_sent_at = NULL,
                        updated_at = excluded.updated_at
                    """,
                    (telegram_id, started_text),
                )
                summary["reset"] = int(summary["reset"]) + 1

            connection.execute(
                """
                INSERT INTO trial_policy_migrations (migration_key, applied_at)
                VALUES (?, ?)
                """,
                (str(migration_key), started_text),
            )
            connection.commit()
            summary["applied"] = True
            return summary
        except Exception:
            connection.rollback()
            raise
