from __future__ import annotations

import sqlite3
from datetime import datetime, timedelta
from typing import Any, Callable

MIGRATION_KEY = "full_trial_reset_2026_08_08"
TRIAL_RESET_DAYS = 3


def apply_full_trial_reset_once(
    db: Any,
    utc_now: Callable[[], datetime],
    dt_to_db: Callable[[datetime | None], str | None],
    dt_from_db: Callable[[Any], datetime | None],
    is_admin: Callable[[int], bool],
) -> int:
    """Give historical demo users one fresh full 3-day trial exactly once.

    The durable marker makes repeated BotHost/process restarts harmless.
    Active paid subscriptions and administrators are never modified.
    """
    now = utc_now()
    now_text = dt_to_db(now) or ""
    trial_until_text = dt_to_db(now + timedelta(days=TRIAL_RESET_DAYS)) or ""

    conn = db.connect()
    try:
        conn.execute("BEGIN IMMEDIATE")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS trial_upgrade_migrations (
                key TEXT PRIMARY KEY,
                applied_at TEXT NOT NULL
            )
            """
        )
        if conn.execute(
            "SELECT 1 FROM trial_upgrade_migrations WHERE key = ?",
            (MIGRATION_KEY,),
        ).fetchone():
            conn.commit()
            return 0

        # Dedicated subscription tables are initialized by the normal database
        # startup migrations before async main() is entered. Fail closed if a
        # deployment violates that invariant rather than partially resetting.
        required_tables = {
            "users",
            "subscriptions",
            "trial_redemptions",
            "trial_notice_state",
        }
        existing_tables = {
            str(row[0])
            for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table'"
            ).fetchall()
        }
        missing = sorted(required_tables - existing_tables)
        if missing:
            raise RuntimeError(
                "Trial reset requires initialized tables: " + ", ".join(missing)
            )

        # Build a durable set of every account that has ever redeemed a demo.
        # Some older installations recorded that history only in users, while
        # newer releases also maintain trial_redemptions. Existing subscription
        # rows may legitimately have NULL trial fields (for example after an
        # old migration), so INSERT OR IGNORE alone is not sufficient.
        historical: dict[int, tuple[str, str]] = {}
        try:
            legacy_rows = conn.execute(
                """
                SELECT telegram_id, trial_started_at, trial_until, trial_used
                FROM users
                WHERE trial_started_at IS NOT NULL
                   OR trial_until IS NOT NULL
                   OR COALESCE(trial_used, 0) = 1
                """
            ).fetchall()
        except sqlite3.OperationalError:
            legacy_rows = []

        for legacy in legacy_rows:
            telegram_id = int(legacy["telegram_id"])
            historical[telegram_id] = (
                str(legacy["trial_started_at"] or now_text),
                str(legacy["trial_until"] or now_text),
            )

        redemption_rows = conn.execute(
            "SELECT telegram_id, started_at, trial_until FROM trial_redemptions"
        ).fetchall()
        for redemption in redemption_rows:
            telegram_id = int(redemption["telegram_id"])
            historical.setdefault(
                telegram_id,
                (
                    str(redemption["started_at"] or now_text),
                    str(redemption["trial_until"] or now_text),
                ),
            )

        for telegram_id, (started_at, old_trial_until) in historical.items():
            conn.execute(
                """
                INSERT OR IGNORE INTO subscriptions (
                    telegram_id, trial_started_at, trial_until,
                    subscription_until, blocked, created_at, updated_at
                ) VALUES (?, ?, ?, NULL, 0, ?, ?)
                """,
                (
                    telegram_id,
                    started_at,
                    old_trial_until,
                    now_text,
                    now_text,
                ),
            )

        # EXISTS avoids SQLite parameter-count limits even when thousands of
        # historical demo accounts are present.
        rows = conn.execute(
            """
            SELECT s.telegram_id, s.trial_started_at, s.trial_until,
                   s.subscription_until
            FROM subscriptions AS s
            WHERE s.trial_started_at IS NOT NULL
               OR s.trial_until IS NOT NULL
               OR EXISTS (
                    SELECT 1
                    FROM users AS u
                    WHERE u.telegram_id = s.telegram_id
                      AND (
                           u.trial_started_at IS NOT NULL
                           OR u.trial_until IS NOT NULL
                           OR COALESCE(u.trial_used, 0) = 1
                      )
               )
               OR EXISTS (
                    SELECT 1
                    FROM trial_redemptions AS r
                    WHERE r.telegram_id = s.telegram_id
               )
            """
        ).fetchall()

        reset_ids: list[int] = []
        for raw in rows:
            row = dict(raw)
            telegram_id = int(row["telegram_id"])
            paid_until = dt_from_db(row.get("subscription_until"))
            if paid_until is not None and paid_until > now:
                continue
            if is_admin(telegram_id):
                continue
            reset_ids.append(telegram_id)

        for telegram_id in reset_ids:
            conn.execute(
                """
                UPDATE subscriptions
                SET trial_started_at = ?, trial_until = ?, blocked = 0, updated_at = ?
                WHERE telegram_id = ?
                """,
                (now_text, trial_until_text, now_text, telegram_id),
            )
            conn.execute(
                """
                INSERT INTO trial_redemptions (telegram_id, started_at, trial_until)
                VALUES (?, ?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    started_at = excluded.started_at,
                    trial_until = excluded.trial_until
                """,
                (telegram_id, now_text, trial_until_text),
            )
            conn.execute(
                """
                INSERT INTO trial_notice_state (telegram_id, updated_at)
                VALUES (?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    connected_notice_sent_at = NULL,
                    day_before_notice_sent_at = NULL,
                    expired_notice_sent_at = NULL,
                    updated_at = excluded.updated_at
                """,
                (telegram_id, now_text),
            )
            try:
                conn.execute(
                    """
                    UPDATE users
                    SET trial_started_at = ?, trial_until = ?, trial_used = 1,
                        updated_at = ?
                    WHERE telegram_id = ?
                    """,
                    (now_text, trial_until_text, now_text, telegram_id),
                )
            except sqlite3.OperationalError:
                # Legacy installations can lack old compatibility columns.
                pass

        conn.execute(
            "INSERT INTO trial_upgrade_migrations (key, applied_at) VALUES (?, ?)",
            (MIGRATION_KEY, now_text),
        )
        conn.commit()
        return len(reset_ids)
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
