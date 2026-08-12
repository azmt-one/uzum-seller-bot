from __future__ import annotations

import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path

from app.trial_upgrade import reset_historical_trials_once


ROOT = Path(__file__).resolve().parents[1]
MAIN_SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")


def _iso(value: datetime) -> str:
    return value.astimezone(timezone.utc).isoformat(timespec="seconds")


def _source_block(start: str, end: str) -> str:
    left = MAIN_SOURCE.index(start)
    right = MAIN_SOURCE.index(end, left)
    return MAIN_SOURCE[left:right]


class UnpaidTrialResetTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.db_path = str(Path(self.temp.name) / "trial.db")
        with self.connect() as connection:
            connection.executescript(
                """
                CREATE TABLE users (
                    telegram_id INTEGER PRIMARY KEY,
                    trial_started_at TEXT,
                    trial_until TEXT,
                    trial_used INTEGER DEFAULT 0,
                    subscription_until TEXT,
                    updated_at TEXT
                );
                CREATE TABLE subscriptions (
                    telegram_id INTEGER PRIMARY KEY,
                    trial_started_at TEXT,
                    trial_until TEXT,
                    subscription_until TEXT,
                    blocked INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                CREATE TABLE trial_redemptions (
                    telegram_id INTEGER PRIMARY KEY,
                    started_at TEXT NOT NULL,
                    trial_until TEXT NOT NULL
                );
                CREATE TABLE trial_notice_state (
                    telegram_id INTEGER PRIMARY KEY,
                    connected_notice_sent_at TEXT,
                    day_before_notice_sent_at TEXT,
                    expired_notice_sent_at TEXT,
                    updated_at TEXT NOT NULL
                );
                """
            )

    def tearDown(self) -> None:
        self.temp.cleanup()

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.db_path)
        connection.row_factory = sqlite3.Row
        return connection

    def add_subscription(
        self,
        telegram_id: int,
        *,
        trial_until: datetime | None,
        subscription_until: datetime | None = None,
        blocked: bool = False,
    ) -> None:
        started = datetime(2026, 7, 1, tzinfo=timezone.utc)
        with self.connect() as connection:
            connection.execute(
                """
                INSERT INTO subscriptions (
                    telegram_id, trial_started_at, trial_until,
                    subscription_until, blocked, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    telegram_id,
                    _iso(started) if trial_until is not None else None,
                    _iso(trial_until) if trial_until is not None else None,
                    _iso(subscription_until) if subscription_until is not None else None,
                    int(blocked),
                    _iso(started),
                    _iso(started),
                ),
            )
            if trial_until is not None:
                connection.execute(
                    """
                    INSERT INTO trial_redemptions
                        (telegram_id, started_at, trial_until)
                    VALUES (?, ?, ?)
                    """,
                    (telegram_id, _iso(started), _iso(trial_until)),
                )
                connection.execute(
                    """
                    INSERT INTO trial_notice_state (
                        telegram_id, connected_notice_sent_at,
                        day_before_notice_sent_at, expired_notice_sent_at,
                        updated_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        telegram_id,
                        _iso(started),
                        _iso(started),
                        _iso(started),
                        _iso(started),
                    ),
                )
            connection.commit()

    def subscription(self, telegram_id: int) -> sqlite3.Row | None:
        with self.connect() as connection:
            return connection.execute(
                "SELECT * FROM subscriptions WHERE telegram_id = ?",
                (telegram_id,),
            ).fetchone()

    def test_active_and_expired_trials_restart_for_exactly_three_days(self) -> None:
        now = datetime(2026, 8, 9, 14, 0, tzinfo=timezone.utc)
        self.add_subscription(1, trial_until=now - timedelta(days=2))
        self.add_subscription(2, trial_until=now + timedelta(hours=5))

        result = reset_historical_trials_once(self.connect, now=now)

        self.assertTrue(result["applied"])
        self.assertEqual(result["reset"], 2)
        expected_until = _iso(now + timedelta(days=3))
        for telegram_id in (1, 2):
            row = self.subscription(telegram_id)
            assert row is not None
            self.assertEqual(row["trial_started_at"], _iso(now))
            self.assertEqual(row["trial_until"], expected_until)
            with self.connect() as connection:
                redemption = connection.execute(
                    "SELECT * FROM trial_redemptions WHERE telegram_id = ?",
                    (telegram_id,),
                ).fetchone()
                notice = connection.execute(
                    "SELECT * FROM trial_notice_state WHERE telegram_id = ?",
                    (telegram_id,),
                ).fetchone()
            assert redemption is not None and notice is not None
            self.assertEqual(redemption["started_at"], _iso(now))
            self.assertEqual(redemption["trial_until"], expected_until)
            self.assertIsNone(notice["connected_notice_sent_at"])
            self.assertIsNone(notice["day_before_notice_sent_at"])
            self.assertIsNone(notice["expired_notice_sent_at"])

    def test_paid_blocked_and_admin_users_are_untouched_but_pending_users_reset(self) -> None:
        now = datetime(2026, 8, 9, 14, 0, tzinfo=timezone.utc)
        old_end = now - timedelta(days=5)
        self.add_subscription(
            10,
            trial_until=old_end,
            subscription_until=now + timedelta(days=30),
        )
        self.add_subscription(11, trial_until=old_end, blocked=True)
        self.add_subscription(12, trial_until=old_end)
        self.add_subscription(13, trial_until=None)
        with self.connect() as connection:
            connection.execute(
                """
                INSERT INTO users (
                    telegram_id, trial_started_at, trial_until, trial_used,
                    subscription_until, updated_at
                ) VALUES (?, ?, ?, 1, ?, ?)
                """,
                (
                    14,
                    _iso(now - timedelta(days=10)),
                    _iso(old_end),
                    _iso(now + timedelta(days=20)),
                    _iso(now),
                ),
            )
            connection.execute(
                """
                INSERT INTO users (telegram_id, updated_at)
                VALUES (?, ?)
                """,
                (15, _iso(now)),
            )
            connection.commit()

        result = reset_historical_trials_once(
            self.connect,
            excluded_telegram_ids={12},
            now=now,
        )

        self.assertEqual(result["reset"], 2)
        self.assertEqual(result["skipped_paid"], 2)
        self.assertEqual(result["skipped_blocked"], 1)
        self.assertEqual(result["skipped_admin"], 1)
        for telegram_id in (10, 11, 12):
            row = self.subscription(telegram_id)
            assert row is not None
            self.assertEqual(row["trial_until"], _iso(old_end))
        pending = self.subscription(13)
        assert pending is not None
        self.assertEqual(pending["trial_started_at"], _iso(now))
        self.assertEqual(pending["trial_until"], _iso(now + timedelta(days=3)))
        self.assertIsNone(self.subscription(14))
        fresh_user = self.subscription(15)
        assert fresh_user is not None
        self.assertEqual(fresh_user["trial_started_at"], _iso(now))
        self.assertEqual(fresh_user["trial_until"], _iso(now + timedelta(days=3)))

    def test_legacy_users_and_redemption_only_users_are_recovered(self) -> None:
        now = datetime(2026, 8, 9, 14, 0, tzinfo=timezone.utc)
        old_start = now - timedelta(days=10)
        old_end = now - timedelta(days=7)
        with self.connect() as connection:
            connection.execute(
                """
                INSERT INTO users (
                    telegram_id, trial_started_at, trial_until,
                    trial_used, updated_at
                ) VALUES (?, ?, ?, 1, ?)
                """,
                (20, _iso(old_start), _iso(old_end), _iso(now)),
            )
            connection.execute(
                """
                INSERT INTO trial_redemptions
                    (telegram_id, started_at, trial_until)
                VALUES (?, ?, ?)
                """,
                (21, _iso(old_start), _iso(old_end)),
            )
            connection.commit()

        result = reset_historical_trials_once(self.connect, now=now)

        self.assertEqual(result["reset"], 2)
        for telegram_id in (20, 21):
            row = self.subscription(telegram_id)
            assert row is not None
            self.assertEqual(row["trial_started_at"], _iso(now))
            self.assertEqual(row["trial_until"], _iso(now + timedelta(days=3)))

    def test_reset_marker_is_durable_across_restarts(self) -> None:
        now = datetime(2026, 8, 9, 14, 0, tzinfo=timezone.utc)
        self.add_subscription(30, trial_until=now - timedelta(days=1))
        first = reset_historical_trials_once(self.connect, now=now)
        first_row = self.subscription(30)
        assert first_row is not None
        first_until = first_row["trial_until"]

        second = reset_historical_trials_once(
            self.connect,
            now=now + timedelta(days=1),
        )

        self.assertTrue(first["applied"])
        self.assertFalse(second["applied"])
        self.assertEqual(second["reset"], 0)
        second_row = self.subscription(30)
        assert second_row is not None
        self.assertEqual(second_row["trial_until"], first_until)

    def test_legacy_full_trial_marker_does_not_block_the_new_unpaid_reset(self) -> None:
        now = datetime(2026, 8, 9, 14, 0, tzinfo=timezone.utc)
        old_until = now - timedelta(days=1)
        self.add_subscription(40, trial_until=old_until)
        with self.connect() as connection:
            connection.executescript(
                """
                CREATE TABLE trial_policy_migrations (
                    migration_key TEXT PRIMARY KEY,
                    applied_at TEXT NOT NULL
                );
                INSERT INTO trial_policy_migrations (migration_key, applied_at)
                VALUES ('full_trial_reset_20260808_v1', '2026-08-08T10:00:00+00:00');
                """
            )

        result = reset_historical_trials_once(self.connect, now=now)

        self.assertTrue(result["applied"])
        self.assertEqual(result["reset"], 1)
        row = self.subscription(40)
        assert row is not None
        self.assertEqual(row["trial_until"], _iso(now + timedelta(days=3)))


class FullTrialSourceTests(unittest.TestCase):
    def test_active_trial_has_full_feature_entitlement(self) -> None:
        feature_block = _source_block(
            "def feature_access_allowed(",
            "def demo_remaining_text(",
        )
        self.assertIn("has_active_subscription", feature_block)
        self.assertNotIn("TRIAL_ALLOWED_FEATURES", MAIN_SOURCE)

        premium_block = _source_block(
            "async def require_premium_subscription(",
            "def admin_only(",
        )
        self.assertIn("has_active_subscription", premium_block)
        self.assertNotIn("send_trial_premium_locked", premium_block)

    def test_trial_uses_regular_full_menus(self) -> None:
        self.assertNotIn("TRIAL_MAIN_MENU", MAIN_SOURCE)
        self.assertNotIn("TRIAL_SALES_MENU", MAIN_SOURCE)
        self.assertNotIn("TRIAL_SETTINGS_MENU", MAIN_SOURCE)
        self.assertNotIn("TRIAL_ALLOWED_COMMANDS", MAIN_SOURCE)
        self.assertNotIn("TRIAL_ALLOWED_BUTTONS", MAIN_SOURCE)

    def test_middleware_passes_trial_before_restricted_routes(self) -> None:
        middleware = _source_block(
            "class TrialFeatureMiddleware(BaseMiddleware):",
            "_ACTIVE_USER_HANDLERS:",
        )
        self.assertIn('{"admin", "paid", "trial"}', middleware)
        self.assertLess(
            middleware.index('{"admin", "paid", "trial"}'),
            middleware.index("LIMITED_ALLOWED_CALLBACK_PREFIXES"),
        )

    def test_reports_callbacks_and_watchers_accept_active_trial(self) -> None:
        period_report = _source_block(
            "async def _send_premium_period_report(",
            "@dp.message(Command(\"today\"))",
        )
        self.assertNotIn('== "trial"', period_report)
        self.assertNotIn("core sales picture", period_report)
        fbo_access = _source_block(
            "def _fbo_seller_access_active(",
            "def _fbo_selected_slot(",
        )
        self.assertIn("has_paid_subscription", fbo_access)
        self.assertIn('subscription_access_level(telegram_id) == "trial"', fbo_access)
        self.assertIn(
            'premium = access_level in {"admin", "paid", "trial"}',
            MAIN_SOURCE,
        )

    def test_reset_runs_after_subscription_tables_are_initialized(self) -> None:
        init_position = MAIN_SOURCE.index("\ninit_subscription_tables()\n")
        reset_position = MAIN_SOURCE.index("_full_trial_reset_stats =")
        self.assertLess(init_position, reset_position)
        self.assertIn("excluded_telegram_ids=all_admin_ids()", MAIN_SOURCE)

    def test_copy_describes_full_time_limited_access(self) -> None:
        self.assertIn("Бесплатный полный доступ на 3 дня", MAIN_SOURCE)
        self.assertIn("все функции выбранного способа подключения", MAIN_SOURCE)
        self.assertNotIn("Ограниченное бесплатное демо", MAIN_SOURCE)
        self.assertNotIn("Открыты 3 базовые функции", MAIN_SOURCE)
        self.assertNotIn("Остальные возможности открываются", MAIN_SOURCE)
        self.assertIn(
            'PREMIUM_RELEASE_VERSION = "2026.08.12-premium-r53-historical-fbo-contracts"',
            MAIN_SOURCE,
        )


if __name__ == "__main__":
    unittest.main()
