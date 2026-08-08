from __future__ import annotations

import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path

from app.trial_access import reset_legacy_trials_once


ROOT = Path(__file__).resolve().parents[1]
MAIN_SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")


def _iso(value: datetime) -> str:
    return value.astimezone(timezone.utc).isoformat(timespec="seconds")


def _source_block(start: str, end: str) -> str:
    left = MAIN_SOURCE.index(start)
    right = MAIN_SOURCE.index(end, left)
    return MAIN_SOURCE[left:right]


class TrialResetTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.db_path = str(Path(self.temp.name) / "trial.db")
        with self.connect() as connection:
            connection.executescript(
                """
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
        created = datetime(2026, 7, 1, tzinfo=timezone.utc)
        trial_started = created if trial_until is not None else None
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
                    _iso(trial_started) if trial_started else None,
                    _iso(trial_until) if trial_until else None,
                    _iso(subscription_until) if subscription_until else None,
                    int(blocked),
                    _iso(created),
                    _iso(created),
                ),
            )
            if trial_until is not None:
                connection.execute(
                    """
                    INSERT INTO trial_redemptions
                        (telegram_id, started_at, trial_until)
                    VALUES (?, ?, ?)
                    """,
                    (telegram_id, _iso(created), _iso(trial_until)),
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
                        _iso(created),
                        _iso(created),
                        _iso(created),
                        _iso(created),
                    ),
                )
            connection.commit()

    def row(self, telegram_id: int) -> sqlite3.Row:
        with self.connect() as connection:
            row = connection.execute(
                "SELECT * FROM subscriptions WHERE telegram_id = ?",
                (telegram_id,),
            ).fetchone()
        assert row is not None
        return row

    def test_old_active_and_expired_trials_restart_for_exactly_three_days(self) -> None:
        now = datetime(2026, 8, 8, 15, 0, tzinfo=timezone.utc)
        self.add_subscription(1, trial_until=now - timedelta(days=2))
        self.add_subscription(2, trial_until=now + timedelta(hours=5))

        result = reset_legacy_trials_once(self.connect, trial_days=3, now=now)

        self.assertTrue(result["applied"])
        self.assertEqual(result["reset"], 2)
        expected_until = _iso(now + timedelta(days=3))
        for telegram_id in (1, 2):
            row = self.row(telegram_id)
            self.assertEqual(row["trial_started_at"], _iso(now))
            self.assertEqual(row["trial_until"], expected_until)
            with self.connect() as connection:
                redemption = connection.execute(
                    "SELECT started_at, trial_until FROM trial_redemptions WHERE telegram_id = ?",
                    (telegram_id,),
                ).fetchone()
                notice = connection.execute(
                    """
                    SELECT connected_notice_sent_at, day_before_notice_sent_at,
                           expired_notice_sent_at
                    FROM trial_notice_state WHERE telegram_id = ?
                    """,
                    (telegram_id,),
                ).fetchone()
            self.assertEqual(redemption["started_at"], _iso(now))
            self.assertEqual(redemption["trial_until"], expected_until)
            self.assertIsNotNone(notice["connected_notice_sent_at"])
            self.assertIsNone(notice["day_before_notice_sent_at"])
            self.assertIsNone(notice["expired_notice_sent_at"])

    def test_paid_blocked_admin_and_pending_users_are_not_reset(self) -> None:
        now = datetime(2026, 8, 8, 15, 0, tzinfo=timezone.utc)
        old_end = now - timedelta(days=5)
        self.add_subscription(
            10,
            trial_until=old_end,
            subscription_until=now + timedelta(days=30),
        )
        self.add_subscription(11, trial_until=old_end, blocked=True)
        self.add_subscription(12, trial_until=old_end)
        self.add_subscription(13, trial_until=None)

        result = reset_legacy_trials_once(
            self.connect,
            trial_days=3,
            excluded_telegram_ids={12},
            now=now,
        )

        self.assertEqual(result["reset"], 0)
        self.assertEqual(result["skipped_paid"], 1)
        self.assertEqual(result["skipped_blocked"], 1)
        self.assertEqual(result["skipped_admin"], 1)
        self.assertEqual(self.row(10)["trial_until"], _iso(old_end))
        self.assertEqual(self.row(11)["trial_until"], _iso(old_end))
        self.assertEqual(self.row(12)["trial_until"], _iso(old_end))
        self.assertIsNone(self.row(13)["trial_until"])

    def test_reset_is_durable_and_runs_only_once(self) -> None:
        now = datetime(2026, 8, 8, 15, 0, tzinfo=timezone.utc)
        self.add_subscription(20, trial_until=now - timedelta(days=1))
        first = reset_legacy_trials_once(self.connect, trial_days=3, now=now)
        first_until = self.row(20)["trial_until"]

        second = reset_legacy_trials_once(
            self.connect,
            trial_days=3,
            now=now + timedelta(days=1),
        )

        self.assertTrue(first["applied"])
        self.assertFalse(second["applied"])
        self.assertEqual(second["reset"], 0)
        self.assertEqual(self.row(20)["trial_until"], first_until)


class FullTrialSourceTests(unittest.TestCase):
    def test_trial_is_full_product_access(self) -> None:
        feature_block = _source_block(
            "def feature_access_allowed(",
            "def demo_remaining_text(",
        )
        self.assertIn('{"admin", "paid", "trial"}', feature_block)
        self.assertNotIn("TRIAL_ALLOWED_FEATURES", feature_block)

        premium_block = _source_block(
            "async def require_premium_subscription(",
            "def admin_only(",
        )
        self.assertIn('{"admin", "paid", "trial"}', premium_block)
        self.assertNotIn("send_trial_premium_locked", premium_block)

    def test_trial_uses_regular_full_menus(self) -> None:
        main_menu = _source_block("def main_menu_for_user(", "def sales_menu_for_user(")
        sales_menu = _source_block("def sales_menu_for_user(", "def today_menu_for_user(")
        settings_menu = _source_block("def settings_menu_for_user(", "def finance_menu_for_user(")
        self.assertNotIn("TRIAL_MAIN_MENU", main_menu)
        self.assertNotIn("TRIAL_SALES_MENU", sales_menu)
        self.assertNotIn("TRIAL_SETTINGS_MENU", settings_menu)

    def test_trial_middleware_does_not_intercept_full_access(self) -> None:
        middleware = _source_block(
            "class TrialFeatureMiddleware(BaseMiddleware):",
            "class UserConcurrencyMiddleware(BaseMiddleware):",
        )
        self.assertIn('{"admin", "paid", "trial"}', middleware)

    def test_full_trial_reset_runs_after_subscription_tables_are_initialized(self) -> None:
        self.assertIn("reset_legacy_trials_once(", MAIN_SOURCE)
        self.assertIn("excluded_telegram_ids=all_admin_ids()", MAIN_SOURCE)
        init_pos = MAIN_SOURCE.index("init_subscription_tables()")
        reset_pos = MAIN_SOURCE.rindex("reset_legacy_trials_once(")
        self.assertLess(init_pos, reset_pos)

    def test_web_bridge_validates_http_scheme_before_urlopen(self) -> None:
        left = MAIN_SOURCE.index("def _web_sync_request(")
        block = MAIN_SOURCE[left:left + 2500]
        self.assertIn('scheme not in {"http", "https"}', block)
        self.assertIn("hostname", block)
        self.assertLess(block.index("scheme not in"), block.index("urlopen"))

    def test_trial_copy_no_longer_describes_restricted_access(self) -> None:
        banner = _source_block("def demo_status_banner(", "_TRIAL_NOTICE_COLUMNS =")
        self.assertNotIn("с ограничениями", banner)
        self.assertNotIn("Cheklangan", banner)
        self.assertIn("все возможности Seller Pro", banner)
        self.assertNotIn(
            "Остальные возможности открываются в полной подписке.",
            MAIN_SOURCE,
        )
        self.assertNotIn("Ограниченное бесплатное демо", MAIN_SOURCE)


if __name__ == "__main__":
    unittest.main()
