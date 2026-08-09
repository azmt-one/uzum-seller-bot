from __future__ import annotations

import ast
import sqlite3
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "qa" / "stubs"))

from app.billing import (  # noqa: E402
    extend_subscription_atomic,
    record_manual_payment_atomic,
)
from app.release_r34 import fbs_order_watch_scopes_initialized  # noqa: E402
from app.security import redact_sensitive  # noqa: E402
from uzum_cabinet import CabinetApiError  # noqa: E402
from uzum_client import UzumApiError, _sanitize_error_body  # noqa: E402


class AuditFixTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.database_path = Path(self.temporary.name) / "audit.db"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.database_path, timeout=10)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA busy_timeout=10000")
        return connection

    def init_billing_schema(self) -> None:
        with self.connect() as connection:
            connection.executescript(
                """
                CREATE TABLE subscriptions (
                    telegram_id INTEGER PRIMARY KEY,
                    trial_until TEXT,
                    subscription_until TEXT,
                    blocked INTEGER NOT NULL DEFAULT 0,
                    updated_at TEXT NOT NULL
                );
                CREATE TABLE payment_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    telegram_id INTEGER NOT NULL,
                    amount INTEGER NOT NULL,
                    days INTEGER NOT NULL,
                    admin_id INTEGER,
                    comment TEXT,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE subscription_reminder_queue (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    telegram_id INTEGER NOT NULL,
                    status TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                """
            )

    def test_secret_redaction_handles_mapping_and_header_formats(self) -> None:
        values = (
            "token=plain-secret",
            "{'token': 'plain-secret'}",
            '{"access_token":"plain-secret"}',
            "refresh_token: plain-secret",
            "Authorization: Bearer abcdefghijklmnop",
            "Authorization: Basic dXNlcjpwYXNzd29yZA==",
            'authorization=Digest username="admin", response="plain-secret"',
            "Proxy-Authorization: Bearer abcdefghijklmnop",
            "BOT_TOKEN='secret with spaces'",
            "api_key=plain-secret&next=1",
        )
        for value in values:
            with self.subTest(value=value):
                redacted = redact_sensitive(value)
                self.assertNotIn("plain-secret", redacted)
                self.assertNotIn("abcdefghijklmnop", redacted)
                self.assertNotIn("dXNlcjpwYXNzd29yZA==", redacted)
                self.assertIn("[redacted]", redacted)
                self.assertEqual(_sanitize_error_body(value), redacted)
        self.assertNotIn(
            "plain-secret",
            str(UzumApiError(401, "{'token': 'plain-secret'}")),
        )
        self.assertNotIn(
            "plain-secret",
            str(CabinetApiError(401, "token=plain-secret")),
        )

    def test_manual_payment_is_atomic_and_supersedes_reminders(self) -> None:
        self.init_billing_schema()
        now = datetime(2026, 8, 9, 10, 0, tzinfo=timezone.utc)
        trial_until = now + timedelta(days=1)
        with self.connect() as connection:
            connection.execute(
                "INSERT INTO subscriptions VALUES (?, ?, NULL, 1, ?)",
                (7001, trial_until.isoformat(), now.isoformat()),
            )
            connection.execute(
                "INSERT INTO subscription_reminder_queue "
                "(telegram_id, status, updated_at) VALUES (?, 'pending', ?)",
                (7001, now.isoformat()),
            )

        payment_id, new_until = record_manual_payment_atomic(
            self.connect,
            telegram_id=7001,
            amount=300_000,
            days=30,
            admin_id=9001,
            comment="manual receipt",
            now=now,
        )

        self.assertGreater(payment_id, 0)
        self.assertEqual(new_until, trial_until + timedelta(days=30))
        with self.connect() as connection:
            subscription = connection.execute(
                "SELECT * FROM subscriptions WHERE telegram_id = 7001"
            ).fetchone()
            payment = connection.execute(
                "SELECT * FROM payment_history WHERE id = ?", (payment_id,)
            ).fetchone()
            reminder = connection.execute(
                "SELECT * FROM subscription_reminder_queue WHERE telegram_id = 7001"
            ).fetchone()
        self.assertEqual(subscription["subscription_until"], new_until.isoformat())
        self.assertEqual(subscription["blocked"], 0)
        self.assertEqual(payment["amount"], 300_000)
        self.assertEqual(payment["days"], 30)
        self.assertEqual(reminder["status"], "superseded")

    def test_manual_payment_rolls_back_access_when_history_insert_fails(self) -> None:
        self.init_billing_schema()
        now = datetime(2026, 8, 9, 10, 0, tzinfo=timezone.utc)
        original_until = now + timedelta(days=5)
        with self.connect() as connection:
            connection.execute(
                "INSERT INTO subscriptions VALUES (?, NULL, ?, 0, ?)",
                (7002, original_until.isoformat(), now.isoformat()),
            )
            connection.execute(
                "INSERT INTO subscription_reminder_queue "
                "(telegram_id, status, updated_at) VALUES (?, 'pending', ?)",
                (7002, now.isoformat()),
            )
            connection.execute(
                """
                CREATE TRIGGER reject_payment
                BEFORE INSERT ON payment_history
                BEGIN
                    SELECT RAISE(ABORT, 'forced payment failure');
                END
                """
            )

        with self.assertRaises(sqlite3.IntegrityError):
            record_manual_payment_atomic(
                self.connect,
                telegram_id=7002,
                amount=300_000,
                days=30,
                admin_id=9001,
                now=now,
            )

        with self.connect() as connection:
            subscription = connection.execute(
                "SELECT * FROM subscriptions WHERE telegram_id = 7002"
            ).fetchone()
            payment_count = connection.execute(
                "SELECT COUNT(*) FROM payment_history"
            ).fetchone()[0]
            reminder_status = connection.execute(
                "SELECT status FROM subscription_reminder_queue "
                "WHERE telegram_id = 7002"
            ).fetchone()[0]
        self.assertEqual(subscription["subscription_until"], original_until.isoformat())
        self.assertEqual(payment_count, 0)
        self.assertEqual(reminder_status, "pending")

    def test_concurrent_extensions_do_not_lose_days(self) -> None:
        self.init_billing_schema()
        now = datetime(2026, 8, 9, 10, 0, tzinfo=timezone.utc)
        with self.connect() as connection:
            connection.execute(
                "INSERT INTO subscriptions VALUES (?, NULL, ?, 0, ?)",
                (7003, now.isoformat(), now.isoformat()),
            )

        with ThreadPoolExecutor(max_workers=4) as executor:
            futures = [
                executor.submit(
                    extend_subscription_atomic,
                    self.connect,
                    telegram_id=7003,
                    days=1,
                    now=now,
                )
                for _ in range(4)
            ]
            for future in futures:
                future.result(timeout=15)

        with self.connect() as connection:
            stored = connection.execute(
                "SELECT subscription_until FROM subscriptions "
                "WHERE telegram_id = 7003"
            ).fetchone()[0]
        self.assertEqual(
            datetime.fromisoformat(stored),
            now + timedelta(days=4),
        )

    def test_order_watch_status_uses_all_durable_shop_scopes(self) -> None:
        with self.connect() as connection:
            connection.execute(
                """
                CREATE TABLE fbs_order_watch_scopes (
                    telegram_id INTEGER NOT NULL,
                    shop_id INTEGER NOT NULL,
                    initialized INTEGER NOT NULL,
                    PRIMARY KEY (telegram_id, shop_id)
                )
                """
            )
            connection.executemany(
                "INSERT INTO fbs_order_watch_scopes VALUES (?, ?, ?)",
                [(8001, 11, 1), (8001, 12, 0)],
            )
        self.assertFalse(
            fbs_order_watch_scopes_initialized(
                self.connect,
                telegram_id=8001,
                shop_ids=[11, 12],
            )
        )
        with self.connect() as connection:
            connection.execute(
                "UPDATE fbs_order_watch_scopes SET initialized = 1"
            )
        self.assertTrue(
            fbs_order_watch_scopes_initialized(
                self.connect,
                telegram_id=8001,
                shop_ids=[11, 12, 12],
            )
        )

    def test_release_sources_include_audit_regressions(self) -> None:
        dockerfile = (ROOT / "Dockerfile").read_text(encoding="utf-8")
        main_source = (ROOT / "main.py").read_text(encoding="utf-8")
        smoke_source = (ROOT / "qa" / "import_smoke.py").read_text(
            encoding="utf-8"
        )
        reports_tree = ast.parse(
            (ROOT / "seller_reports.py").read_text(encoding="utf-8")
        )
        report_names = [
            node.name
            for node in reports_tree.body
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        ]
        self.assertIn("loss_history.py", dockerfile)
        self.assertNotIn('ENCRYPTION_KEY"] = "qa-only"', smoke_source)
        self.assertNotIn("_STOCK_WATCH_FETCH_LOCK", main_source)
        self.assertNotIn("_orders_watch_initialized_scopes", main_source)
        self.assertEqual(report_names.count("build_daily_finance_workbook"), 1)
        self.assertEqual(report_names.count("build_daily_finance_pdf"), 1)


if __name__ == "__main__":
    unittest.main()
