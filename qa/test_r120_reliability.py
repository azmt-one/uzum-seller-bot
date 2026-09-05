from __future__ import annotations

import ast
import asyncio
import sqlite3
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path

from app.cache_limits import prune_mapping
from app.delivery_reliability import (
    ensure_outbox_event,
    recover_stale_fbo_checks,
    recover_stale_subscription_claims,
)
from app.fbo_acceptance import (
    format_invoice_line,
    format_invoice_product_line,
    invoice_product_totals,
)
from uzum_reviews import collect_review_pages


ROOT = Path(__file__).resolve().parents[1]


class SqliteFixture(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory(prefix="sellerpro-r120-")
        self.path = Path(self.temporary.name) / "test.db"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path, timeout=10)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA busy_timeout=10000")
        return connection


class DurableDeliveryTests(SqliteFixture):
    def test_parallel_enqueue_has_one_durable_row(self) -> None:
        with self.connect() as connection:
            connection.execute(
                """
                CREATE TABLE notification_outbox (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    event_type TEXT NOT NULL,
                    telegram_id INTEGER NOT NULL,
                    shop_id INTEGER NOT NULL,
                    event_key TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    status TEXT NOT NULL,
                    UNIQUE (event_type, telegram_id, shop_id, event_key)
                )
                """
            )

        def enqueue(
            event_type: str,
            telegram_id: int,
            shop_id: int,
            event_key: str,
            payload: dict[str, object],
        ) -> bool:
            with self.connect() as connection:
                cursor = connection.execute(
                    """
                    INSERT OR IGNORE INTO notification_outbox (
                        event_type, telegram_id, shop_id, event_key,
                        payload_json, status
                    ) VALUES (?, ?, ?, ?, '{}', 'pending')
                    """,
                    (event_type, telegram_id, shop_id, event_key),
                )
                connection.commit()
            return bool(cursor.rowcount)

        def queue_once(_: int) -> bool:
            return ensure_outbox_event(
                enqueue,
                self.connect,
                event_type="review_notification",
                telegram_id=501,
                shop_id=77,
                event_key="review:abc",
                payload={"record_id": 9},
            )

        with ThreadPoolExecutor(max_workers=8) as executor:
            results = list(executor.map(queue_once, range(20)))

        self.assertTrue(all(results))
        with self.connect() as connection:
            count = connection.execute(
                "SELECT COUNT(*) FROM notification_outbox"
            ).fetchone()[0]
        self.assertEqual(count, 1)

    def test_stale_subscription_claim_is_released(self) -> None:
        now = datetime(2026, 8, 24, 10, 0, tzinfo=timezone.utc)
        with self.connect() as connection:
            connection.execute(
                """
                CREATE TABLE subscription_reminder_queue (
                    id INTEGER PRIMARY KEY,
                    status TEXT NOT NULL,
                    reviewed_by INTEGER,
                    reviewed_at TEXT,
                    updated_at TEXT NOT NULL,
                    last_error TEXT
                )
                """
            )
            connection.executemany(
                """
                INSERT INTO subscription_reminder_queue
                    (id, status, updated_at)
                VALUES (?, 'sending', ?)
                """,
                [
                    (1, (now - timedelta(minutes=20)).isoformat(timespec="seconds")),
                    (2, (now - timedelta(minutes=2)).isoformat(timespec="seconds")),
                ],
            )
            connection.commit()

        changed = recover_stale_subscription_claims(
            self.connect,
            now=now,
            lease_seconds=900,
        )

        self.assertEqual(changed, 1)
        with self.connect() as connection:
            rows = connection.execute(
                "SELECT id, status, last_error FROM subscription_reminder_queue ORDER BY id"
            ).fetchall()
        self.assertEqual(tuple(rows[0]), (1, "pending", "stale_sending_recovered"))
        self.assertEqual(tuple(rows[1]), (2, "sending", None))

    def test_stale_fbo_check_is_released_without_touching_fresh_claim(self) -> None:
        now = datetime(2026, 8, 24, 10, 0, tzinfo=timezone.utc)
        with self.connect() as connection:
            connection.execute(
                """
                CREATE TABLE fbo_slot_requests (
                    id INTEGER PRIMARY KEY,
                    status TEXT NOT NULL,
                    next_check_at TEXT,
                    updated_at TEXT NOT NULL,
                    last_error TEXT
                )
                """
            )
            connection.executemany(
                "INSERT INTO fbo_slot_requests VALUES (?, 'checking', NULL, ?, NULL)",
                [
                    (1, (now - timedelta(minutes=10)).isoformat(timespec="seconds")),
                    (2, (now - timedelta(minutes=1)).isoformat(timespec="seconds")),
                ],
            )
            connection.commit()
            connection.execute("BEGIN IMMEDIATE")
            changed = recover_stale_fbo_checks(
                connection,
                now=now,
                lease_seconds=300,
            )
            connection.commit()

        self.assertEqual(changed, 1)
        with self.connect() as connection:
            rows = connection.execute(
                "SELECT id, status, last_error FROM fbo_slot_requests ORDER BY id"
            ).fetchall()
        self.assertEqual(tuple(rows[0]), (1, "searching", "stale_check_recovered"))
        self.assertEqual(tuple(rows[1]), (2, "checking", None))


class AccuracyTests(unittest.TestCase):
    def test_process_cache_is_bounded_without_dropping_kept_entry(self) -> None:
        values = {index: str(index) for index in range(6)}
        prune_mapping(values, 4, keep=0)
        self.assertLess(len(values), 4)
        self.assertIn(0, values)

    def test_missing_invoice_quantity_is_not_rendered_as_zero(self) -> None:
        item = {
            "skuId": 7,
            "productTitle": "Demo",
            "quantityToStock": 10,
        }

        line = format_invoice_product_line(item, 1, lang="ru")
        totals = invoice_product_totals([item])
        header = format_invoice_line(
            {"id": 11, "totalToStock": 10},
            1,
            lang="ru",
        )

        self.assertIn("Принято: <b>нет данных</b>", line)
        self.assertNotIn("Расхождение", line)
        self.assertIn("Принято: <b>нет данных</b>", header)
        self.assertIsNone(totals["accepted"])
        self.assertIsNone(totals["difference"])
        self.assertIsNone(totals["purchase"])
        self.assertTrue(totals["has_missing"])

    def test_complete_invoice_values_still_calculate_exactly(self) -> None:
        totals = invoice_product_totals(
            [
                {
                    "quantityToStock": 10,
                    "quantityAccepted": 8,
                    "purchasePrice": 25_000,
                }
            ]
        )
        self.assertEqual(totals["planned"], 10)
        self.assertEqual(totals["accepted"], 8)
        self.assertEqual(totals["difference"], 2)
        self.assertEqual(totals["purchase"], 250_000)
        self.assertFalse(totals["has_missing"])


class ReviewPaginationTests(unittest.IsolatedAsyncioTestCase):
    async def test_all_pages_are_loaded_and_deduplicated(self) -> None:
        calls: list[int] = []

        async def fetch(page: int, size: int):
            calls.append(page)
            if page == 0:
                return ([{"reviewId": str(index)} for index in range(size)], "p0", None, "7")
            return ([{"reviewId": "49"}, {"reviewId": "50"}], "p1", None, "7")

        rows, path, error, seller_id = await collect_review_pages(
            fetch,
            page_size=50,
            max_pages=5,
        )

        self.assertIsNone(error)
        self.assertEqual(len(rows), 51)
        self.assertEqual(calls, [0, 1])
        self.assertEqual(path, "p1")
        self.assertEqual(seller_id, "7")

    async def test_page_limit_preserves_rows_with_incomplete_scope(self) -> None:
        async def fetch(page: int, size: int):
            return ([{"reviewId": f"{page}-{index}"} for index in range(size)], "p", None, "7")

        rows, _, error, _ = await collect_review_pages(
            fetch,
            page_size=2,
            max_pages=2,
        )

        self.assertEqual(
            [row["reviewId"] for row in rows],
            ["0-0", "0-1", "1-0", "1-1"],
        )
        self.assertEqual(error, "review_pagination_incomplete")

    async def test_repeated_page_preserves_current_window(self) -> None:
        async def fetch(page: int, size: int):
            del page
            return (
                [{"reviewId": str(index)} for index in range(size)],
                "reviews",
                None,
                "7",
            )

        rows, _, error, _ = await collect_review_pages(
            fetch,
            page_size=2,
            max_pages=5,
        )

        self.assertEqual([row["reviewId"] for row in rows], ["0", "1"])
        self.assertEqual(error, "review_pagination_stalled")

    async def test_later_page_error_preserves_prior_rows(self) -> None:
        async def fetch(page: int, size: int):
            if page == 0:
                return (
                    [{"reviewId": str(index)} for index in range(size)],
                    "p0",
                    None,
                    "7",
                )
            return ([], "p1", "cabinet_503", "7")

        rows, path, error, _ = await collect_review_pages(
            fetch,
            page_size=2,
            max_pages=5,
        )

        self.assertEqual([row["reviewId"] for row in rows], ["0", "1"])
        self.assertEqual(path, "p1")
        self.assertEqual(error, "review_pagination_transient")

    async def test_later_page_rate_limit_keeps_loaded_reviews(self) -> None:
        async def fetch(page: int, size: int):
            if page == 0:
                return (
                    [{"reviewId": str(index)} for index in range(size)],
                    "p0",
                    None,
                    "7",
                )
            return (
                [],
                "p1",
                "Uzum cabinet error 429: Too Many Requests",
                "7",
            )

        rows, path, error, _ = await collect_review_pages(
            fetch,
            page_size=2,
            max_pages=5,
        )

        self.assertEqual([row["reviewId"] for row in rows], ["0", "1"])
        self.assertEqual(path, "p1")
        self.assertEqual(error, "review_pagination_rate_limited")


class MainIntegrationSourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.source = (ROOT / "main.py").read_text(encoding="utf-8")
        cls.tree = ast.parse(cls.source)

    def function(self, name: str) -> ast.AsyncFunctionDef | ast.FunctionDef:
        for node in self.tree.body:
            if isinstance(node, (ast.AsyncFunctionDef, ast.FunctionDef)) and node.name == name:
                return node
        self.fail(f"Missing function: {name}")

    def segment(self, name: str) -> str:
        return ast.get_source_segment(self.source, self.function(name)) or ""

    def test_direct_notification_paths_use_durable_outbox(self) -> None:
        self.assertIn("scheduled_report", self.segment("daily_report_loop"))
        self.assertIn("trial_notice", self.segment("trial_lifecycle_once"))
        self.assertIn("review_notification", self.segment("check_new_reviews_once"))
        self.assertIn("subscription_admin_digest", self.segment("subscription_reminder_loop"))
        self.assertIn("broadcast_completion", self.segment("_process_broadcast_campaign"))

    def test_outbox_failure_does_not_break_the_claimed_batch(self) -> None:
        node = self.function("_deliver_pending_notifications")
        self.assertFalse(any(isinstance(item, ast.Break) for item in ast.walk(node)))
        self.assertIn("status IN ('pending', 'processing')", self.source)

    def test_worker_failures_are_isolated_by_fbo_row_and_review_shop(self) -> None:
        fbo = self.segment("check_fbo_slot_requests_once")
        reviews = self.segment("reviews_watch_loop")
        self.assertIn("_handle_fbo_search_error", fbo)
        self.assertIn("for group in connected_watch_groups()", reviews)
        self.assertIn("await check_new_reviews_once([group])", reviews)
        self.assertIn(
            "not REVIEW_NOTIFICATIONS and not REVIEW_AUTO_REPLY_ENABLED",
            reviews,
        )

    def test_review_partial_window_is_not_claimed_as_complete(self) -> None:
        loader = self.segment("_load_and_store_reviews")
        menu = (ROOT / "app/review_menu.py").read_text(encoding="utf-8")
        self.assertIn("render_reviews_menu(", self.segment("_render_reviews_menu"))
        watcher = self.segment("check_new_reviews_once")
        check = self.segment("reviews_check")

        self.assertIn("review_partial_window_available(items, error)", loader)
        self.assertIn("return records, error", loader)
        self.assertIn("review_menu_summary_text(", menu)
        self.assertIn("if error and not partial_window", watcher)
        self.assertIn("complete=%s", watcher)
        self.assertIn("partial_window", check)


if __name__ == "__main__":
    unittest.main()
