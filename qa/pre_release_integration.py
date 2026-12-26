"""Real-dependency regression tests, isolated from the legacy QA stubs.

All identities are synthetic, all databases temporary, all network forbidden.
Run with PYTHONPATH=. python qa/pre_release_integration.py.
"""
from __future__ import annotations

import asyncio
import gc
import os
import socket
import sqlite3
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

TEMPORARY = tempfile.TemporaryDirectory(prefix="sellerpro-audit-integration-")
os.environ.update({
    "TELEGRAM_BOT_TOKEN": "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
    "ENCRYPTION_KEY": "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA=",
    "DB_PATH": str(Path(TEMPORARY.name) / "bot.db"),
    "OWNER_IDS": "700001",
    "FBO_BOOKING_LIVE_ENABLED": "0",
    "REVIEW_AUTO_REPLY_ENABLED": "0",
})


def no_network(*args, **kwargs):
    raise AssertionError("audit attempted a live network connection")


socket.socket.connect = no_network
socket.create_connection = no_network

import main
from app import healthcheck
from app.data_integrity import DataIntegrityError
from app.observability import persist_worker_state
from app.release_r34 import apply_release_migrations
from app.request_scheduler import PriorityRequestScheduler
from app.security import redact_sensitive
from db import Database
from uzum_client import UzumApiError

main.init_language_tables()


class DatabaseLifecycleTests(unittest.TestCase):
    def test_saved_language_survives_upsert_and_database_reopen(self):
        database = Database(str(Path(TEMPORARY.name) / "persisted-locale.db"))
        with patch.object(main, "db", database):
            with database.connect() as conn:
                conn.execute("CREATE TABLE user_language (telegram_id INTEGER PRIMARY KEY, lang TEXT NOT NULL, updated_at TEXT NOT NULL)")
            for uid, lang in ((736001, "ru"), (736002, "uz")):
                database.upsert_user(uid)
                main.set_user_language(uid, lang)
                database.upsert_user(uid, first_name="Changed profile")
        reopened = Database(database.path)
        with patch.object(main, "db", reopened):
            self.assertEqual(main.get_user_language(736001), "ru")
            self.assertEqual(main.get_user_language(736002), "uz")

    def test_preflight_does_not_create_or_change_database_or_expose_users(self):
        from app.preflight import inspect_database
        missing = Path(TEMPORARY.name) / "does-not-exist.db"
        self.assertEqual(inspect_database(missing)["status"], "missing")
        self.assertFalse(missing.exists())
        path = Path(TEMPORARY.name) / "preflight.db"
        database = Database(str(path))
        database.upsert_user(799999, first_name="qa-private-name")
        before = path.read_bytes()
        result = inspect_database(path)
        self.assertEqual(result["status"], "ok")
        self.assertEqual(path.read_bytes(), before)
        self.assertNotIn("799999", str(result))
        self.assertNotIn("qa-private-name", str(result))

    def test_loss_registry_also_closes_its_database_connections(self):
        from app.loss_registry import LossRegistryStore
        store = LossRegistryStore(Path(TEMPORARY.name) / "registry.db")
        with store._connect() as connection:
            connection.execute("SELECT 1")
        with self.assertRaises(sqlite3.ProgrammingError):
            connection.execute("SELECT 1")

    def test_context_closes_connection_after_commit_and_rollback(self):
        database = Database(str(Path(TEMPORARY.name) / "lifecycle.db"))
        with database.connect() as connection:
            connection.execute("CREATE TABLE IF NOT EXISTS counter (value INTEGER)")
            connection.execute("INSERT INTO counter VALUES (1)")
        with self.assertRaises(sqlite3.ProgrammingError):
            connection.execute("SELECT 1")
        with self.assertRaisesRegex(ValueError, "rollback"), database.connect() as rolled_back:
            rolled_back.execute("INSERT INTO counter VALUES (2)")
            raise ValueError("rollback")
        with self.assertRaises(sqlite3.ProgrammingError):
            rolled_back.execute("SELECT 1")
        with database.connect() as reader:
            self.assertEqual(reader.execute("SELECT SUM(value) FROM counter").fetchone()[0], 1)

    def test_short_reads_do_not_depend_on_garbage_collection(self):
        database = Database(str(Path(TEMPORARY.name) / "descriptors.db"))
        descriptors = Path("/proc/self/fd")
        gc.collect()
        before = len(list(descriptors.iterdir()))
        gc.disable()
        try:
            for _ in range(100):
                database.list_shops(770100)
            leaked = len(list(descriptors.iterdir())) - before
        finally:
            gc.enable()
            gc.collect()
        self.assertLess(leaked, 5, f"open SQLite descriptors accumulated: {leaked}")

    def test_healthcheck_uses_the_supported_database_alias(self):
        database = Database(str(Path(TEMPORARY.name) / "alias.db"))
        apply_release_migrations(database.connect)
        for name in healthcheck.DEFAULT_REQUIRED_WORKERS:
            persist_worker_state(database.connect, name, "healthy", {})
        with patch.dict(os.environ, {"DB_PATH": "", "BOT_DB_PATH": database.path}):
            self.assertEqual(healthcheck.main(), 0)

    def test_concurrent_writes_and_reopen_preserve_all_users(self):
        path = str(Path(TEMPORARY.name) / "concurrent.db")
        database = Database(path)
        with database.connect() as connection:
            connection.execute("PRAGMA journal_mode=WAL")
        with ThreadPoolExecutor(max_workers=8) as executor:
            list(executor.map(lambda i: database.upsert_user(780000 + i, first_name=f"QA {i}"), range(400)))
        reopened = Database(path)
        with reopened.connect() as connection:
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM users").fetchone()[0], 400)
            self.assertEqual(connection.execute("PRAGMA integrity_check").fetchone()[0], "ok")


class OnboardingTests(unittest.IsolatedAsyncioTestCase):
    counter = 771000

    async def asyncSetUp(self):
        type(self).counter += 1
        self.user = type(self).counter
        self.shop = self.user + 100000
        self.token = f"audit-personal-key-{self.user}-not-a-real-secret"
        main.db.upsert_user(self.user, "qa", "QA")
        main.ensure_subscription(self.user)
        main.init_language_tables()
        main.init_product_value_tables()
        self.message = SimpleNamespace(
            from_user=SimpleNamespace(id=self.user, username="qa", first_name="QA"),
            chat=SimpleNamespace(id=self.user, type="private"), delete=AsyncMock(),
        )
        self.shops = [{"id": self.shop, "title": "QA do‘kon / Магазин"}]

    async def connect(self, *, full=False):
        state = SimpleNamespace(get_data=AsyncMock(return_value={
            "connection_target": "full" if full else "api",
        }), clear=AsyncMock())
        client = SimpleNamespace(get_shops=AsyncMock(return_value=self.shops))
        with (
            patch.object(main, "UzumClient", return_value=client),
            patch.object(main, "answer_message", new_callable=AsyncMock) as answer,
            patch.object(main, "notify_admins_connection_success", new_callable=AsyncMock),
            patch.object(main, "send_api_error", new_callable=AsyncMock) as error,
        ):
            await main.connect_token(self.message, self.token, state)
        error.assert_not_awaited()
        return answer

    async def test_blocked_user_cannot_unlock_by_connecting_api(self):
        main.set_blocked(self.user, True)
        await self.connect()
        self.assertEqual(main.subscription_access_level(self.user), "blocked")
        self.assertIsNone(main.get_subscription_row(self.user)["trial_started_at"])

    async def test_activation_helper_preserves_admin_block(self):
        main.set_blocked(self.user, True)
        activation = main.activate_demo_after_connection(self.user, self.token, self.shops)
        self.assertFalse(activation["started"])
        self.assertEqual(activation["status"], "blocked")
        self.assertEqual(main.subscription_access_level(self.user), "blocked")

    async def test_full_connection_does_not_consume_trial_before_manager(self):
        await self.connect(full=True)
        self.assertTrue(main.db.has_uzum_connection(self.user))
        self.assertIsNone(main.get_subscription_row(self.user)["trial_started_at"])
        with (
            patch.object(main, "_verify_openapi_shop_access", new_callable=AsyncMock),
            patch.object(main, "_cabinet_shop_visible", new_callable=AsyncMock,
                         return_value=self.shops[0]),
        ):
            result = await main.finalize_manager_connection(self.user, self.shop, verified_by=0)
        self.assertTrue(result["demo"]["started"])
        self.assertEqual(main.subscription_access_level(self.user), "trial")
        self.assertTrue(main.manager_features_enabled_for_shop(self.user, self.shop))

    async def test_api_only_starts_once_and_reconnect_preserves_dates(self):
        await self.connect()
        before = main.get_subscription_row(self.user)
        self.assertEqual(main.subscription_access_level(self.user), "trial")
        await self.connect(full=True)
        after = main.get_subscription_row(self.user)
        self.assertEqual(before["trial_started_at"], after["trial_started_at"])
        self.assertEqual(before["trial_until"], after["trial_until"])

    async def test_partial_shop_directory_cannot_replace_saved_connection(self):
        saved_shops = self.shops + [{"id": self.shop + 1, "title": "Second"}]
        main.db.save_connection(self.user, main.cipher.encrypt(self.token), saved_shops)
        for payload in (
            {"content": self.shops, "totalElements": 2, "last": False},
            [{"sellerId": self.shop, "title": "Not a shop identifier"}],
            [{"id": self.shop, "shopId": self.shop + 1}],
        ):
            with self.subTest(payload=payload):
                main.db.save_connection(self.user, main.cipher.encrypt(self.token), saved_shops)
                client = SimpleNamespace(get_shops=AsyncMock(return_value=payload))
                with (
                    patch.object(main, "UzumClient", return_value=client),
                    patch.object(main, "answer_message", new_callable=AsyncMock),
                    patch.object(main, "notify_admins_connection_success", new_callable=AsyncMock),
                    patch.object(main, "send_api_error", new_callable=AsyncMock),
                ):
                    await main.connect_token(self.message, self.token + "replacement")
                self.assertEqual(main._saved_user_token(self.user), self.token)
                self.assertEqual([row["shop_id"] for row in main.db.list_shops(self.user)],
                                 [self.shop, self.shop + 1])


class DigestDurabilityTests(unittest.IsolatedAsyncioTestCase):
    counter = 773000

    async def asyncSetUp(self):
        type(self).counter += 1
        self.user = type(self).counter
        self.shop = self.user + 100000
        self.now = datetime.now(timezone.utc)
        main.db.upsert_user(self.user)
        main.db.save_connection(self.user, main.cipher.encrypt(f"qa-digest-{self.user}"),
                                [{"id": self.shop, "title": "Digest"}])
        main.ensure_subscription(self.user)
        main.set_trial_days(self.user, 3)
        main.init_product_value_tables()
        main.reset_user_sales_digest_schedule(self.user, now=self.now - timedelta(hours=2))
        self.insert_event("first")

    def insert_event(self, key):
        with main.db.connect() as connection:
            connection.execute(
                """INSERT INTO sales_digest_queue
                (telegram_id, shop_id, event_key, identity_key, order_id,
                 quantity, quantity_known, revenue, revenue_known, detected_at)
                VALUES (?, ?, ?, ?, ?, 1, 1, 100, 1, ?)""",
                (self.user, self.shop, key, key, key, main._dt_to_db(self.now)),
            )

    async def test_disconnect_and_reconnect_never_replay_old_shop_messages(self):
        main._enqueue_notification("stock_low", self.user, self.shop, "old-stock", {"text": "old"})
        main._enqueue_notification("scheduled_report", self.user, 0, "old-report",
                                   {"text": "old", "shop_ids": [self.shop]})
        main.disconnect_uzum_for_user(self.user)
        self.assertEqual(main.db.list_shops(self.user), [])
        main.db.save_connection(self.user, main.cipher.encrypt("qa-reconnect"),
                                [{"id": self.shop, "title": "New"}])
        main._enqueue_notification("stock_low", self.user, self.shop, "new-stock", {"text": "fresh"})
        with patch.object(main, "send_bot_message", new_callable=AsyncMock) as sender:
            await main._deliver_pending_notifications()
        self.assertEqual([call.args[1] for call in sender.await_args_list if call.args[0] == self.user], ["fresh"])
        with main.db.connect() as connection:
            self.assertEqual(connection.execute(
                "SELECT COUNT(*) FROM sales_digest_queue WHERE telegram_id=?", (self.user,)
            ).fetchone()[0], 0)

    async def test_sale_arriving_during_send_is_not_deleted(self):
        async def sending(*args, **kwargs):
            self.insert_event("arrived-during-send")
        with patch.object(main, "send_bot_message", side_effect=sending):
            await main.maybe_send_hourly_sales_digest_all_shops(self.user, now=self.now)
        with main.db.connect() as connection:
            keys = [row[0] for row in connection.execute(
                "SELECT event_key FROM sales_digest_queue WHERE telegram_id = ?", (self.user,))]
        self.assertEqual(keys, ["arrived-during-send"])

    async def test_failed_delivery_leaves_durable_outbox_and_replays_once(self):
        with patch.object(main, "send_bot_message", side_effect=TimeoutError("test transport")):
            await main.maybe_send_hourly_sales_digest_all_shops(self.user, now=self.now)
        # Reopen the file as a new connection owner, just as after a restart.
        reopened = Database(main.db.path)
        with reopened.connect() as connection:
            row = connection.execute(
                "SELECT * FROM notification_outbox WHERE telegram_id = ?", (self.user,)).fetchone()
            self.assertIsNotNone(row, "hourly digest was never persisted in outbox")
            self.assertEqual(row["status"], "pending")
            connection.execute("UPDATE notification_outbox SET next_attempt_at = NULL WHERE id = ?", (row["id"],))
        with patch.object(main, "send_bot_message", new_callable=AsyncMock) as sender:
            await main._deliver_pending_notifications()
            await main._deliver_pending_notifications()
        self.assertEqual(sum(call.args[0] == self.user for call in sender.await_args_list), 1)

    async def test_concurrent_digest_checks_send_only_once(self):
        async def sending(*args, **kwargs):
            await asyncio.sleep(0)
        with patch.object(main, "send_bot_message", side_effect=sending) as sender:
            await asyncio.gather(*[
                main.maybe_send_hourly_sales_digest_all_shops(self.user, now=self.now)
                for _ in range(3)
            ])
        self.assertEqual(sum(call.args[0] == self.user for call in sender.await_args_list), 1)

    async def test_multi_shop_digest_does_not_include_another_users_sales(self):
        main.db.save_connection(self.user, main.cipher.encrypt(f"qa-digest-{self.user}"),
                                [{"id": self.shop}, {"id": self.shop + 1}])
        other = self.user + 10000
        with main.db.connect() as connection:
            connection.execute(
                """INSERT INTO sales_digest_queue
                (telegram_id, shop_id, event_key, identity_key, order_id,
                 quantity, quantity_known, revenue, revenue_known, detected_at)
                VALUES (?, ?, 'foreign', 'foreign', 'foreign', 1, 1, 99999, 1, ?)""",
                (other, self.shop, main._dt_to_db(self.now)),
            )
            connection.execute(
                """INSERT INTO sales_digest_queue
                (telegram_id, shop_id, event_key, identity_key, order_id,
                 quantity, quantity_known, revenue, revenue_known, detected_at)
                VALUES (?, ?, 'second-shop', 'second-shop', 'second-shop', 2, 1, 200, 1, ?)""",
                (self.user, self.shop + 1, main._dt_to_db(self.now)),
            )
        with patch.object(main, "send_bot_message", new_callable=AsyncMock) as sender:
            await main.maybe_send_hourly_sales_digest_all_shops(self.user, now=self.now)
        own = [call.args[1] for call in sender.await_args_list if call.args[0] == self.user]
        self.assertEqual(len(own), 1)
        self.assertIn("300", own[0])
        self.assertNotIn("99 999", own[0])
        with main.db.connect() as connection:
            self.assertEqual(connection.execute(
                "SELECT COUNT(*) FROM sales_digest_queue WHERE telegram_id = ?", (other,)).fetchone()[0], 1)

    async def test_sales_off_also_suppresses_already_queued_sales(self):
        main._enqueue_notification("sale", self.user, self.shop, "qa-off", {"item": {
            "orderId": "QA-OFF", "skuId": 1, "amount": 1, "sellerPrice": 100,
            "status": "DELIVERED", "productTitle": "QA sale"}})
        main.set_sales_notification_mode(self.user, "off")
        with patch.object(main, "send_bot_message", new_callable=AsyncMock) as sender:
            await main._deliver_pending_notifications()
        self.assertFalse(any(call.args[0] == self.user for call in sender.await_args_list))

    async def test_review_notice_is_not_delivered_after_manager_revoke(self):
        main.init_cabinet_review_tables()
        main.set_shop_connection_mode(self.user, self.shop, main.CONNECTION_MODE_MANAGER, verified_by=0)
        main._enqueue_notification("review_notification", self.user, self.shop, "qa-revoked", {
            "text": "QA private review", "record_id": 1})
        main.revoke_manager_access_for_user(self.user)
        with patch.object(main, "send_bot_message", new_callable=AsyncMock) as sender:
            await main._deliver_pending_notifications()
        self.assertFalse(any(call.args[0] == self.user for call in sender.await_args_list))

    async def test_authorized_review_notice_keeps_native_text_and_is_delivered_once(self):
        main.init_cabinet_review_tables()
        main.set_shop_connection_mode(self.user, self.shop, main.CONNECTION_MODE_MANAGER, verified_by=0)
        source = "⭐ Yangi sharh\n💬 Sharh:\nТовар сумка для мам. Отзывы отличные."
        main._enqueue_notification("review_notification", self.user, self.shop, "qa-authorized", {
            "text": source, "record_id": 1})
        with patch.object(main, "send_bot_message", new_callable=AsyncMock) as sender:
            await main._deliver_pending_notifications()
            await main._deliver_pending_notifications()
        calls = [call for call in sender.await_args_list if call.args[0] == self.user]
        self.assertEqual(len(calls), 1)
        self.assertEqual(calls[0].args[1], source)
        self.assertIs(calls[0].kwargs["auto_translate"], False)


class ProductPaginationTests(unittest.IsolatedAsyncioTestCase):
    async def test_repeated_product_page_cannot_prove_complete_stock(self):
        client = SimpleNamespace(get_products=AsyncMock(return_value={
            "content": [{"id": 1}, {"id": 2}], "totalProductsAmount": 4,
        }))
        with self.assertRaises(DataIntegrityError):
            await main.load_products(client, 880001, max_pages=2, page_size=2)

    async def test_server_page_size_clamp_keeps_loading_known_pages(self):
        client = SimpleNamespace(get_products=AsyncMock(side_effect=[
            {"content": [{"id": 1}, {"id": 2}], "totalElements": 4, "last": False},
            {"content": [{"id": 3}, {"id": 4}], "totalElements": 4, "last": True},
        ]))
        rows = await main.load_products(client, 880001, max_pages=3, page_size=20)
        self.assertEqual([row["id"] for row in rows], [1, 2, 3, 4])
        self.assertEqual(client.get_products.await_count, 2)

    async def test_large_product_store_is_exact_and_bounded(self):
        async def page(shop_id, *, page, size, **kwargs):
            return {"content": [{"id": i} for i in range(page * size, (page + 1) * size)],
                    "totalProductsAmount": 10_000}
        client = SimpleNamespace(get_products=AsyncMock(side_effect=page))
        rows = await main.load_products(client, 880001, max_pages=101, page_size=100)
        self.assertEqual(len({row["id"] for row in rows}), 10_000)
        self.assertEqual(client.get_products.await_count, 100)

    async def test_empty_partial_and_unknown_shapes_stay_distinct(self):
        client = SimpleNamespace(get_products=AsyncMock(return_value={"content": [], "totalElements": 0}))
        self.assertEqual(await main.load_products(client, 880001), [])
        for payload in ({}, {"content": [], "totalElements": 10},
                        {"content": [{"id": 1}], "totalElements": 10}):
            client.get_products = AsyncMock(return_value=payload)
            with self.subTest(payload=payload), self.assertRaises(DataIntegrityError):
                await main.load_products(client, 880001, max_pages=1)


class TransportAndPrivacyTests(unittest.IsolatedAsyncioTestCase):
    async def test_worker_state_persistence_cannot_reorder_start_and_healthy(self):
        import time
        original = main.persist_worker_state
        def delayed_write(connect, name, state, details):
            if state == "starting":
                time.sleep(0.05)
            original(connect, name, state, details)
        with patch.object(main, "persist_worker_state", side_effect=delayed_write):
            main._worker_state_callback("qa_ordered_state", "starting", {})
            main._worker_state_callback("qa_ordered_state", "healthy", {})
            await asyncio.gather(*(task for task in asyncio.all_tasks()
                                   if task.get_name().startswith("worker-state:qa_ordered_state:")))
        with main.db.connect() as connection:
            state = connection.execute("SELECT state FROM worker_health WHERE worker_name='qa_ordered_state'").fetchone()[0]
        self.assertEqual(state, "healthy")

    async def test_http_statuses_never_become_empty_success(self):
        import httpx

        from uzum_client import UzumClient
        for status in (401, 403, 404, 409, 429, 500, 502, 503):
            with self.subTest(status=status):
                async with httpx.AsyncClient(transport=httpx.MockTransport(
                    lambda request, code=status: httpx.Response(code, json={"message": "QA error"})
                )) as transport:
                    with patch.object(UzumClient, "_shared_client", return_value=transport):
                        client = UzumClient("qa-personal-token")
                        with self.assertRaises(UzumApiError) as caught:
                            await client._request_transport("GET", "/v1/shops")
                        self.assertEqual(caught.exception.status, status)

    async def test_supervisor_rejects_duplicate_worker_and_joins_shutdown(self):
        from app.observability import BackgroundSupervisor
        supervisor = BackgroundSupervisor()
        started = asyncio.Event()
        async def worker():
            started.set()
            await asyncio.Event().wait()
        task = supervisor.start("qa_worker", worker)
        await started.wait()
        with self.assertRaises(RuntimeError):
            supervisor.start("qa_worker", worker)
        await supervisor.shutdown()
        self.assertTrue(task.done())
        self.assertFalse(supervisor.tasks)

    async def test_openapi_keeps_long_server_cooldown_after_final_attempt(self):
        scheduler = PriorityRequestScheduler(min_interval=0)
        client = SimpleNamespace(
            headers={"Authorization": "qa-rate-token"},
            _request_transport=AsyncMock(side_effect=UzumApiError(429, "limited", retry_after=300)),
        )
        with (
            patch.object(main, "_UZUM_API_SCHEDULER", scheduler),
            patch.object(main, "UZUM_API_429_RETRIES", 0),
            patch.object(scheduler, "cooldown") as cooldown,
            self.assertRaises(UzumApiError),
        ):
            await main._rate_limited_uzum_request(client, "GET", "/v1/shops")
        self.assertGreaterEqual(cooldown.call_args.args[1], 300)
        client._request_transport.assert_awaited_once()

    async def test_empty_message_is_safe_during_concurrent_user_operation(self):
        from aiogram.types import Chat, Message, User
        message = Message(message_id=1, date=datetime.now(timezone.utc),
                          chat=Chat(id=772000, type="private"),
                          from_user=User(id=772000, is_bot=False, first_name="QA"))
        self.assertFalse(main._lightweight_navigation(message))

    async def test_redacts_cookie_headers_and_telegram_token_urls(self):
        secret = "qa-private-session-value"
        token = "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi"
        for text in (
            f"Cookie: session={secret}; other={secret}\nGET /seller/shop/",
            f"{{'Set-Cookie': 'sessionid={secret}; HttpOnly'}}",
            f"request failed https://api.telegram.org/bot{token}/sendMessage",
        ):
            with self.subTest(kind=text.split(":", 1)[0]):
                cleaned = redact_sensitive(text)
                self.assertNotIn(secret, cleaned)
                self.assertNotIn(token, cleaned)


class LargeReportTests(unittest.TestCase):
    def test_large_bilingual_files_keep_last_rows_totals_and_safe_text(self):
        from docx import Document
        from openpyxl import load_workbook
        from pypdf import PdfReader

        from app.pdf_support import (
            resolve_pdf_font_paths,
            validate_docx_file,
            validate_pdf_file,
            validate_xlsx_file,
        )
        from seller_pdf_report import build_seller_detail_pdf
        from seller_reports import build_claim_docx, build_compensation_workbook
        folder = Path(os.environ.get("QA_REPORT_OUTPUT") or TEMPORARY.name)
        folder.mkdir(parents=True, exist_ok=True)
        fonts = resolve_pdf_font_paths()
        for lang in ("ru", "uz"):
            rows = [{"title": f"Проверка do‘kon {i:05d}", "sku": "KO‘K / СИНИЙ",
                     "sku_id": str(i), "barcode": str(1000000000000 + i),
                     "compensation": 100, "quantity": 2, "total": 200}
                    for i in range(5000)]
            rows[0]["title"] = '=HYPERLINK("https://example.invalid","QA")'
            xlsx = build_compensation_workbook(rows, folder / f"large-{lang}.xlsx", kind="loss", lang=lang)
            validate_xlsx_file(xlsx)
            workbook = load_workbook(xlsx, data_only=False)
            sheet = workbook.active
            self.assertEqual(sheet.cell(sheet.max_row, 4).value, 10000)
            self.assertEqual(sheet.cell(sheet.max_row, 6).value, 1_000_000)
            self.assertEqual(sheet.cell(2, 1).data_type, "s")
            self.assertIn("04999", sheet.cell(sheet.max_row - 1, 1).value)
            workbook.close()
            docx = build_claim_docx(rows[:200], folder / f"large-{lang}.docx", kind="loss",
                                    shop_id=880001, seller_details={}, lang=lang)
            validate_docx_file(docx)
            document = Document(docx)
            text = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
            self.assertIn("00199", text)
            payload = {"shop_id": 880001, "period_label": "01.09.2026–20.09.2026",
                       "generated_at": datetime.now(timezone.utc),
                       "summary": {"total": 500000, "deductions": 500000, "refunds": 0,
                                   "booked_count": 500, "storage": 500000, "advertising": 0,
                                   "penalty": 0, "other": 0},
                       "rows": [{"date": datetime.now(timezone.utc), "display_name": f"Проверка do‘kon {i:05d}",
                                 "display_source": "Хранение / Saqlash", "signed_amount": 1000,
                                 "included_in_profit": True} for i in range(500)]}
            pdf = build_seller_detail_pdf(payload, folder / f"large-{lang}.pdf", kind="expenses",
                                         lang=lang, regular_font_path=fonts[0], bold_font_path=fonts[1])
            validate_pdf_file(pdf)
            reader = PdfReader(pdf)
            text = "\n".join(page.extract_text() or "" for page in reader.pages)
            self.assertIn("00499", text)
            self.assertIn("500 000", text)
            self.assertGreater(len(reader.pages), 1)


if __name__ == "__main__":
    try:
        unittest.main(verbosity=2)
    finally:
        asyncio.run(main.bot.session.close())
        TEMPORARY.cleanup()
