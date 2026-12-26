"""Offline concurrency, recovery, rate-limit and evidence checks."""

import asyncio
import gc
import sqlite3
import tempfile
import unittest
from contextlib import contextmanager
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import AsyncMock, patch

from test_connection_verification import main

from app import observability, queue_control
from app.loss_registry import SourceCompleteness
from app.request_scheduler import PriorityRequestScheduler
from app.slot_policy import slot_days


class QueueTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.path = Path(td.name) / "test.db"
        with self.connect() as c:
            c.executescript("""
            CREATE TABLE notification_outbox(id INTEGER PRIMARY KEY, status, attempts, event_type, telegram_id, shop_id,
                event_key, payload_json, updated_at, next_attempt_at, sent_at, last_error);
            INSERT INTO notification_outbox VALUES (1,'pending',0,'system_message',12,0,'t','{"text":"test"}','',NULL,NULL,NULL);
            CREATE TABLE broadcast_campaigns(id,status,body);
            INSERT INTO broadcast_campaigns VALUES(5,'confirmed','demo');
            CREATE TABLE broadcast_recipients(campaign_id,telegram_id,status,attempts,last_error,sent_at,updated_at);
            INSERT INTO broadcast_recipients VALUES(5,12,'pending',0,NULL,NULL,'');
            CREATE TABLE fbo_slot_requests(id INTEGER PRIMARY KEY, shop_id, mode, rolling_week, last_window_start,
               created_at, updated_at, status, last_error, next_check_at, selected_slot_json, found_notified_at, write_attempts);
            """)
            for _ in range(2):
                queue_control.ensure_claim_column(c)
        db_patch = patch.object(main.db, "connect", self.connect)
        db_patch.start()
        self.addCleanup(db_patch.stop)

    @contextmanager
    def connect(self):
        conn = sqlite3.connect(self.path)
        conn.row_factory = sqlite3.Row
        try:
            with conn:
                yield conn
        finally:
            conn.close()

    def row(self):
        with self.connect() as c:
            return dict(c.execute("SELECT * FROM notification_outbox").fetchone())

    async def test_old_lease_cannot_send_or_finalize(self):
        first = main._claim_pending_notifications(1)[0]
        self.assertFalse(main._claim_pending_notifications(1))
        with self.connect() as c:
            c.execute("UPDATE notification_outbox SET updated_at='2001-01-01'")
        next_row = main._claim_pending_notifications(1)[0]
        self.assertNotEqual(first["delivery_lease"], next_row["delivery_lease"])
        sender = AsyncMock()
        with self.assertRaises(queue_control.LostLease):
            await queue_control.deliver(self.connect, first, sender)
        sender.assert_not_called()
        old = first["delivery_lease"]
        main._mark_notification_sent(1, lease=old)
        main._defer_notification_claim(1, lease=old)
        self.assertEqual(main._mark_notification_failed(1, 1, "bad", lease=old), "lost")
        self.assertEqual(self.row()["status"], "processing")
        await queue_control.deliver(self.connect, next_row, sender)
        sender.assert_awaited_once()
        main._mark_notification_sent(1, lease=next_row["delivery_lease"])
        self.assertEqual(self.row()["status"], "sent")

    async def test_parallel_claim(self):
        runs = await asyncio.gather(
            *(asyncio.to_thread(main._claim_pending_notifications, 1) for _ in range(6))
        )
        self.assertEqual(sum(map(len, runs)), 1)

    async def test_telegram_wait_survives_claim(self):
        with self.connect() as c:
            c.execute("""INSERT INTO notification_outbox(id, status, attempts, event_type, telegram_id, shop_id,
                event_key, payload_json, updated_at) VALUES(2,'pending',0,'system_message',12,0,'t2','{"text":"test"}','')""")
        start = main._utc_now()
        sender = AsyncMock(
            side_effect=main.TelegramRetryAfter(
                method=None, message="wait", retry_after=180
            )
        )
        with (
            patch.object(main, "send_bot_message", sender),
            patch.object(main, "main_menu_for_user", return_value=None),
            patch.object(main, "telegram_delivery_allowed", return_value=True),
        ):
            await main._deliver_pending_notifications()
            await main._deliver_pending_notifications()
        sender.assert_awaited_once()
        row = self.row()
        self.assertEqual((row["status"], row["attempts"]), ("pending", 0))
        self.assertGreaterEqual(
            datetime.fromisoformat(row["next_attempt_at"]),
            start + timedelta(seconds=180),
        )
        self.assertEqual(
            len(queue_control.claim(self.connect, 2, start + timedelta(seconds=185))), 2
        )

    async def test_campaign_respects_telegram(self):
        sender = AsyncMock(
            side_effect=main.TelegramRetryAfter(
                method=None, message="wait", retry_after=130
            )
        )
        with (
            patch.object(main, "send_bot_message", sender),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "main_menu_for_user", return_value=None),
        ):
            await main._process_broadcast_campaign(5)
            await main._process_broadcast_campaign(5)
        sender.assert_awaited_once()
        with self.connect() as c:
            self.assertTrue(queue_control.campaign_paused(c, 5, main._utc_now()))
            self.assertFalse(
                queue_control.campaign_paused(
                    c, 5, main._utc_now() + timedelta(seconds=135)
                )
            )
            self.assertEqual(
                c.execute("SELECT attempts FROM broadcast_recipients").fetchone()[0], 0
            )

    async def test_two_shops_and_no_overlapping_writes(self):
        with self.connect() as c:
            c.executemany(
                """INSERT INTO fbo_slot_requests(id,shop_id,mode,rolling_week,created_at,status,write_attempts)
                VALUES(?,?,'earlier',1,'2026-01-01','searching',0)""",
                [(1, 12), (2, 12), (3, 13)],
            )
        shops = set()
        writes = []
        started = []

        async def process(row):
            shop = row["shop_id"]
            started.append((row["id"], shop in shops))
            shops.add(shop)
            await asyncio.sleep(0.035)
            async with queue_control.slot_write_lock():
                writes.append(len(shops))
                await asyncio.sleep(0.005)
            shops.remove(shop)
            with self.connect() as c:
                c.execute(
                    "UPDATE fbo_slot_requests SET status='booked' WHERE id=?",
                    (row["id"],),
                )

        with (
            patch.object(main, "init_fbo_booking_tables"),
            patch.object(main, "FBO_BOOKING_ENABLED", True),
            patch.object(main, "FBO_SLOT_MAX_REQUESTS_PER_CYCLE", 3),
            patch.object(main, "_process_fbo_slot_request", process),
        ):
            await asyncio.wait_for(main.check_fbo_slot_requests_once(), 3)
        self.assertEqual(sorted(started), [(1, False), (2, False), (3, False)])
        self.assertEqual(max(writes), 2)
        with self.connect() as c:
            row = dict(
                c.execute("SELECT * FROM fbo_slot_requests WHERE id=1").fetchone()
            )
        first, last = slot_days(row, main._utc_now() + timedelta(days=10))
        self.assertEqual(first.isoformat(), row["last_window_start"])
        self.assertEqual((last - first).days, 6)

    async def test_write_mutex(self):
        active = 0
        peak = 0

        async def write():
            nonlocal active, peak
            async with queue_control.slot_write_lock():
                active += 1
                peak = max(active, peak)
                await asyncio.sleep(0.01)
                active -= 1

        await asyncio.gather(*(write() for _ in range(10)))
        self.assertEqual(peak, 1)

    def test_instance_lock(self):
        owner = queue_control.acquire_instance(str(self.path))
        try:
            with self.assertRaises(RuntimeError):
                queue_control.acquire_instance(str(self.path))
        finally:
            owner.close()
        queue_control.acquire_instance(str(self.path)).close()

    async def test_prune_does_not_forget_throttle(self):
        s = PriorityRequestScheduler(min_interval=0.1)
        for i in range(1500):
            s._gate(str(i))
        s.cooldown("cool", 900)
        s.cooldown("slow", 180, reduce_rate=True)
        s.prune_idle(s._gate("slow").touched + 310)
        self.assertEqual(len(s._gates), 2)
        self.assertGreater(s.cooldown_remaining("cool"), 0)
        self.assertTrue(s._gate("slow").reduced_interval)
        for i in range(500):
            main._watch_stock_cache_lock(f"qa:{i}")
        gc.collect()
        self.assertFalse(
            any(key[1].startswith("qa:") for key in main._WATCH_STOCK_CACHE_LOCKS)
        )

    async def test_stalled_and_planned_sleep(self):
        supervisor = observability.BackgroundSupervisor()
        progress = observability.Progress(0)
        token = observability._progress.set(progress)

        async def tick(_):
            supervisor.stopping = True

        try:
            with (
                patch.object(observability.asyncio, "sleep", tick),
                patch.object(supervisor, "_state") as callback,
            ):
                await supervisor._heartbeat("demo", 0)
                self.assertEqual(callback.call_args.args[1], "stalled")
                supervisor.stopping = False
                progress.advance(3600)
                await supervisor._heartbeat("demo", 0)
                self.assertEqual(callback.call_args.args[1], "healthy")
        finally:
            observability._progress.reset(token)

    def test_unknown_coverage_never_enables_publication(self):
        for errors, expected in [
            ({"coverage": "PAGE_COMPLETION_UNKNOWN"}, "COVERAGE_INCOMPLETE"),
            ({}, "PAGINATION_INCOMPLETE"),
        ]:
            ok, reason = SourceCompleteness(
                pagination_complete=False, errors=errors
            ).check()
            self.assertFalse(ok)
            self.assertTrue(reason.startswith(expected))
