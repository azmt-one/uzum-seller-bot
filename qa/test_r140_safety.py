"""Regression cases for the first post-audit BotHost release. No external I/O."""
from __future__ import annotations

import asyncio
import itertools
import json
import tempfile
import unittest
from datetime import UTC, datetime, timedelta
from email.utils import format_datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock, patch

from openpyxl import load_workbook
from test_connection_verification import main
from test_fbo_booking_flow import _new_request

import seller_reports
import uzum_cabinet
from app.business_profit import calculate_business_profit
from app.data_integrity import PaginationEvidence
from app.request_scheduler import PriorityRequestScheduler
from uzum_client import UzumApiError, _retry_after_seconds
from uzum_reviews import collect_review_pages


class SafetyTests(unittest.IsolatedAsyncioTestCase):
    async def test_group_backup_rejected_before_io(self):
        for kind, destination in (("group", -10), ("private", 20)):
            msg = SimpleNamespace(chat=SimpleNamespace(type=kind, id=destination),
                                  from_user=SimpleNamespace(id=10), answer_document=AsyncMock())
            with patch.object(main, "upsert_from_message") as user:
                await main.admin_backup_db(msg)
            user.assert_not_called()
            msg.answer_document.assert_not_awaited()

    async def test_group_key_removed_without_validation(self):
        message = SimpleNamespace(chat=SimpleNamespace(id=-1, type="group"),
                                  from_user=SimpleNamespace(id=1), delete=AsyncMock())
        with patch.object(main, "UzumClient") as client:
            await main.connect_token(message, "fictional-test-value-only")
            client.assert_not_called()
        message.delete.assert_awaited_once()

    def test_owner_and_ambiguous_booking(self):
        main.init_fbo_booking_tables()
        row = _new_request(9140001)
        rid, uid = row["id"], row["telegram_id"]
        try:
            self.assertFalse(main.cancel_fbo_slot_request(rid, uid + 1))
            self.assertTrue(main.update_fbo_slot_request(rid, status="verification_required", write_attempts=1))
            self.assertFalse(main.cancel_fbo_slot_request(rid, uid))
            self.assertEqual(main.get_fbo_slot_request(rid)["status"], "verification_required")
        finally:
            main.update_fbo_slot_request(rid, status="failed")
        row = _new_request(9140002)
        self.assertTrue(main.cancel_fbo_slot_request(row["id"], uid))

    async def test_revoked_scope_suppresses_stale_stock_and_combined_digest(self):
        pending = [
            {"id": 1, "telegram_id": 13, "shop_id": 51, "event_type": "stock_low", "payload_json": '{"text":"old"}'},
            {"id": 2, "telegram_id": 13, "shop_id": 0, "event_type": "hourly_sales_digest",
                 "payload_json": json.dumps({"text": "old", "shop_ids": [51, 52]})},
            {"id": 3, "telegram_id": 13, "shop_id": 52, "event_type": "stock_low", "payload_json": '{"text":"ok"}'},
        ]
        with (
            patch.object(main.db, "list_shops", return_value=[{"shop_id": 52}], create=True),
            patch.multiple(main, _claim_pending_notifications=Mock(return_value=pending),
                           _mark_notification_sent=Mock(), main_menu_for_user=Mock(return_value=None),
                           feature_access_allowed=Mock(return_value=True), telegram_delivery_allowed=Mock(return_value=True),
                           send_bot_message=AsyncMock()),
        ):
            await main._deliver_pending_notifications()
            self.assertEqual(main.send_bot_message.await_count, 1)
            self.assertEqual(main.send_bot_message.await_args.args, (13, "ok"))
            self.assertTrue(main._outbox_scope_current(13, 0, "scheduled_report", {"shop_ids": [52]}))
            self.assertFalse(main._outbox_scope_current(13, 0, "scheduled_report", {}))

    async def test_review_rejection_and_failed_generation(self):
        row = {"id": 92, "telegram_id": 401, "shop_id": 51, "review_id": "5", "seller_id": "4"}
        cabinet = AsyncMock()
        cabinet.request.return_value = {"payload": {"success": False, "error": "rejected"}}
        with patch.object(main, "get_fbo_cabinet_client", return_value=cabinet):
            self.assertEqual((await main._send_cabinet_review_reply(row, "text"))[0], "failed")
            self.assertEqual(cabinet.request.await_count, 1)
        with patch.multiple(
            main, _review_auto_reply_enabled=Mock(return_value=True),
            _review_record_is_answered=Mock(return_value=False),
            _review_auto_reply_claim=Mock(return_value=("claimed", None)),
            _generate_contextual_review_reply=AsyncMock(side_effect=ValueError("test")),
            _update_review_auto_reply_claim=Mock(), _update_cabinet_review_reply=Mock(),
        ):
            self.assertEqual((await main._auto_publish_cabinet_review_reply(row))["status"], "failed")
            self.assertTrue(main._update_review_auto_reply_claim.call_args.kwargs["completed"])

    async def test_error_text_cannot_mask_500(self):
        error = UzumApiError(500, "error code 4000")
        with (
            patch.object(main, "_finance_orders_request_extra", new=AsyncMock(side_effect=[error, []])),
            self.assertRaises(UzumApiError),
        ):
            await main._load_finance_range_flexible(main.UzumClient("mock"), 51, 10000, 50000)

    async def test_pagination_must_progress(self):
        pages = AsyncMock(side_effect=[([{"id": 1}, {"id": 2}], None, None, None),
                                      ([{"id": 1}], None, None, None)])
        self.assertEqual((await collect_review_pages(pages, page_size=2))[2], "review_pagination_stalled")
        ev = PaginationEvidence(endpoint="test", shop_id=1, page_size=2, max_pages=3)
        for page in [0, 1]:
            ev.observe({"items": [{"id": 1}, {"id": 2}], "total": 3}, page=page, records=2)
        self.assertFalse(ev.is_complete())

    def test_unknown_cost_or_loss_price_is_not_zero(self):
        profit = calculate_business_profit(
            {"coverage": 0.9995, "missing_count": 1, "cost_total": 700000, "known_revenue": 999500},
            {"revenue": 1000000, "payout_total": 900000, "commission": 100000, "logistics": 0},
            {}, uzum_expenses={"available": True},
        )
        self.assertFalse(profit["complete"])
        self.assertIsNone(profit["net_profit"])
        with tempfile.TemporaryDirectory() as td:
            for lang, label in [("ru", "Расхождение"), ("uz", "Tafovut")]:
                row = {"quantity": 2, "title": "sku", "manual_claim_source": "possible_loss"}
                path = seller_reports.build_compensation_workbook(
                    [row], Path(td) / (lang + ".xlsx"), kind="loss", lang=lang)
                book = load_workbook(path)
                self.assertIn(label, book.active["D1"].value)
                self.assertIsNone(book.active["F3"].value)
                book.close()

    def test_retry_after(self):
        future = format_datetime(datetime.now(UTC) + timedelta(seconds=90), usegmt=True)
        self.assertGreater(_retry_after_seconds(future), 85)
        self.assertEqual(_retry_after_seconds("42"), 42)
        for value in ("nan", "inf", "unknown", None):
            self.assertIsNone(_retry_after_seconds(value))

    async def test_saturated_transport_rechecks_cooldown_and_spacing(self):
        for cabinet in (True, False):
            scheduler = PriorityRequestScheduler(min_interval=0.015, max_concurrent=1)
            client = uzum_cabinet.UzumCabinetClient("a", "r") if cabinet else main.UzumClient("mock")
            key = scheduler.token_key("r") if cabinet else main._uzum_request_token_key(client)
            semaphore = scheduler.semaphore()
            await semaphore.acquire()
            clock = asyncio.get_running_loop().time
            starts = []

            async def transport(*args, starts=starts, clock=clock, **kwargs):
                starts.append(clock())
                return {}

            if cabinet:
                client._async_read_semaphore = semaphore
                scope = patch.object(uzum_cabinet, "_CABINET_API_SCHEDULER", scheduler)
                calls = [client.request("POST", "/seller/shop/51/v2/invoice/time-slot/get") for _ in range(3)]
            else:
                scope = patch.object(main, "_UZUM_API_SCHEDULER", scheduler)
                calls = [main._rate_limited_uzum_request(client, "GET", "/mock") for _ in range(3)]
            with scope, patch.object(client, "_request_async" if cabinet else "_request_transport", transport):
                tasks = [asyncio.create_task(call) for call in calls]
                await asyncio.sleep(0.08)
                self.assertFalse(starts)
                until = clock() + 0.04
                scheduler.cooldown(key, 0.04)
                semaphore.release()
                await asyncio.wait_for(asyncio.gather(*tasks), timeout=3)
            self.assertEqual(len(starts), 3)
            self.assertGreaterEqual(starts[0], until)
            self.assertTrue(all(b - a >= 0.014 for a, b in itertools.pairwise(starts)))
