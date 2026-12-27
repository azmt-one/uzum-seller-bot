from __future__ import annotations

import asyncio
import os
import sys
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
STUBS = ROOT / "qa" / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

_temporary = tempfile.TemporaryDirectory()
os.environ["TELEGRAM_BOT_TOKEN"] = "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi"
os.environ["ENCRYPTION_KEY"] = "qa-fbo-only"
os.environ["DB_PATH"] = str(Path(_temporary.name) / "fbo-flow.db")
os.environ["NEW_ORDER_NOTIFICATIONS"] = "0"
os.environ["SALE_NOTIFICATIONS"] = "0"
os.environ["FBO_BOOKING_ENABLED"] = "1"
os.environ["FBO_BOOKING_LIVE_ENABLED"] = "0"
os.environ["FBO_CABINET_ACCESS_TOKEN"] = "flow-access"
os.environ["FBO_CABINET_REFRESH_TOKEN"] = "flow-refresh"

import main  # noqa: E402
from uzum_cabinet import CabinetApiError, SlotUnavailableError  # noqa: E402


def _slot(hour: int = 9, *, days_ahead: int = 1) -> dict[str, int]:
    start = datetime.now(timezone.utc).astimezone(main.UZT).replace(
        hour=hour,
        minute=0,
        second=0,
        microsecond=0,
    ) + timedelta(days=max(0, int(days_ahead)))
    if start <= datetime.now(main.UZT) + timedelta(hours=1):
        start += timedelta(days=1)
    end = start + timedelta(hours=1)
    return {
        "timeFrom": int(start.timestamp() * 1000),
        "timeTo": int(end.timestamp() * 1000),
    }


def _new_request(
    invoice_id: int,
    *,
    mode: str = "notify",
    original_slot: dict[str, Any] | None = None,
    criteria_slot: dict[str, Any] | None = None,
) -> dict[str, Any]:
    selected = criteria_slot or _slot()
    local = datetime.fromtimestamp(selected["timeFrom"] / 1000, main.UZT)
    row, created = main.create_fbo_slot_request(
        telegram_id=700001,
        shop_id=5937,
        invoice_id=invoice_id,
        invoice_number=f"INV-{invoice_id}",
        stock_id=55,
        pool_source="FBO",
        date_from=local.date().isoformat(),
        date_to=local.date().isoformat(),
        time_from="08:00",
        time_to="17:00",
        mode=mode,
        original_slot=original_slot,
    )
    if not created:
        raise AssertionError("fresh request was not created")
    return row


class FakeBot:
    def __init__(self) -> None:
        self.messages: list[tuple[int, str, Any]] = []

    async def send_message(self, telegram_id: int, text: str, reply_markup: Any = None) -> None:
        self.messages.append((int(telegram_id), str(text), reply_markup))


class FakeCabinet:
    def __init__(
        self,
        *,
        slots: list[dict[str, Any]] | None = None,
        verify_booking: bool = False,
        write_error: Exception | None = None,
        write_errors: list[Exception | None] | None = None,
        read_error: Exception | None = None,
        initial_reservation: dict[str, Any] | None = None,
    ) -> None:
        self.slots = list(slots or [])
        self.verify_booking = verify_booking
        self.write_error = write_error
        self.write_errors = list(write_errors or [])
        self.read_error = read_error
        self.initial_reservation = (
            dict(initial_reservation)
            if initial_reservation is not None
            else None
        )
        self.get_invoice_calls = 0
        self.set_calls = 0
        self.last_set_time: Any = None

    async def get_invoice(self, shop_id: int, invoice_id: int) -> dict[str, Any]:
        self.get_invoice_calls += 1
        if self.read_error is not None:
            raise self.read_error
        invoice: dict[str, Any] = {
            "id": invoice_id,
            "invoiceNumber": f"INV-{invoice_id}",
            "invoiceStatus": {"value": "CREATED"},
            "stock": {"id": 55, "poolSource": "FBO"},
        }
        reservation = self.initial_reservation
        if self.verify_booking and self.last_set_time is not None:
            reservation = next(
                (
                    slot
                    for slot in self.slots
                    if main.same_slot_time(
                        slot.get("timeFrom"),
                        self.last_set_time,
                    )
                ),
                self.slots[0],
            )
        if reservation is not None:
            invoice["timeSlotReservation"] = dict(reservation)
        return invoice

    async def get_time_slots(
        self,
        shop_id: int,
        invoice_ids: list[int],
        pool_source: str,
        time_from_ms: int,
    ) -> list[dict[str, Any]]:
        return list(self.slots)

    async def set_time_slot(
        self,
        shop_id: int,
        invoice_id: int,
        *,
        stock_id: int,
        pool_source: str,
        time_from: Any,
    ) -> dict[str, bool]:
        self.set_calls += 1
        if self.write_errors:
            error = self.write_errors.pop(0)
            if error is not None:
                raise error
        if self.write_error is not None:
            raise self.write_error
        # A definitive conflict does not change the reservation read by get_invoice.
        self.last_set_time = time_from
        return {"success": True}


class FboBookingFlowTests(unittest.TestCase):
    def setUp(self) -> None:
        main.init_language_tables()
        main.set_shop_connection_mode(
            700001,
            5937,
            main.CONNECTION_MODE_MANAGER,
            verified_by=700001,
        )
        self.original_bot = main.bot
        self.original_live = main.FBO_BOOKING_LIVE_ENABLED
        self.original_reschedule = main.FBO_RESCHEDULE_ENABLED
        self.original_client = main._FBO_CABINET_CLIENT
        self.original_paid = main.has_paid_subscription
        self.original_seller_client = main.get_uzum_for_user
        self.original_has_shop = main._fbo_user_has_shop
        self.fake_bot = FakeBot()
        main.bot = self.fake_bot
        main.has_paid_subscription = lambda telegram_id: True
        main.get_uzum_for_user = lambda telegram_id: object()
        main._fbo_user_has_shop = lambda telegram_id, shop_id: True
        main.FBO_RESCHEDULE_ENABLED = True

    def tearDown(self) -> None:
        main.bot = self.original_bot
        main.FBO_BOOKING_LIVE_ENABLED = self.original_live
        main.FBO_RESCHEDULE_ENABLED = self.original_reschedule
        main._FBO_CABINET_CLIENT = self.original_client
        main.has_paid_subscription = self.original_paid
        main.get_uzum_for_user = self.original_seller_client
        main._fbo_user_has_shop = self.original_has_shop

    def test_rolling_uses_tashkent_midnight_only_after_consent(self):
        row = _new_request(990520, mode="earlier", original_slot=_slot(days_ahead=10))
        before = datetime(2026, 12, 20, 18, 59, tzinfo=timezone.utc)
        after = before + timedelta(minutes=1)
        self.assertFalse(row["rolling_week"])
        self.assertEqual(main.slot_days(row, before), main.slot_days(row, after))
        with main.db.connect() as conn:
            args = (row["id"], row["telegram_id"], row["shop_id"], main._utc_now())
            self.assertFalse(main.enable_week(conn, row["id"], 999999, row["shop_id"], args[-1]))
            self.assertTrue(main.enable_week(conn, *args))
            self.assertFalse(main.enable_week(conn, *args))
        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["original_slot_json"], row["original_slot_json"])
        self.assertEqual(main.slot_days(latest, before)[1].isoformat(), "2026-12-26")
        self.assertEqual(main.slot_days(latest, after)[1].isoformat(), "2026-12-27")
        self.assertIn("каждый день", main._fbo_request_text(latest, "ru"))
        main.cancel_fbo_slot_request(row["id"], row["telegram_id"])

    def test_week_rejects_inflight_request(self):
        row = _new_request(990521, mode="earlier", original_slot=_slot(days_ahead=10))
        main.update_fbo_slot_request(row["id"], status="checking")
        with main.db.connect() as conn:
            self.assertFalse(main.enable_week(conn, row["id"], row["telegram_id"], 5937, main._utc_now()))
        main.cancel_fbo_slot_request(row["id"], row["telegram_id"])

    def test_cached_search_always_revalidates_before_write(self):
        target = _slot()
        reserve = _slot(days_ahead=5)
        row = _new_request(990522, mode="earlier", original_slot=reserve, criteria_slot=target)
        fake = FakeCabinet(slots=[reserve], initial_reservation=reserve)
        main._FBO_CABINET_CLIENT = fake
        main.FBO_BOOKING_LIVE_ENABLED = True
        for _ in range(2):
            asyncio.run(main._process_fbo_slot_request(main.get_fbo_slot_request(row["id"])))
        self.assertEqual(fake.get_invoice_calls, 1)
        stats = main.slot_stats(row["id"])
        self.assertIn("invoiceIds [990522]", stats.last_query)
        self.assertEqual(stats.counts["reserve"], 2)
        self.assertEqual(stats.counts["alternative"], 0)
        self.assertEqual(stats.nearest, "—")
        fake.initial_reservation = _slot(days_ahead=4)
        fake.slots = [target]
        asyncio.run(main._process_fbo_slot_request(main.get_fbo_slot_request(row["id"])))
        self.assertEqual(fake.get_invoice_calls, 2)
        self.assertEqual(fake.set_calls, 0)

    def test_wrong_invoice_id_blocks_booking(self):
        from unittest.mock import AsyncMock

        target = _slot()
        reserve = _slot(days_ahead=5)
        row = _new_request(990523, mode="earlier", original_slot=reserve, criteria_slot=target)
        fake = FakeCabinet(slots=[target], initial_reservation=reserve)
        good = asyncio.run(fake.get_invoice(5937, row["invoice_id"]))
        fake.get_invoice = AsyncMock(side_effect=[good, dict(good, id=990524)])
        main._FBO_CABINET_CLIENT = fake
        main.FBO_BOOKING_LIVE_ENABLED = True
        asyncio.run(main._process_fbo_slot_request(row))
        self.assertEqual(fake.set_calls, 0)
        self.assertEqual(main.get_fbo_slot_request(row["id"])["status"], "searching")
        self.assertIn("не подтверждён", main.slot_stats(row["id"]).validation)
        main.cancel_fbo_slot_request(row["id"], row["telegram_id"])

    def test_throttle_keeps_retry_after_and_invalidates_invoice_cache(self):
        row = _new_request(990525, mode="earlier", original_slot=_slot(days_ahead=10))
        main.update_fbo_slot_request(row["id"], status="checking")
        stats = main.slot_stats(row["id"])
        stats.verified_until = main.slot_timer() + 45
        now = main._utc_now()
        asyncio.run(main._handle_fbo_search_error(row, CabinetApiError(429, "limited", retry_after=90)))
        latest = main.get_fbo_slot_request(row["id"])
        self.assertGreaterEqual(main._dt_from_db(latest["next_check_at"]), now + timedelta(seconds=89))
        self.assertEqual(stats.verified_until, 0)
        self.assertEqual(stats.counts["limited"], 1)
        self.assertEqual(main.search_delay(12, 4, True), 12)
        self.assertEqual(main.search_delay(12, 4, False), 8)
        self.assertEqual(main.search_delay(12, 40, False), 6)
        main.cancel_fbo_slot_request(row["id"], row["telegram_id"])

    def test_expired_confirmation_resumes_without_writing(self):
        row = _new_request(990501)
        old = main._dt_to_db(main._utc_now() - main.timedelta(minutes=6))
        main.update_fbo_slot_request(row["id"], status="awaiting_confirmation",
                                     found_notified_at=old, selected_slot_json=main.json.dumps(_slot()))
        main.claim_due_fbo_slot_requests(1)
        latest = main.get_fbo_slot_request(row["id"])
        self.assertIn(latest["status"], {"checking", "searching"})
        self.assertIsNone(latest["selected_slot_json"])
        self.assertEqual(latest["write_attempts"], 0)

    def test_resume_only_visible_shop(self):
        row = _new_request(990502)
        main.update_fbo_slot_request(row["id"], status="paused", last_error="status=401 code=test")
        main._resume_visible_fbo({"shops": [{"id": 9}]})
        self.assertEqual(main.get_fbo_slot_request(row["id"])["status"], "paused")
        main._resume_visible_fbo({"shops": [{"id": 5937}]})
        self.assertEqual(main.get_fbo_slot_request(row["id"])["status"], "searching")

    def test_notify_mode_sends_once_and_waits_for_confirmation(self) -> None:
        row = _new_request(81001)
        slot = _slot()
        main._FBO_CABINET_CLIENT = FakeCabinet(slots=[slot])
        asyncio.run(main._process_fbo_slot_request(row))
        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "awaiting_confirmation")
        self.assertEqual(len(self.fake_bot.messages), 1)

        asyncio.run(main._process_fbo_slot_request(latest))
        self.assertEqual(len(self.fake_bot.messages), 1)
        self.assertEqual(
            main.get_fbo_slot_request(row["id"])["status"],
            "awaiting_confirmation",
        )

    def test_slot_taken_before_confirmation_resumes_search(self) -> None:
        row = _new_request(81002)
        slot = _slot()
        main.update_fbo_slot_request(
            row["id"],
            expected_statuses={"searching"},
            status="awaiting_confirmation",
            selected_slot_json=main.json.dumps(slot),
        )
        row = main.get_fbo_slot_request(row["id"])
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = FakeCabinet(slots=[])
        outcome = asyncio.run(
            main._execute_fbo_booking(row, slot, actor="user_confirmation")
        )
        self.assertEqual(outcome, "slot_taken")
        self.assertEqual(
            main.get_fbo_slot_request(row["id"])["status"],
            "searching",
        )

    def test_success_is_reported_only_after_invoice_verification(self) -> None:
        row = _new_request(81003)
        slot = _slot()
        main.update_fbo_slot_request(
            row["id"],
            expected_statuses={"searching"},
            status="awaiting_confirmation",
            selected_slot_json=main.json.dumps(slot),
        )
        row = main.get_fbo_slot_request(row["id"])
        fake = FakeCabinet(slots=[slot], verify_booking=True)
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake
        outcome = asyncio.run(
            main._execute_fbo_booking(row, slot, actor="user_confirmation")
        )
        self.assertEqual(outcome, "booked")
        self.assertEqual(fake.set_calls, 1)
        self.assertEqual(
            main.get_fbo_slot_request(row["id"])["status"],
            "booked",
        )
        self.assertEqual(len(self.fake_bot.messages), 1)
        self.assertIn("забронирован", self.fake_bot.messages[0][1])

    def test_ambiguous_write_is_never_retried(self) -> None:
        row = _new_request(81004)
        slot = _slot()
        main.update_fbo_slot_request(
            row["id"],
            expected_statuses={"searching"},
            status="awaiting_confirmation",
            selected_slot_json=main.json.dumps(slot),
        )
        row = main.get_fbo_slot_request(row["id"])
        fake = FakeCabinet(
            slots=[slot],
            write_error=CabinetApiError(
                0,
                "network timeout",
                code="network_error",
                retryable=True,
            ),
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake
        outcome = asyncio.run(
            main._execute_fbo_booking(row, slot, actor="user_confirmation")
        )
        self.assertEqual(outcome, "verification_required")
        self.assertEqual(fake.set_calls, 1)
        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "verification_required")
        asyncio.run(main._process_fbo_slot_request(latest))
        self.assertEqual(fake.set_calls, 1)

    def test_read_failure_before_write_returns_to_search(self) -> None:
        row = _new_request(81006)
        slot = _slot()
        main.update_fbo_slot_request(
            row["id"],
            expected_statuses={"searching"},
            status="awaiting_confirmation",
            selected_slot_json=main.json.dumps(slot),
        )
        row = main.get_fbo_slot_request(row["id"])
        fake = FakeCabinet(
            read_error=CabinetApiError(
                0,
                "network timeout",
                code="network_error",
                retryable=True,
            )
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake
        outcome = asyncio.run(
            main._execute_fbo_booking(row, slot, actor="user_confirmation")
        )
        self.assertEqual(outcome, "error")
        self.assertEqual(fake.set_calls, 0)
        self.assertEqual(
            main.get_fbo_slot_request(row["id"])["status"],
            "searching",
        )

    def test_manager_access_error_pauses_request(self) -> None:
        row = _new_request(81005)
        main._FBO_CABINET_CLIENT = FakeCabinet(
            read_error=CabinetApiError(
                403,
                "forbidden",
                code="forbidden",
            )
        )
        asyncio.run(main._process_fbo_slot_request(row))
        self.assertEqual(
            main.get_fbo_slot_request(row["id"])["status"],
            "paused",
        )

    def test_inactive_subscription_stops_before_cabinet_request(self) -> None:
        row = _new_request(81007)
        fake = FakeCabinet(slots=[_slot()])
        main._FBO_CABINET_CLIENT = fake
        main.has_paid_subscription = lambda telegram_id: False
        asyncio.run(main._process_fbo_slot_request(row))
        self.assertEqual(fake.get_invoice_calls, 0)
        self.assertEqual(
            main.get_fbo_slot_request(row["id"])["status"],
            "failed",
        )

    def test_earlier_mode_moves_existing_reservation_once(self) -> None:
        target = _slot(9, days_ahead=1)
        original = _slot(9, days_ahead=3)
        row = _new_request(
            82001,
            mode="earlier",
            original_slot=original,
            criteria_slot=target,
        )
        fake = FakeCabinet(
            slots=[target],
            initial_reservation=original,
            verify_booking=True,
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake

        asyncio.run(main._process_fbo_slot_request(row))

        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "booked")
        self.assertEqual(latest["write_attempts"], 1)
        self.assertEqual(fake.set_calls, 1)
        self.assertEqual(
            main._fbo_selected_slot(latest)["timeFrom"],
            target["timeFrom"],
        )
        self.assertIn("перенесён раньше", self.fake_bot.messages[0][1])

    def test_earlier_mode_ignores_elapsed_slot_on_both_reads(self) -> None:
        from unittest.mock import patch

        original = _slot(9, days_ahead=3)
        target = _slot(12, days_ahead=1)
        elapsed = _slot(9, days_ahead=1)
        row = _new_request(82998, mode="earlier", original_slot=original, criteria_slot=target)
        fake = FakeCabinet(slots=[elapsed, target], initial_reservation=original, verify_booking=True)
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake
        now = datetime.fromtimestamp(elapsed["timeTo"] / 1000, timezone.utc)
        with patch.object(main, "_utc_now", return_value=now):
            asyncio.run(main._process_fbo_slot_request(row))
        self.assertEqual(fake.set_calls, 1)
        self.assertEqual(fake.last_set_time, target["timeFrom"])
        self.assertEqual(main.get_fbo_slot_request(row["id"])["status"], "booked")

    def test_earlier_mode_keeps_reserve_while_no_target_exists(self) -> None:
        target = _slot(9, days_ahead=1)
        original = _slot(9, days_ahead=3)
        row = _new_request(
            82002,
            mode="earlier",
            original_slot=original,
            criteria_slot=target,
        )
        fake = FakeCabinet(
            slots=[],
            initial_reservation=original,
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake

        asyncio.run(main._process_fbo_slot_request(row))

        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "searching")
        self.assertEqual(latest["write_attempts"], 0)
        self.assertEqual(fake.set_calls, 0)
        self.assertIsNotNone(latest["next_check_at"])

    def test_external_reservation_change_stops_without_second_move(self) -> None:
        target = _slot(9, days_ahead=1)
        original = _slot(9, days_ahead=4)
        externally_changed = _slot(10, days_ahead=3)
        row = _new_request(
            82003,
            mode="earlier",
            original_slot=original,
            criteria_slot=target,
        )
        fake = FakeCabinet(
            slots=[target],
            initial_reservation=externally_changed,
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake

        asyncio.run(main._process_fbo_slot_request(row))

        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "failed")
        self.assertEqual(
            latest["last_error"],
            "reservation_changed_outside_bot",
        )
        self.assertEqual(fake.set_calls, 0)

    def test_external_change_confirmation_rechecks_and_deduplicates(self):
        from types import SimpleNamespace
        from unittest.mock import AsyncMock, patch

        main.FBO_BOOKING_LIVE_ENABLED = True
        row = _new_request(990744, mode="earlier", original_slot=_slot(days_ahead=20))
        with main.db.connect() as conn:
            self.assertTrue(main.enable_week(conn, row["id"], 700001, 5937, main._utc_now()))
        fake = FakeCabinet(initial_reservation=_slot(days_ahead=12))
        main._FBO_CABINET_CLIENT = fake
        asyncio.run(main._process_fbo_slot_request(main.get_fbo_slot_request(row["id"])))
        inactive = main.get_fbo_slot_request(row["id"])
        self.assertEqual(inactive["last_error"], main.slot_rebase.CHANGED)
        button = self.fake_bot.messages[-1][2].inline_keyboard[0][0].callback_data
        self.assertLessEqual(len(button.encode()), 64)
        msg = SimpleNamespace(chat=SimpleNamespace(type="private"), text=f"/slot_debug 5937 {row['id']}")
        cb = SimpleNamespace(message=msg, from_user=SimpleNamespace(id=700001), data=button, answer=AsyncMock())

        def click():
            asyncio.run(main.fbo_slot_callback(cb, None))

        def active():
            return [r for r in main.list_fbo_slot_requests(700001, active_only=True) if r["invoice_id"] == 990744]

        async def double_click():
            await asyncio.gather(main.fbo_slot_callback(cb, None), main.fbo_slot_callback(cb, None))

        with patch.object(main, "FBO_BOOKING_ENABLED", True), patch.object(main, "has_active_subscription", return_value=True), \
                patch.object(main, "answer_message", new_callable=AsyncMock) as send:
            with patch.object(main, "upsert_from_message", return_value=700001), patch.object(main, "owner_only", return_value=True):
                asyncio.run(main.slot_debug(msg))
                self.assertIn("Резерв изменён вне бота", send.await_args.args[1])
                cb.data = send.await_args.kwargs["reply_markup"].inline_keyboard[0][0].callback_data
                self.assertTrue(cb.data.endswith(":check"))
            click()
            self.assertFalse(active())
            self.assertEqual(send.await_args.kwargs["reply_markup"].inline_keyboard[0][0].callback_data, button)
            cb.data = button
            fake.initial_reservation = _slot(days_ahead=11)
            click()
            self.assertFalse(active())
            cb.data = send.await_args.kwargs["reply_markup"].inline_keyboard[0][0].callback_data
            self.assertNotEqual(cb.data, button)
            cb.from_user.id = 700002
            click()
            self.assertFalse(active())
            cb.from_user.id = 700001
            with patch.object(main, "_fbo_seller_access_active", return_value=False):
                click()
                self.assertFalse(active())
            asyncio.run(double_click())
            self.assertEqual(len(active()), 1)
            resumed = active()[0]
            self.assertTrue(main._same_fbo_window(main._fbo_original_slot(resumed), fake.initial_reservation))
            self.assertEqual(resumed["time_from"], row["time_from"])
            self.assertEqual(resumed["time_to"], row["time_to"])
            self.assertTrue(resumed["rolling_week"])
            with main.db.connect() as conn:
                audit = conn.execute(
                    "SELECT details_json FROM fbo_slot_audit WHERE request_id=? AND action='search_created'",
                    (resumed["id"],),
                ).fetchone()
            self.assertEqual(main.json.loads(audit["details_json"])["restart_from"], row["id"])
            self.assertEqual(main.get_fbo_slot_request(row["id"])["status"], "failed")
            main.cancel_fbo_slot_request(resumed["id"], 700001)
            click()
            self.assertFalse(active())
        self.assertEqual(fake.set_calls, 0)

    def test_rebase_blocks_invalid_reservations(self):
        from types import SimpleNamespace
        from unittest.mock import AsyncMock, patch

        row = _new_request(990745, mode="earlier", original_slot=_slot(days_ahead=24))
        main.FBO_BOOKING_LIVE_ENABLED = True
        fake = FakeCabinet(initial_reservation=_slot(days_ahead=12))
        main._FBO_CABINET_CLIENT = fake
        asyncio.run(main._process_fbo_slot_request(row))
        button = self.fake_bot.messages[-1][2].inline_keyboard[0][0].callback_data
        msg = SimpleNamespace(chat=SimpleNamespace(type="private"))
        cb = SimpleNamespace(message=msg, from_user=SimpleNamespace(id=700001), data=button, answer=AsyncMock())
        good = asyncio.run(fake.get_invoice(5937, row["invoice_id"]))
        with patch.object(main, "FBO_BOOKING_ENABLED", True), patch.object(main, "has_active_subscription", return_value=True), \
                patch.object(main, "answer_message", new_callable=AsyncMock):
            for bad in (dict(good, shopId=555), dict(good, id=1), dict(good, stock={"id": 3, "poolSource": "FBO"}),
                        dict(good, invoiceStatus={"value": "CANCELLED"}), dict(good, invoiceStatus=None), dict(good, timeSlotReservation=None),
                        dict(good, timeSlotReservation={"timeFrom": 123}), dict(good, timeSlotReservation=_slot(days_ahead=-2))):
                fake.get_invoice = AsyncMock(return_value=bad)
                asyncio.run(main.fbo_slot_callback(cb, None))
                self.assertFalse([r for r in main.list_fbo_slot_requests(700001, active_only=True) if r["invoice_id"] == 990745])
            main.update_fbo_slot_request(row["id"], write_attempts=1)
            fake.get_invoice = AsyncMock(return_value=good)
            asyncio.run(main.fbo_slot_callback(cb, None))
            fake.get_invoice.assert_not_awaited()
        self.assertEqual(fake.set_calls, 0)

    def test_rebase_offer_uses_tashkent_and_rejects_expired_fixed_search(self):
        row = _new_request(990746, mode="earlier", original_slot=_slot(days_ahead=20))
        day = "2026-12-10"
        when = datetime(2026, 12, 27, 19, 1, tzinfo=timezone.utc)
        slot = {"timeFrom": "2027-01-20T09:00:00+05:00", "timeTo": "2027-01-20T21:00:00+05:00"}
        old = dict(row, status="failed", last_window_start=day, date_from=day, date_to=day)
        self.assertIsNone(main.slot_rebase.offer(old, slot, when, False, ""))
        offer = main.slot_rebase.offer(dict(old, rolling_week=1), slot, when, True, "20.01.2027")
        self.assertEqual(offer.first.isoformat(), "2026-12-28")
        self.assertEqual(offer.last.isoformat(), "2027-01-03")
        self.assertIn("Tasdiqlasangiz", offer.text)
        main.cancel_fbo_slot_request(row["id"], 700001)

    def test_move_during_slot_recheck_is_not_overwritten(self):
        target = _slot(days_ahead=1)
        original = _slot(days_ahead=12)
        manual = _slot(days_ahead=10)
        row = _new_request(990747, mode="earlier", original_slot=original, criteria_slot=target)
        class ManualMove(FakeCabinet):
            reads = 0

            async def get_time_slots(self, *args):
                self.reads += 1
                if self.reads == 2:
                    self.initial_reservation = manual
                return [target]

        main.FBO_BOOKING_LIVE_ENABLED = True
        fake = ManualMove(initial_reservation=original)
        main._FBO_CABINET_CLIENT = fake
        asyncio.run(main._process_fbo_slot_request(row))
        self.assertEqual(fake.set_calls, 0)
        self.assertEqual(fake.reads, 2)
        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["last_error"], main.slot_rebase.CHANGED)
        self.assertEqual(latest["write_attempts"], 0)

    def test_changed_reserve_after_conflict_prevents_second_write(self):
        original = _slot(days_ahead=12)
        row = _new_request(990748, mode="earlier", original_slot=original)
        class Conflict(FakeCabinet):
            async def set_time_slot(self, *args, **kwargs):
                self.set_calls += 1
                self.initial_reservation = _slot(days_ahead=9)
                raise SlotUnavailableError(409, "occupied")

        main.FBO_BOOKING_LIVE_ENABLED = True
        fake = Conflict(slots=[_slot(9), _slot(10)], initial_reservation=original)
        main._FBO_CABINET_CLIENT = fake
        asyncio.run(main._process_fbo_slot_request(row))
        self.assertEqual(fake.set_calls, 1)
        self.assertEqual(main.get_fbo_slot_request(row["id"])["last_error"], main.slot_rebase.CHANGED)

    def test_recheck_timeout_does_not_count_as_write(self):
        from unittest.mock import AsyncMock
        original = _slot(days_ahead=12)
        row = _new_request(990749, mode="earlier", original_slot=original)
        main.FBO_BOOKING_LIVE_ENABLED = True
        fake = FakeCabinet(slots=[_slot()], initial_reservation=original)
        good = asyncio.run(fake.get_invoice(5937, row["invoice_id"]))
        fake.get_invoice = AsyncMock(side_effect=[good, TimeoutError()])
        main._FBO_CABINET_CLIENT = fake
        asyncio.run(main._process_fbo_slot_request(row))
        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(fake.set_calls, 0)
        self.assertEqual(latest["status"], "searching")
        self.assertEqual(latest["write_attempts"], 0)
        main.cancel_fbo_slot_request(row["id"], 700001)

    def test_ambiguous_reschedule_write_is_not_repeated(self) -> None:
        target = _slot(9, days_ahead=1)
        original = _slot(9, days_ahead=3)
        row = _new_request(
            82004,
            mode="earlier",
            original_slot=original,
            criteria_slot=target,
        )
        fake = FakeCabinet(
            slots=[target],
            initial_reservation=original,
            write_error=CabinetApiError(
                0,
                "network timeout",
                code="network_error",
                retryable=True,
            ),
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake

        asyncio.run(main._process_fbo_slot_request(row))
        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "verification_required")
        self.assertEqual(latest["write_attempts"], 1)
        self.assertEqual(fake.set_calls, 1)

        asyncio.run(main._process_fbo_slot_request(latest))
        self.assertEqual(fake.set_calls, 1)

    def test_earlier_mode_requires_durable_original_reservation(self) -> None:
        with self.assertRaisesRegex(ValueError, "original slot"):
            _new_request(82005, mode="earlier")

    def test_definitive_conflict_tries_next_returned_slot_immediately(self) -> None:
        first = _slot(9, days_ahead=1)
        second = _slot(10, days_ahead=1)
        original = _slot(9, days_ahead=3)
        row = _new_request(
            82006,
            mode="earlier",
            original_slot=original,
            criteria_slot=first,
        )
        fake = FakeCabinet(
            slots=[first, second],
            initial_reservation=original,
            verify_booking=True,
            write_errors=[
                SlotUnavailableError(
                    409,
                    "slot already taken",
                    code="slot_unavailable",
                ),
                None,
            ],
        )
        main.FBO_BOOKING_LIVE_ENABLED = True
        main._FBO_CABINET_CLIENT = fake

        asyncio.run(main._process_fbo_slot_request(row))

        latest = main.get_fbo_slot_request(row["id"])
        self.assertEqual(latest["status"], "booked")
        self.assertEqual(fake.set_calls, 2)
        self.assertEqual(
            main._fbo_selected_slot(latest)["timeFrom"],
            second["timeFrom"],
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
