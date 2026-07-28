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
from uzum_cabinet import CabinetApiError  # noqa: E402


def _slot(hour: int = 9) -> dict[str, int]:
    start = datetime.now(timezone.utc).astimezone(main.UZT).replace(
        hour=hour,
        minute=0,
        second=0,
        microsecond=0,
    )
    if start <= datetime.now(main.UZT) + timedelta(hours=1):
        start += timedelta(days=1)
    end = start + timedelta(hours=1)
    return {
        "timeFrom": int(start.timestamp() * 1000),
        "timeTo": int(end.timestamp() * 1000),
    }


def _new_request(invoice_id: int, *, mode: str = "notify") -> dict[str, Any]:
    selected = _slot()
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
        read_error: Exception | None = None,
    ) -> None:
        self.slots = list(slots or [])
        self.verify_booking = verify_booking
        self.write_error = write_error
        self.read_error = read_error
        self.get_invoice_calls = 0
        self.set_calls = 0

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
        if self.verify_booking and self.set_calls:
            invoice["timeSlotReservation"] = dict(self.slots[0])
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
        if self.write_error is not None:
            raise self.write_error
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
        self.original_client = main._FBO_CABINET_CLIENT
        self.original_paid = main.has_paid_subscription
        self.original_seller_client = main.get_uzum_for_user
        self.original_has_shop = main._fbo_user_has_shop
        self.fake_bot = FakeBot()
        main.bot = self.fake_bot
        main.has_paid_subscription = lambda telegram_id: True
        main.get_uzum_for_user = lambda telegram_id: object()
        main._fbo_user_has_shop = lambda telegram_id, shop_id: True

    def tearDown(self) -> None:
        main.bot = self.original_bot
        main.FBO_BOOKING_LIVE_ENABLED = self.original_live
        main._FBO_CABINET_CLIENT = self.original_client
        main.has_paid_subscription = self.original_paid
        main.get_uzum_for_user = self.original_seller_client
        main._fbo_user_has_shop = self.original_has_shop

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


if __name__ == "__main__":
    unittest.main(verbosity=2)
