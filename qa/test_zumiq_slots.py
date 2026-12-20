import os
import tempfile
import unittest
from unittest.mock import AsyncMock, Mock, patch

from cryptography.fernet import Fernet


_test_dir = tempfile.TemporaryDirectory()
with patch.dict(os.environ, {
    "TELEGRAM_BOT_TOKEN": "123456789:" + "A" * 35,
    "DB_PATH": os.path.join(_test_dir.name, "test.db"),
    "ENCRYPTION_KEY": Fernet.generate_key().decode(),
    "FBO_CABINET_ACCESS_TOKEN": "",
    "FBO_CABINET_REFRESH_TOKEN": "",
}):
    import main


from datetime import date, time, timezone
import runpy
from pathlib import Path
Database = runpy.run_path(str(Path(__file__).resolve().parents[1] / "db.py"))["Database"]
from uzum_cabinet import filter_time_slots


class SlotAccuracyTests(unittest.IsolatedAsyncioTestCase):
    def test_exact_window(self):
        day = date(2035, 1, 1)
        slot = {"timeFrom": "2035-01-01T10:00:00Z", "timeTo": "2035-01-01T11:00:00Z"}
        shifted = dict(slot, timeTo="2035-01-01T11:30:00Z")
        invalid = dict(slot, timeTo=slot["timeFrom"])
        self.assertTrue(main._same_fbo_window(slot, slot))
        self.assertFalse(main._same_fbo_window(slot, shifted))
        self.assertFalse(main._same_fbo_window(slot, {}))
        self.assertEqual(filter_time_slots([invalid, shifted, slot], date_from=day,
            date_to=day, time_from=time(8), time_to=time(11), local_tz=timezone.utc), [slot])
        self.assertNotEqual(main._fbo_offer_key({"selected_slot_json": "a"}),
                            main._fbo_offer_key({"selected_slot_json": "b"}))

    def test_selection_survives_refresh(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(os.path.join(tmp, "shops.db"))
            db.upsert_user(10)
            shops = [{"id": n, "title": str(n)} for n in range(1, 33)]
            db.save_connection(10, "example", shops)
            db.set_default_shop_id(10, 32)
            self.assertEqual(db.save_connection(10, "example", shops), 32)
            page = main.shop_selection_markup(shops, 32, "ru", 1)
            self.assertEqual(page.inline_keyboard[1][0].callback_data, "shop_select:32")

    async def test_changed_end_no_write(self):
        client = AsyncMock()
        client.get_invoice.return_value = {"id": 2, "status": "CREATED", "stockId": 3, "poolSource": "FBO"}
        slot = {"timeFrom": "2035-01-01T10:00:00+05:00", "timeTo": "2035-01-01T11:00:00+05:00"}
        client.get_time_slots.return_value = [dict(slot, timeTo="2035-01-01T11:30:00+05:00")]
        row = dict(id=1, shop_id=1, telegram_id=1, invoice_id=2, stock_id=3, pool_source="FBO",
                   date_from="2035-01-01", date_to="2035-01-01", time_from="08:00", time_to="12:00")
        with patch.multiple(main, manager_features_enabled_for_shop=Mock(return_value=True),
                _fbo_seller_access_active=Mock(return_value=True), FBO_BOOKING_LIVE_ENABLED=True,
                get_fbo_cabinet_client=Mock(return_value=client), update_fbo_slot_request=Mock(return_value=True),
                get_fbo_slot_request=Mock(return_value=row), audit_fbo_slot_action=Mock()):
            self.assertEqual(await main._execute_fbo_booking(row, slot, actor="auto"), "slot_taken")
        client.set_time_slot.assert_not_awaited()

    async def test_private_debug_is_scoped_and_read_only(self):
        import sqlite3
        from types import SimpleNamespace
        with sqlite3.connect(":memory:") as conn:
            conn.row_factory = sqlite3.Row
            conn.executescript("""
                CREATE TABLE fbo_slot_requests(id, shop_id, invoice_number, mode, status, date_from,
                    date_to, time_from, time_to, attempts, updated_at);
                INSERT INTO fbo_slot_requests VALUES(22, 140090, '1100043683082', 'earlier',
                    'searching','2026-12-16','2026-12-22','00:00','23:59',24824,'today');
                CREATE TABLE fbo_slot_audit(request_id, action, outcome);
                INSERT INTO fbo_slot_audit VALUES(22,'reschedule_conflict','slot_disappeared'),
                    (21,'reschedule_conflict','slot_disappeared');
                CREATE TABLE cabinet_api_audit(shop_id, endpoint, status_code, created_at);
                INSERT INTO cabinet_api_audit VALUES(140090,'/invoice/time-slot/get',429,'2099'),
                    (2,'/invoice/time-slot/get',429,'2099'), (140090,'/invoice/time-slot/set',429,'2099');
            """)
            conn.execute("PRAGMA query_only = ON")
            msg = SimpleNamespace(chat=SimpleNamespace(type="private"), text="/slot_debug 140090 22")
            reply = AsyncMock()
            with patch.multiple(main, upsert_from_message=Mock(return_value=1),
                                owner_only=Mock(return_value=False), answer_message=reply):
                await main.slot_debug(msg)
                reply.assert_not_awaited()
                main.owner_only.return_value = True
                msg.chat.type = "group"
                await main.slot_debug(msg)
                reply.assert_not_awaited()
                msg.chat.type = "private"
                with patch.object(main.db, "connect", return_value=conn):
                    await main.slot_debug(msg)
                output = reply.await_args.args[1]
                self.assertIn("Исчезли при перепроверке 1", output)
                self.assertIn("429 × 1", output)
                self.assertNotIn("1100043683082", main.slot_report(conn, 2, 22))
