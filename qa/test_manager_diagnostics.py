import os
import sqlite3
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock, patch

from cryptography.fernet import Fernet

from app.admin_navigation import NEW_ACTIONS, build_admin_keyboard
from app.manager_diagnostics import manager_failure, probe
from uzum_cabinet import CabinetApiError, UzumCabinetClient


# Standalone collection must never use a developer's seller database or session.
_test_dir = tempfile.TemporaryDirectory()
with patch.dict(os.environ, {
    "TELEGRAM_BOT_TOKEN": "123456789:" + "A" * 35,
    "DB_PATH": os.path.join(_test_dir.name, "test.db"),
    "ENCRYPTION_KEY": Fernet.generate_key().decode(),
    "FBO_CABINET_ACCESS_TOKEN": "",
    "FBO_CABINET_REFRESH_TOKEN": "",
}):
    import main


class ManagerDiagnosticsTests(unittest.IsolatedAsyncioTestCase):
    async def test_visibility_and_target(self):
        cabinet = AsyncMock()
        cabinet.get_shops.return_value = {"payload": {"shops": [{"shopId": "12"}, {"id": 7}]}}
        report = await probe(cabinet, {12, 15}, 7, "ru")
        cabinet.get_shops.assert_awaited_once_with()
        self.assertIn("1 из 2", report)
        self.assertIn("Shop ID 7 · виден", report)
        self.assertIn("Нет в ответе Uzum · 15", report)

    async def test_no_session_or_bad_format(self):
        self.assertIn("не загружена", await probe(None, set(), None, "ru"))
        cabinet = AsyncMock()
        cabinet.get_shops.return_value = {"error": "secret"}
        report = await probe(cabinet, {7}, 7, "ru")
        self.assertIn("не распознан", report)
        self.assertNotIn("secret", report)

    async def test_status_and_redaction(self):
        for code in (401, 403, 429, 503):
            for lang in ("ru", "uz"):
                cabinet = AsyncMock()
                cabinet.get_shops.side_effect = CabinetApiError(code, "private-data")
                result = await probe(cabinet, set(), None, lang)
                self.assertIn(str(code), result)
                self.assertNotIn("private-data", result)
                self.assertNotIn("Обновите API", manager_failure(code, lang))
        self.assertIn("менеджера", manager_failure(401, "ru"))
        self.assertIn("menejer", manager_failure(401, "uz"))

    def test_button_permission(self):
        label = "🩺 Сессия менеджера"
        self.assertEqual(NEW_ACTIONS[label].handler, "manager_health_admin")
        for allowed in (True, False):
            grants = {"users.view"}
            if allowed:
                grants.add("connections.view")
            menu = build_admin_keyboard("ru", grants, "connections")
            self.assertEqual(any(b.text == label for row in menu.keyboard for b in row), allowed)

    async def test_partial_data_does_not_imply_missing_shop(self):
        cabinet = AsyncMock()
        cabinet.get_shops.return_value = {"shops": [{"id": 2}], "total": 3}
        report = await probe(cabinet, {7}, 7, "ru")
        self.assertIn("неполный", report)
        self.assertNotIn("Shop ID 7", report)

    async def test_manager_401_after_personal_success(self):
        cabinet = AsyncMock()
        cabinet.get_shops.side_effect = CabinetApiError(401, "private-data")
        reply = AsyncMock()
        status = Mock()
        with patch.multiple(
            main, upsert_from_message=lambda _: 11, get_user_language=lambda _: "ru",
            subscription_access_level=lambda _: "paid", STAFF_CONNECT_ENABLED=True,
            FBO_SERVICE_PHONE="test", get_fbo_cabinet_client=lambda: cabinet,
            save_staff_shop_status=status, _saved_user_token=lambda _: "test",
            UzumClient=Mock(), _verify_openapi_shop_access=AsyncMock(),
            answer_message=reply, menu_for_message=lambda _: None,
        ):
            await main.connect_shop_by_staff(object(), "123")
        status.assert_called_with(11, 123, "verification_failed", "manager_unauthorized")
        self.assertIn("служебного менеджера", reply.await_args.args[1])
        self.assertNotIn("private-data", reply.await_args.args[1])

    async def test_no_calls_outside_private_admin_chat(self):
        client = Mock()
        for private, permitted in [(False, True), (True, False)]:
            message = SimpleNamespace(chat=SimpleNamespace(type="private" if private else "group"))
            with patch.multiple(
                main, upsert_from_message=lambda _: 11, has_admin_permission=lambda *_: permitted,
                tr_user=lambda *_: "denied", answer_message=AsyncMock(), get_fbo_cabinet_client=client,
            ):
                await main.manager_health_admin(message)
        client.assert_not_called()

    async def test_admin_command_uses_requested_shop_and_session_time(self):
        conn = sqlite3.connect(":memory:")
        self.addCleanup(conn.close)
        conn.executescript("""
            CREATE TABLE shops (telegram_id, shop_id);
            CREATE TABLE shop_connection_modes (telegram_id, shop_id, mode);
            CREATE TABLE fbo_cabinet_session (id, last_refresh_at);
            INSERT INTO shops VALUES (1, 5);
            INSERT INTO shop_connection_modes VALUES (1, 5, 'manager');
            INSERT INTO fbo_cabinet_session VALUES (1, '2026-12-15T03:00:00+00:00');
        """)
        cabinet = AsyncMock()
        cabinet.get_shops.return_value = [{"shopId": 42}]
        reply = AsyncMock()
        message = SimpleNamespace(chat=SimpleNamespace(type="private"), text="/manager_health 42")
        with patch.multiple(
            main, upsert_from_message=lambda _: 11, has_admin_permission=lambda *_: True,
            get_user_language=lambda _: "ru", get_fbo_cabinet_client=lambda: cabinet,
            db=SimpleNamespace(connect=lambda: conn), answer_message=reply,
            admin_menu_for_user=lambda *_: None,
        ):
            await main.manager_health_admin(message)
        report = reply.await_args.args[1]
        self.assertIn("Shop ID 42 · виден", report)
        self.assertIn("15.12.2026 08:00", report)
        self.assertIn("0 из 1", report)

    async def test_rejected_refresh_preserves_real_status_but_no_secrets(self):
        for status in (400, 401, 403):
            client = UzumCabinetClient("test-access", "test-refresh")
            with patch.object(client, "_open_async", AsyncMock(side_effect=[
                CabinetApiError(401, "initial"), CabinetApiError(status, "private-data", code="secret-code"),
            ])):
                report = await probe(client, set(), None, "ru")
            self.assertIn(f"HTTP {status}", report)
            self.assertIn("обновление", report)
            self.assertNotIn("secret", report)
            self.assertNotIn("private-data", report)

    async def test_after_refresh_and_malformed(self):
        for payload, expected in [
            ({"access_token": "replacement"}, "Повторный запрос"),
            ({}, "нет пригодного"),
        ]:
            client = UzumCabinetClient("test-access", "test-refresh")
            with patch.object(client, "_open_async", AsyncMock(side_effect=[
                CabinetApiError(401, "first"), payload, CabinetApiError(401, "again"),
            ])):
                report = await probe(client, set(), None, "ru")
            self.assertIn(expected, report)

    async def test_monitor_deduplicates_owner_notice_and_ignores_429(self):
        conn = sqlite3.connect(":memory:")
        conn.row_factory = sqlite3.Row
        self.addCleanup(conn.close)
        conn.executescript("""
            CREATE TABLE fbo_cabinet_session(id, last_error, auth_notice_at, updated_at);
            INSERT INTO fbo_cabinet_session(id) VALUES(1);
        """)
        client = AsyncMock()
        send = AsyncMock()
        with patch.multiple(
            main, db=SimpleNamespace(connect=lambda: conn), all_owner_ids=lambda: {11},
            get_fbo_cabinet_client=lambda: client, send_bot_message=send,
        ):
            client.get_shops.side_effect = CabinetApiError(429, "limited")
            await main._manager_session_check_once()
            send.assert_not_awaited()
            client.get_shops.side_effect = CabinetApiError(401, "private", code="hidden")
            await main._manager_session_check_once()
            await main._manager_session_check_once()
        send.assert_awaited_once()
        self.assertEqual(send.await_args.args[0], 11)
        self.assertIn("/manager_health", send.await_args.args[1])
        self.assertNotIn("hidden", send.await_args.args[1])
