import unittest
from unittest.mock import AsyncMock

from app.admin_navigation import NEW_ACTIONS, build_admin_keyboard
from app.manager_diagnostics import manager_failure, probe
from uzum_cabinet import CabinetApiError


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
