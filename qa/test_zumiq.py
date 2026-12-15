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


class ZumiqTests(unittest.IsolatedAsyncioTestCase):
    def test_plans(self):
        for months, amount in [(1, 75000), (3, 200000), (6, 375000)]:
            plan = main.payment_plan(months)
            self.assertEqual((plan["amount"], plan["days"]), (amount, 30 * months))
            for lang in ["ru", "uz"]:
                button = next(row[0] for row in main.payment_plan_markup(lang).inline_keyboard
                              if row[0].callback_data == f"payplan:{months}")
                self.assertIn(button.text, main._plans_text(lang))
                self.assertIn(f"{amount:,}".replace(",", " "), button.text)

    async def test_name_sync(self):
        from app.zumiq_profile import sync_display_name
        bot = AsyncMock()
        bot.get_my_name.return_value.name = "Old"
        await sync_display_name(bot)
        self.assertEqual(bot.set_my_name.await_count, 3)
        bot.get_my_name.return_value.name = "ZUMIQ"
        await sync_display_name(bot)
        self.assertEqual(bot.set_my_name.await_count, 3)
        bot.get_my_name.side_effect = TimeoutError
        await sync_display_name(bot)
