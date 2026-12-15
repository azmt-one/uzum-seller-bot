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


class CompactWatchTests(unittest.IsolatedAsyncioTestCase):
    def test_compact_navigation(self):
        for lang in ("RU", "UZ"):
            for section in ("SALES", "SALES_MORE", "STOCK", "REPORT"):
                menu = getattr(main, f"{section}_MENU_{lang}")
                self.assertLessEqual(len(menu.keyboard), 4)
                self.assertTrue(any(b.text.startswith("🏠") for b in menu.keyboard[-1]))
            stock = getattr(main, f"STOCK_MENU_{lang}")
            labels = [b.text for row in stock.keyboard for b in row]
            for icon in ("🧭", "🧪", "📑"):
                self.assertTrue(any(label.startswith(icon) for label in labels))

    async def test_one_snapshot_for_two_users_and_one_cancellation(self):
        group = {"shop_id": 33, "telegram_ids": [1, 2], "uzum_token_encrypted": "fake"}
        row = {"orderId": 111, "amount": 1, "cancelled": 1, "status": "CANCELLED"}
        fetch = AsyncMock(return_value=([row, row], None, "test"))
        enqueue = Mock()
        with patch.multiple(
            main,
            connected_watch_groups=Mock(return_value=[group]),
            _watcher_access_is_paused=Mock(return_value=False),
            _watcher_access_resume=Mock(),
            cipher=Mock(),
            _uzum_client_for_group=Mock(),
            _load_finance_watch_state=Mock(return_value={}),
            _watch_is_initialized=Mock(return_value=True),
            get_sales_notification_mode=Mock(return_value="instant"),
            _load_finance_range_flexible=fetch,
            has_active_subscription=Mock(return_value=True),
            product_setting_enabled=lambda uid, key: uid == 1,
            _save_dashboard_sales_cache=Mock(),
            _save_finance_watch_rows=Mock(),
            _enqueue_notification=enqueue,
            _deliver_pending_notifications=AsyncMock(),
        ):
            await main.check_new_sales_once()
        fetch.assert_awaited_once()
        self.assertEqual([c.args[:3] for c in enqueue.call_args_list if c.args[0] == "cancel"],
                         [("cancel", 1, 33)])
