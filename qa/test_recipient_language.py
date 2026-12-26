"""R136: language isolation across messages, caches, buttons and delivery."""

from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "qa/stubs"))
sys.path.insert(1, str(ROOT))
TEMP = tempfile.TemporaryDirectory()
os.environ.setdefault(
    "TELEGRAM_BOT_TOKEN", "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi"
)
os.environ.setdefault("ENCRYPTION_KEY", "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA=")
os.environ.setdefault("DB_PATH", str(Path(TEMP.name) / "locale.db"))
os.environ.setdefault("FBO_BOOKING_LIVE_ENABLED", "0")

import main
from app.business_profit import _format_profit_bridge_lines
from app.runtime_translation import translate_runtime_text_to_uz as translate
from uzum_client import UzumClient


def message(user_id=936001, *, sender_id=None):
    return SimpleNamespace(
        chat=SimpleNamespace(id=user_id, type="private"),
        from_user=SimpleNamespace(
            id=sender_id or user_id, is_bot=sender_id is not None
        ),
        text="/sales",
        answer=AsyncMock(),
        edit_text=AsyncMock(),
    )


class RecipientLanguageTests(unittest.IsolatedAsyncioTestCase):
    async def test_language_screen_is_read_only_and_invalid_callback_cannot_reset_it(
        self,
    ):
        for lang in ("ru", "uz"):
            msg = message()
            with (
                patch.object(main, "upsert_from_message", return_value=936001),
                patch.object(main, "get_user_language", return_value=lang),
                patch.object(main, "set_user_language") as change,
            ):
                await main.language_command(msg)
                callback = SimpleNamespace(
                    from_user=msg.from_user,
                    message=msg,
                    data="set_lang:unknown",
                    answer=AsyncMock(),
                )
                await main.set_language_callback(callback)
            change.assert_not_called()
            self.assertIn(
                "Текущий язык" if lang == "ru" else "Joriy til",
                msg.answer.await_args.args[0],
            )
            self.assertTrue(callback.answer.await_args.kwargs["show_alert"])

    def test_group_chat_is_never_used_as_a_private_user(self):
        msg = message()
        msg.chat = SimpleNamespace(id=-936100, type="group")
        self.assertEqual(main._message_user_id(msg), 936001)
        msg.from_user.is_bot = True
        self.assertIsNone(main._message_user_id(msg))

    async def test_fbo_delivery_uses_current_recipient_language(self):
        row = {
            "id": 936010,
            "telegram_id": 936001,
            "shop_id": 936100,
            "event_type": "fbo_acceptance",
            "event_key": "qa:fbo:lang",
            "payload_json": json.dumps(
                {"summary": {"outcome": "accepted"}, "lang": "uz"}
            ),
        }
        with (
            patch.object(main, "_claim_pending_notifications", return_value=[row]),
            patch.object(main, "_user_has_shop", return_value=True),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "main_menu_for_user", return_value=None),
            patch.object(main, "telegram_delivery_allowed", return_value=True),
            patch.object(main, "feature_access_allowed", return_value=True),
            patch.object(
                main,
                "build_fbo_acceptance_notification",
                return_value="Приёмка завершена",
            ) as render,
            patch.object(main, "send_bot_message", new=AsyncMock()) as send,
            patch.object(main, "_mark_notification_sent") as sent,
            patch.object(main.asyncio, "sleep", new=AsyncMock()),
        ):
            await main._deliver_pending_notifications()
        self.assertEqual(render.call_args.kwargs["lang"], "ru")
        self.assertFalse(send.await_args.kwargs["auto_translate"])
        sent.assert_called_once_with(936010)

    async def test_all_notification_status_screens_use_whole_uzbek_text(self):
        for handler in (
            main.notify_status,
            main.sales_notify_status,
            main.stock_change_notify_status,
        ):
            msg = message()
            with (
                patch.object(main, "upsert_from_message", return_value=936001),
                patch.object(main, "get_user_language", return_value="uz"),
                patch.object(
                    main,
                    "require_connection",
                    return_value=(936001, SimpleNamespace(), 936100),
                ),
                patch.object(main, "product_setting_enabled", return_value=True),
                patch.object(
                    main, "connected_shop_ids_for_user", return_value=[936100]
                ),
                patch.object(
                    main, "fbs_order_watch_scopes_initialized", return_value=True
                ),
                patch.object(main, "_watch_is_initialized", return_value=True),
                patch.object(main, "_load_stock_watch_snapshot", return_value={}),
                patch.object(main, "menu_for_message", return_value=None),
            ):
                await handler(msg)
            self.assertNotRegex(msg.answer.await_args.args[0], r"[А-Яа-яЁё]")
            self.assertIn("936100", msg.answer.await_args.args[0])

    def test_incomplete_fallback_never_creates_a_hybrid_sentence(self):
        self.assertEqual(translate("Сводка магазина"), "Сводка магазина")
        self.assertEqual(
            translate("Ошибка: непредвиденная ситуация"),
            "Ошибка: непредвиденная ситуация",
        )
        self.assertEqual(translate("Магазины: 4"), "Do‘konlar: 4")

    def test_callback_message_menu_uses_private_recipient_not_bot(self):
        with (
            patch.object(
                main,
                "get_user_language",
                side_effect=lambda uid: "ru" if uid == 936001 else "uz",
            ),
            patch.object(main, "_user_has_uzum_connection", return_value=False),
            patch.object(main, "is_admin", return_value=False),
        ):
            callback_message = message(sender_id=936999)
            self.assertEqual(main._message_user_id(callback_message), 936001)
            menu = main.menu_for_message(callback_message)
            self.assertIn("Язык", str(menu.keyboard[2][0].text))
            labels = " ".join(
                button.text
                for row in main.sales_menu_for_message(callback_message).keyboard
                for button in row
            )
            self.assertNotIn("Savdo", labels)
            self.assertIn("Сегодня", labels)

    async def test_expense_cache_does_not_reuse_another_language(self):
        ru = UzumClient("synthetic-shared-key", language="ru")
        uz = UzumClient("synthetic-shared-key", language="uz")

        async def load(client, *args, **kwargs):
            return [
                {
                    "id": 1,
                    "name": "Saqlash" if client.language == "uz" else "Хранение",
                    "amount": 100,
                }
            ]

        with (
            patch.dict(main._UZUM_EXPENSE_CACHE, {}, clear=True),
            patch.dict(main._UZUM_EXPENSE_LOCKS, {}, clear=True),
            patch.object(
                main, "_load_uzum_expense_rows_attempt", side_effect=load
            ) as fetch,
            patch.object(
                main, "summarize_expenses", side_effect=lambda rows: {"rows": rows}
            ),
        ):
            first = await main.load_uzum_expense_summary(uz, 936100, 100000, 200000)
            second = await main.load_uzum_expense_summary(ru, 936100, 100000, 200000)
            third = await main.load_uzum_expense_summary(ru, 936100, 100000, 200000)
        self.assertEqual(first["rows"][0]["name"], "Saqlash")
        self.assertEqual(second["rows"][0]["name"], "Хранение")
        self.assertEqual(third, second)
        self.assertEqual(fetch.await_count, 2)

    def test_native_finance_money_does_not_depend_on_send_wrapper(self):
        for lang, currency in (("ru", "сум"), ("uz", "so‘m")):
            self.assertEqual(
                main._finance_metric_text(
                    {"value": 1234}, "value", "complete", lang=lang
                ),
                f"1 234 {currency}",
            )
            self.assertEqual(
                main._optional_money_text(1234, lang=lang), f"1 234 {currency}"
            )
            summary = {
                "shop_id": 936100,
                "positions": 1,
                "orders": 1,
                "units": 1,
                "revenue": 1234,
            }
            rendered = main.build_sales_digest_message(summary, lang=lang)
            if lang == "uz":
                self.assertNotRegex(rendered, r"[А-Яа-яЁё]")
        bridge = "\n".join(
            _format_profit_bridge_lines(
                {"net_profit": 10, "calculation_revenue": 1234}, lang="uz"
            )
        )
        self.assertNotRegex(bridge, r"[А-Яа-яЁё]")

    async def test_paged_list_first_and_next_page_preserve_product_names(self):
        msg = message(sender_id=936999)
        items = ["Магазин"] * 11
        with (
            patch.object(
                main,
                "get_user_language",
                side_effect=lambda uid: "uz" if uid == 936001 else "ru",
            ),
            patch.object(main, "has_active_subscription", return_value=True),
            patch.dict(main._paged_list_cache, {}, clear=True),
        ):
            await main.send_paginated_list(
                msg, kind="test", title="Tovarlar", items=items, page_size=5
            )
            session = main._paged_list_cache.get((936001, "test"))
            self.assertIsNotNone(session)
            self.assertEqual(session["lang"], "uz")
            self.assertIn("Магазин", msg.answer.await_args.args[0])
            self.assertNotIn("Do‘kon", msg.answer.await_args.args[0])
            callback = SimpleNamespace(
                from_user=SimpleNamespace(id=936001),
                message=msg,
                data="pglist:test:1",
                answer=AsyncMock(),
            )
            await main.paged_list_callback(callback)
            self.assertIn("Магазин", msg.edit_text.await_args.args[0])
            self.assertIn("Sahifa:", msg.edit_text.await_args.args[0])

    async def test_native_sale_delivery_keeps_customer_product_name(self):
        payload = {
            "item": {
                "id": 1,
                "orderId": 2,
                "productTitle": "Магазин",
                "quantity": 1,
                "price": 1234,
            }
        }
        row = {
            "id": 936010,
            "telegram_id": 936001,
            "shop_id": 936100,
            "event_type": "sale",
            "event_key": "qa:lang",
            "payload_json": json.dumps(payload),
        }
        bot = SimpleNamespace(send_message=AsyncMock())
        with (
            patch.object(main, "_claim_pending_notifications", return_value=[row]),
            patch.object(main, "_user_has_shop", return_value=True),
            patch.object(main, "bot", bot),
            patch.object(main, "get_user_language", return_value="uz"),
            patch.object(main, "main_menu_for_user", return_value=None),
            patch.object(main, "telegram_delivery_allowed", return_value=True),
            patch.object(main, "feature_access_allowed", return_value=True),
            patch.object(main, "get_sales_notification_mode", return_value="instant"),
            patch.object(main, "_mark_notification_sent") as sent,
            patch.object(main.asyncio, "sleep", new=AsyncMock()),
        ):
            await main._deliver_pending_notifications()
        sent.assert_called_once_with(936010)
        text = bot.send_message.await_args.args[1]
        self.assertIn("<b>Магазин</b>", text)
        self.assertIn("Yangi savdo", text)
        self.assertNotIn(" сум", text)

    def test_subscription_digest_and_buttons_use_recipient_language(self):
        rows = [
            {"id": 1, "telegram_id": 936002, "username": "seller", "milestone": "d1"}
        ]
        text = main.build_subscription_action_digest(rows, 1, lang="uz")
        markup = main.subscription_queue_markup(rows, lang="uz")
        self.assertNotRegex(text, r"[А-Яа-яЁё]")
        for buttons in markup.inline_keyboard:
            for button in buttons:
                self.assertNotRegex(button.text, r"[А-Яа-яЁё]")
        self.assertIn(
            "Контроль подписок",
            main.build_subscription_action_digest(rows, 1, lang="ru"),
        )

    async def test_sales_and_dashboard_render_whole_uzbek_templates(self):
        stats = {
            "revenue": 100,
            "revenue_complete": True,
            "units": 1,
            "units_complete": True,
            "active_rows": 1,
            "rows_complete": True,
            "avg": 100,
            "cancelled": 0,
            "rows": 1,
        }
        for handler in (main.sales, main.dashboard):
            msg = message()
            with (
                patch.object(main, "get_user_language", return_value="uz"),
                patch.object(
                    main,
                    "require_connection",
                    return_value=(936001, SimpleNamespace(), 936100),
                ),
                patch.object(main, "_sales_period_stats", return_value=(stats, {})),
                patch.object(
                    main,
                    "_orders_counts_for_days",
                    return_value={
                        "CREATED": 1,
                        "PACKING": 0,
                        "COMPLETED": 1,
                        "CANCELED": 0,
                    },
                ),
                patch.object(main, "load_sku_rows", return_value=[]),
                patch.object(main, "menu_for_message", return_value=None),
                patch.object(main, "sales_menu_for_message", return_value=None),
                patch.object(main, "send_api_error", new=AsyncMock()) as error,
            ):
                await handler(msg)
            error.assert_not_awaited()
            self.assertGreater(msg.answer.await_count, 0)
            for call in msg.answer.await_args_list:
                self.assertNotRegex(call.args[0], r"[А-Яа-яЁё]")


if __name__ == "__main__":
    unittest.main()
