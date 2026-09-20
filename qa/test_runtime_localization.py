"""R134: complete-phrase translation and recipient-language notifications."""

from __future__ import annotations

import ast
import json
import os
import sys
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "qa" / "stubs"))
sys.path.insert(1, str(ROOT))
_TEMP = tempfile.TemporaryDirectory()
os.environ.setdefault("TELEGRAM_BOT_TOKEN", "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi")
os.environ.setdefault("ENCRYPTION_KEY", "qa-localization-only")
os.environ.setdefault("DB_PATH", str(Path(_TEMP.name) / "localization.db"))
os.environ.setdefault("FBO_BOOKING_LIVE_ENABLED", "0")

import main
from app.admin_health_text import build_admin_health_text
from app.connection_notifications import build_connection_admin_notice, connection_subscription_text
from app.runtime_translation import translate_runtime_text_to_uz as translate
from app.runtime_translation_catalog import RU_UZ_PHRASES


class PhraseTranslationTests(unittest.TestCase):
    def test_native_uzbek_literals_in_app_and_main_do_not_contain_russian(self):
        # User data are dynamic. The Russian language selector intentionally
        # keeps its native name; all other UZ literals must remain Uzbek.
        for path in [ROOT / "main.py", *sorted((ROOT / "app").glob("*.py"))]:
            if path.name.startswith("runtime_translation"):
                continue
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                targets = []
                if isinstance(node, ast.IfExp) and ast.unparse(node.test) in {
                    "uz", "lang == 'uz'", "lang != 'ru'", "language == 'uz'",
                }:
                    targets = [node.body]
                elif isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "_t" and len(node.args) == 3:
                    targets = [node.args[2]]
                elif isinstance(node, ast.Dict):
                    targets = [v for k, v in zip(node.keys, node.values) if isinstance(k, ast.Constant) and k.value == "uz"]
                for target in targets:
                    for value in ast.walk(target):
                        if isinstance(value, ast.Constant) and isinstance(value.value, str) and value.value != "🇷🇺 Русский":
                            self.assertNotRegex(value.value, r"[А-Яа-яЁё]", f"{path.name}:{value.lineno}")

    def test_all_catalog_phrases_are_complete_and_idempotent(self):
        for ru, uz in RU_UZ_PHRASES.items():
            with self.subTest(source=ru):
                self.assertEqual(translate(ru), uz)
                self.assertEqual(translate(uz), uz)
                self.assertNotRegex(uz, r"[А-Яа-яЁё]")

    def test_catalog_has_no_duplicate_source_keys(self):
        tree = ast.parse((ROOT / "app/runtime_translation_catalog.py").read_text())
        for node in ast.walk(tree):
            if isinstance(node, ast.Dict):
                keys = [ast.literal_eval(key) for key in node.keys]
                self.assertEqual(len(keys), len(set(keys)))

    def test_stems_never_rewrite_words_identifiers_or_uzbek_suffixes(self):
        for source in (
            "подключения подключения", "сумка сумма суммарный",
            "предсказания днями будней", "секция секретный",
            "суперМагазин Магазинчик ABC_Магазин", "do‘konda so‘mlik soniyada",
            "подключённого подключенного", "штамп штуцер",
        ):
            with self.subTest(source=source):
                self.assertEqual(translate(source), source)

    def test_longer_phrases_win_in_every_catalog_layer(self):
        fixtures = {
            "Этап: <b>1 из 2 полного подключения</b>":
                "Bosqich: <b>To‘liq ulanishning 1-bosqichi (jami 2 ta)</b>",
            "Магазины: 4\nМагазин: 123\nОсновной магазин: 123":
                "Do‘konlar: 4\nDo‘kon: 123\nAsosiy do‘kon: 123",
            "Остаток к выплате: 12 500 сум\nСумма по накладной: 50 000 сум":
                "To‘lovga qoldi: 12 500 so‘m\nYuk xati summasi: 50 000 so‘m",
            "Средняя строка: 5\nВозвратов: 2\nТоваров продано: 3":
                "O‘rtacha savdo: 5\nQaytarilganlar: 2\nSotilgan tovarlar: 3",
            "💰 <b>Продажи за 7 дней</b>": "💰 <b>7 kunlik savdo</b>",
            "Бот уведомит, когда товар впервые опустится до остатка <b>0</b>.":
                "Tovar qoldig‘i birinchi marta <b>0</b> bo‘lganda bot xabar beradi.",
            "Это может занять 20–60 секунд": "Bu 20–60 soniya vaqt olishi mumkin",
            "Проверка каждые: <b>300</b> сек.": "Tekshiruv oralig‘i: <b>300</b> soniya",
        }
        for source, expected in fixtures.items():
            with self.subTest(source=source):
                result = translate(source)
                self.assertEqual(result, expected)
                self.assertEqual(translate(result), result)

    def test_html_attributes_links_commands_codes_and_mentions_are_opaque(self):
        opaque = (
            '<code>Магазин: сум</code>',
            '<pre><code class="language-json">{"Магазин": "подключен"}</code></pre>',
            'https://example.invalid/Магазин?подключен=сум',
            'tg://resolve?domain=подключен',
            '@Магазин', '/Магазин@Магазин', 'Магазин@example.invalid',
        )
        for value in opaque:
            with self.subTest(value=value):
                self.assertEqual(translate("Магазин: " + value), "Do‘kon: " + value)
        source = '<a href="https://example.invalid/Магазин?сум=5">Отзывы</a>'
        self.assertEqual(translate(source), source.replace('>Отзывы<', '>Sharhlar<'))

    def test_numbers_and_technical_statuses_are_unchanged(self):
        source = "Магазин: <code>934501</code>\nSKU: ABC-123\nСтатус: <code>READY</code>\nЦена: 1 234,50 сум"
        result = translate(source)
        self.assertIn("934501", result)
        self.assertIn("ABC-123", result)
        self.assertIn("<code>READY</code>", result)
        self.assertIn("1 234,50 so‘m", result)
        self.assertNotRegex(result, r"[А-Яа-яЁё]")


class ConnectionNoticeTests(unittest.TestCase):
    def notice(self, **kwargs):
        values = dict(
            connection_kind="api_connected", telegram_id=934001,
            first_name="Seller <Test>", username="test_seller",
            shops=[(934501, "Shop & Test")], default_shop_id=934501,
            subscription_text=connection_subscription_text("trial", until="22.09.2026 19:23", lang=kwargs.get("lang", "ru")),
            client_language="ru", full_flow=True,
            now=datetime(2026, 9, 19, 14, 23, tzinfo=timezone.utc),
        )
        values.update(kwargs)
        return build_connection_admin_notice(**values)

    def test_recipient_language_is_independent_of_client_language(self):
        for lang in ("ru", "uz"):
            for client_lang in ("ru", "uz"):
                for kind in ("api_connected", "api_updated", "manager_connected"):
                    with self.subTest(lang=lang, client=client_lang, kind=kind):
                        text = self.notice(lang=lang, client_language=client_lang, connection_kind=kind)
                        self.assertIn(f"<b>{client_lang.upper()}</b>", text)
                        self.assertIn("<code>934501</code>", text)
                        self.assertIn("Seller &lt;Test&gt;", text)
                        self.assertIn("Shop &amp; Test", text)
                        self.assertIn("19.09.2026 19:23", text)
                        if lang == "uz":
                            self.assertNotRegex(text, r"[А-Яа-яЁё]")
                            self.assertIn("Mijoz tili:", text)
                            self.assertIn("Demo muddati:", text)
                            if kind.startswith("api_"):
                                self.assertIn("Bosqich: <b>1/2", text)
                                self.assertIn("Keyingi qadam:", text)
                        else:
                            self.assertIn("Язык клиента:", text)
                            self.assertIn("Демо до", text)
                            self.assertNotIn("Mijoz", text)
                            if kind.startswith("api_"):
                                self.assertIn("Этап: <b>1 из 2", text)
                                self.assertIn("Следующий шаг:", text)

    def test_user_data_is_escaped_but_never_translated(self):
        text = self.notice(lang="uz", first_name="Клиент <i>", shops=[(934501, "Магазин для мам & сумок")])
        self.assertIn("Клиент &lt;i&gt;", text)
        self.assertIn("Магазин для мам &amp; сумок", text)
        self.assertNotIn("uchun мам", text)

    def test_all_subscription_states_have_native_text(self):
        for level in ("paid", "trial", "admin", "pending", "blocked", "expired", "unknown"):
            text = connection_subscription_text(level, until="22.09.2026 19:23", lang="uz")
            self.assertNotRegex(text, r"[А-Яа-яЁё]")
            if level in {"paid", "trial"}:
                self.assertIn("22.09.2026 19:23", text)

    def test_no_full_flow_stage_for_api_only_or_verified_manager(self):
        self.assertNotIn("Этап:", self.notice(full_flow=False))
        self.assertNotIn("Этап:", self.notice(connection_kind="manager_connected"))
        self.assertIn("отзывы и таймслоты подключены", self.notice(connection_kind="manager_connected"))

    def test_long_shop_lists_and_missing_shop_are_localized(self):
        text = self.notice(lang="uz", shops=[(i + 1, f"Shop {i}") for i in range(15)])
        self.assertIn("Do‘konlar: <b>15</b>", text)
        self.assertIn("• …yana <b>5</b>", text)
        self.assertNotRegex(text, r"[А-Яа-яЁё]")
        self.assertLess(len(text), 4000)
        text = self.notice(lang="uz", shops=[], default_shop_id=None)
        self.assertIn("Asosiy do‘kon: —", text)


class ClientScreenLocalizationTests(unittest.TestCase):
    def test_native_connection_screens_are_unchanged_by_fallback(self):
        with patch.object(main, "FBO_SERVICE_PHONE", "+998900000000"):
            for builder in (main.api_already_connected_text, main.connection_choice_text, main.manager_connection_text):
                source = builder("uz")
                self.assertEqual(translate(source), source)
                self.assertNotRegex(source, r"[А-Яа-яЁё]")

    def test_notification_settings_and_buttons_stay_uzbek(self):
        settings = {key: 1 for values in main.NOTIFICATION_SECTION_FIELDS.values() for key in values}
        settings.update(sales_mode="hourly", sales_notifications_mode="hourly", low_stock_threshold=5)
        with (
            patch.object(main, "get_user_language", return_value="uz"),
            patch.object(main, "ensure_product_settings", return_value=settings),
            patch.object(main, "connected_shop_ids_for_user", return_value=[934501, 934502]),
        ):
            texts = [main.notification_hub_text(934001)]
            markups = [main.notification_hub_markup(934001)]
            for section in ("sales", "stock", "reports"):
                texts.append(main.notification_section_text(934001, section))
                markups.append(main.notification_section_markup(934001, section))
        texts.extend(button.text for markup in markups for row in markup.inline_keyboard for button in row)
        for source in texts:
            self.assertNotRegex(source, r"[А-Яа-яЁё]")
            self.assertEqual(translate(source), source)


class DeliveryLocalizationTests(unittest.IsolatedAsyncioTestCase):
    async def test_admin_delivery_uses_each_recipient_language_and_no_postprocessing(self):
        for client_lang in ("ru", "uz"):
            deliver = AsyncMock(return_value=True)
            with (
                patch.object(main, "all_admin_ids", return_value={934010, 934011}),
                patch.object(main, "has_admin_permission", return_value=True),
                patch.object(main.db, "get_user", return_value={"username": "test_seller", "first_name": "Магазин"}, create=True),
                patch.object(main, "get_user_language", side_effect=lambda uid: client_lang if uid == 934001 else ("ru" if uid == 934010 else "uz")),
                patch.object(main, "subscription_access_level", return_value="trial"),
                patch.object(main, "ensure_subscription", return_value={"trial_until": "2026-09-22T14:23:00+00:00"}),
                patch.object(main, "send_critical_client_message", deliver),
            ):
                await main.notify_admins_connection_success(
                    934001, connection_kind="api_connected", shops=[{"id": 934501, "title": "Товар для мам"}],
                    default_shop_id=934501, event_key="qa:connection", full_flow=True,
                )
            self.assertEqual(deliver.await_count, 2)
            for call in deliver.await_args_list:
                recipient, text = call.args
                self.assertIs(call.kwargs["auto_translate"], False)
                self.assertIn("Товар для мам", text)
                self.assertIn("<b>Магазин</b>", text)
                self.assertIn(f"<b>{client_lang.upper()}</b>", text)
                self.assertIn("Mijoz API’ni uladi" if recipient == 934011 else "Клиент подключил API", text)

    async def test_both_send_wrappers_respect_native_text_and_ru(self):
        source = "Mijoz: <b>Магазин</b>\nDo‘kon: Товар для мам"
        bot = SimpleNamespace(send_message=AsyncMock())
        message = SimpleNamespace(chat=SimpleNamespace(id=934011), from_user=SimpleNamespace(id=934011), answer=AsyncMock())
        with patch.object(main, "get_user_language", return_value="uz"), patch.object(main, "bot", bot):
            await main.send_bot_message(934011, source, auto_translate=False)
            await main.answer_message(message, source, auto_translate=False)
        self.assertEqual(bot.send_message.await_args.args[1], source)
        self.assertEqual(message.answer.await_args.args[0], source)
        self.assertNotIn("auto_translate", bot.send_message.await_args.kwargs)
        self.assertNotIn("auto_translate", message.answer.await_args.kwargs)
        with patch.object(main, "get_user_language", return_value="ru"), patch.object(main, "bot", bot):
            await main.send_bot_message(934011, "Магазины: 4")
        self.assertEqual(bot.send_message.await_args.args[1], "Магазины: 4")

    async def test_native_flag_survives_critical_notice_retry(self):
        source = "Mijoz: <b>Клиент</b>\nDo‘kon: Магазин для мам"
        bot = SimpleNamespace(send_message=AsyncMock(side_effect=RuntimeError("synthetic outage")))
        with (
            patch.object(main, "bot", bot),
            patch.object(main, "get_user_language", return_value="uz"),
            patch.object(main, "main_menu_for_user", return_value=None),
            patch.object(main, "_enqueue_notification_durable", return_value=True) as enqueue,
        ):
            self.assertTrue(await main.send_critical_client_message(934011, source, event_key="qa:native", auto_translate=False))
        payload = enqueue.call_args.args[4]
        self.assertIs(payload["auto_translate"], False)
        self.assertEqual(payload["text"], source)
        await self.deliver_payload(payload, expected=source)

    async def deliver_payload(self, payload, *, expected, event_type="system_message"):
        row = {"id": 1, "telegram_id": 934011, "shop_id": 934501, "event_type": event_type,
               "payload_json": json.dumps(payload), "event_key": "qa:retry"}
        bot = SimpleNamespace(send_message=AsyncMock())
        with (
            patch.object(main, "_claim_pending_notifications", return_value=[row]),
            patch.object(main, "bot", bot),
            patch.object(main, "get_user_language", return_value="uz"),
            patch.object(main, "main_menu_for_user", return_value=None),
            patch.object(main, "_review_notification_markup", return_value=None),
            patch.object(main, "telegram_delivery_allowed", return_value=True),
            patch.object(main, "feature_access_allowed", return_value=True),
            patch.object(main, "_user_has_shop", return_value=True),
            patch.object(main, "manager_features_enabled_for_shop", return_value=True),
            patch.object(main, "_mark_notification_sent") as sent,
            patch.object(main.asyncio, "sleep", new=AsyncMock()),
        ):
            await main._deliver_pending_notifications()
        sent.assert_called_once_with(1)
        self.assertEqual(bot.send_message.await_args.args[1], expected)

    async def test_legacy_outbox_without_flag_still_translates_complete_phrases(self):
        await self.deliver_payload({"text": "Магазины: 4"}, expected="Do‘konlar: 4")

    async def test_review_customer_text_is_never_runtime_translated(self):
        source = "⭐ Yangi sharh\n💬 Sharh:\nТовар сумка для мам. Отзывы отличные."
        await self.deliver_payload({"text": source, "record_id": 1}, expected=source, event_type="review_notification")


class HealthLocalizationTests(unittest.TestCase):
    def test_health_in_both_languages_preserves_technical_metrics(self):
        for lang in ("ru", "uz"):
            text = build_admin_health_text(
                lang=lang, workers=[{"worker_name": "reviews_watch", "state": "healthy", "restarts": 0}],
                integrity="ok", pending=1, dead=22, queue_depth=2, live_booking=True,
                api={"count": 2606, "p95_ms": 988, "queue_wait_p95_ms": 3777, "error_count": 2},
                operations={"count": 10, "p95_ms": 11530},
            )
            for value in ("2606", "988", "3777", "11530", "reviews_watch", "healthy"):
                self.assertIn(value, text)
            if lang == "uz":
                self.assertNotRegex(text, r"[А-Яа-яЁё]")
                self.assertIn("yoqilgan", text)
            else:
                self.assertIn("Реальная бронь", text)


if __name__ == "__main__":
    unittest.main()
