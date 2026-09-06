from __future__ import annotations

import os
import subprocess
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock

from app import admin_navigation as navigation
from app.fsm_navigation import resolve_global_navigation_action

ROOT = Path(__file__).resolve().parents[1]
STATS = {
    "total_users": 40,
    "connected": 25,
    "active": 18,
    "pending_receipts": 2,
    "paid": 10,
    "trial": 8,
    "pending": 5,
    "expired": 15,
    "blocked": 2,
    "payments_today": 300000,
    "payments_30": 1500000,
    "api_only_connected": 20,
    "manager_connected": 5,
}


def labels(markup):
    return [button.text for row in markup.keyboard for button in row]


class Registry:
    def __init__(self):
        self.handlers = {}

    def __call__(self, *filters):
        def register(handler):
            self.handlers[handler.__name__] = handler
            return handler

        return register


def runtime_for(roles=("owner",), lang="ru"):
    registry = Registry()
    runtime = {
        "dp": SimpleNamespace(message=registry),
        "access_control": SimpleNamespace(roles_for=Mock(return_value=set(roles))),
        "get_user_language": lambda actor_id: lang,
        "upsert_from_message": lambda message: message.from_user.id,
        "main_menu_for_user": Mock(return_value="client-menu"),
        "get_admin_stats": Mock(return_value=STATS),
        "init_business_tables": Mock(),
        "answer_message": AsyncMock(),
        "admin_panel": AsyncMock(),
    }
    for action in navigation.NEW_ACTIONS.values():
        runtime[action.handler] = AsyncMock()
    navigation.register_admin_navigation(runtime)
    return runtime, registry.handlers


class AdminNavigationTests(unittest.IsolatedAsyncioTestCase):
    def test_owner_has_exactly_five_sections_and_home(self):
        menu = navigation.build_admin_keyboard("ru", {"*"})
        self.assertEqual(
            labels(menu),
            [
                "👥 Клиенты",
                "💳 Оплаты и демо",
                "🔌 Подключения",
                "📢 Рассылки",
                "⚙️ Система",
                "🏠 Главное",
            ],
        )
        self.assertTrue(all(len(row) <= 2 for row in menu.keyboard))

    def test_uzbek_sections_are_localized(self):
        menu = navigation.build_admin_keyboard("uz", {"*"})
        self.assertEqual(
            labels(menu),
            [
                "👥 Mijozlar",
                "💳 To‘lovlar va demo",
                "🔌 Ulanishlar",
                "📢 Ommaviy xabarlar",
                "⚙️ Tizim",
                "🏠 Asosiy",
            ],
        )
        for section in navigation.SECTIONS:
            self.assertIn(
                "⬅️ Admin", labels(navigation.build_admin_keyboard("uz", {"*"}, section))
            )

    def test_role_scoped_sections_follow_existing_permissions(self):
        expected = {
            "billing": ("clients", "billing"),
            "operations": ("clients", "connections", "broadcasts", "system"),
            "support": ("clients", "billing", "connections", "system"),
            "security": ("clients", "system"),
        }
        for role, sections in expected.items():
            with self.subTest(role=role):
                self.assertEqual(
                    navigation.visible_sections(
                        navigation.permissions_for_roles({role})
                    ),
                    sections,
                )

    def test_non_staff_and_unknown_roles_have_no_sections(self):
        self.assertEqual(navigation.visible_sections(set()), ())
        self.assertEqual(
            navigation.visible_sections(navigation.permissions_for_roles({"unknown"})),
            (),
        )
        runtime, _ = runtime_for(roles=())
        self.assertEqual(navigation.menu_for_user(runtime, 700001), "client-menu")
        self.assertEqual(navigation.menu_for_user(runtime, None), "client-menu")

    def test_billing_read_only_role_cannot_see_renewal_actions(self):
        grants = navigation.permissions_for_roles({"support"})
        buttons = labels(navigation.build_admin_keyboard("ru", grants, "billing"))
        self.assertIn("💳 Оплаты", buttons)
        self.assertNotIn("⏳ Скоро заканчиваются", buttons)
        self.assertNotIn(
            "/reset_trial", navigation.section_text("billing", "ru", grants, STATS)
        )

    def test_owner_backup_and_loss_permissions_are_not_broadened(self):
        for role in ("billing", "operations", "support", "security"):
            with self.subTest(role=role):
                grants = navigation.permissions_for_roles({role})
                buttons = labels(
                    navigation.build_admin_keyboard("ru", grants, "system")
                )
                self.assertNotIn("📦 Бэкап базы", buttons)
                self.assertEqual(
                    "🧪 Диагностика потерь" in buttons,
                    role in {"operations", "support"},
                )
        self.assertIn(
            "📦 Бэкап базы",
            labels(navigation.build_admin_keyboard("ru", {"*"}, "system")),
        )

    def test_legacy_buttons_and_both_back_labels_remain_navigation(self):
        expected = {
            "👥 Пользователи",
            "🔌 Подключения Uzum",
            "👤 Управление клиентом",
            "💳 Оплаты",
            "🧪 Диагностика потерь",
            "⏳ Скоро заканчиваются",
            "⛔ Заблокированные",
            "✅ Проверить подключение",
            "🎥 Видеоинструкция",
            "📦 Бэкап базы",
            "📢 Рассылка",
            "⬅️ Главное меню",
            "⬅️ Asosiy menyu",
        }
        self.assertTrue(expected <= navigation.ADMIN_NAVIGATION_TEXTS)
        for text in navigation.ADMIN_NAVIGATION_TEXTS | {
            "/admin",
            "/admin@sellerprobot",
        }:
            self.assertIsNotNone(
                resolve_global_navigation_action(
                    text, navigation.ADMIN_NAVIGATION_TEXTS
                ),
                text,
            )
        self.assertIsNone(
            resolve_global_navigation_action(
                "1139133259", navigation.ADMIN_NAVIGATION_TEXTS
            )
        )

    def test_root_is_short_and_billing_figures_are_role_scoped(self):
        for lang in ("ru", "uz"):
            text = navigation.panel_text(STATS, lang, {"*"})
            self.assertLess(len(text), 500)
            self.assertNotIn("/paid", text)
            self.assertNotIn("300 000", text)
            self.assertIn(
                "300 000", navigation.section_text("billing", lang, {"*"}, STATS)
            )
        ops = navigation.permissions_for_roles({"operations"})
        self.assertNotIn("Чеков", navigation.panel_text(STATS, "ru", ops))

    def test_menu_reads_roles_once_and_revocation_takes_effect(self):
        runtime, _ = runtime_for()
        self.assertIn("📢 Рассылки", labels(navigation.menu_for_user(runtime, 700001)))
        runtime["access_control"].roles_for.assert_called_once_with(700001)
        runtime["access_control"].roles_for.return_value = {"support"}
        self.assertNotIn(
            "📢 Рассылки", labels(navigation.menu_for_user(runtime, 700001))
        )

    def test_duplicate_registration_does_not_add_handlers(self):
        runtime, handlers = runtime_for()
        before = dict(handlers)
        navigation.register_admin_navigation(runtime)
        self.assertEqual(before, handlers)

    async def test_section_open_is_navigation_not_a_broadcast_or_a_mutation(self):
        runtime, handlers = runtime_for()
        state = SimpleNamespace(clear=AsyncMock())
        message = SimpleNamespace(
            text="📢 Рассылки", from_user=SimpleNamespace(id=700001)
        )
        await handlers["admin_section"](message, state)
        state.clear.assert_awaited_once()
        runtime["get_admin_stats"].assert_not_called()
        self.assertIn("подтверждения", runtime["answer_message"].call_args.args[1])
        for action in navigation.NEW_ACTIONS.values():
            runtime[action.handler].assert_not_awaited()

    async def test_forged_section_is_denied_before_stats_are_loaded(self):
        runtime, handlers = runtime_for(roles=("billing",))
        state = SimpleNamespace(clear=AsyncMock())
        message = SimpleNamespace(
            text="⚙️ Система", from_user=SimpleNamespace(id=700001)
        )
        await handlers["admin_section"](message, state)
        runtime["get_admin_stats"].assert_not_called()
        runtime["init_business_tables"].assert_not_called()
        self.assertIn("Недостаточно прав", runtime["answer_message"].call_args.args[1])

    async def test_new_action_delegates_to_existing_handler(self):
        runtime, handlers = runtime_for()
        state = SimpleNamespace(clear=AsyncMock())
        message = SimpleNamespace(
            text="🩺 Состояние бота", from_user=SimpleNamespace(id=700001)
        )
        await handlers["admin_action"](message, state)
        runtime["admin_health"].assert_awaited_once_with(message)
        state.clear.assert_awaited_once()

    async def test_permission_is_rechecked_on_each_new_action(self):
        runtime, handlers = runtime_for(roles=("support",))
        message = SimpleNamespace(
            text="🔐 Роли доступа", from_user=SimpleNamespace(id=700001)
        )
        await handlers["admin_action"](message, SimpleNamespace(clear=AsyncMock()))
        runtime["admin_roles"].assert_not_awaited()
        self.assertIn("Недостаточно прав", runtime["answer_message"].call_args.args[1])

    async def test_back_opens_existing_admin_panel_after_clearing_input(self):
        runtime, handlers = runtime_for()
        state = SimpleNamespace(clear=AsyncMock())
        message = SimpleNamespace(text="⬅️ Админ", from_user=SimpleNamespace(id=700001))
        await handlers["admin_back"](message, state)
        state.clear.assert_awaited_once()
        runtime["admin_panel"].assert_awaited_once_with(message)

    def test_real_dispatcher_routes_admin_navigation_without_network(self):
        environment = {
            key: value
            for key, value in os.environ.items()
            if key in {"PATH", "LANG", "LC_ALL", "SYSTEMROOT"}
        }
        environment["PYTHONPATH"] = str(ROOT)
        result = subprocess.run(
            [sys.executable, str(ROOT / "qa" / "admin_navigation_smoke.py")],
            cwd=ROOT,
            env=environment,
            capture_output=True,
            text=True,
            timeout=40,
            check=False,
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("admin navigation real dispatcher ok", result.stdout)


if __name__ == "__main__":
    unittest.main()
