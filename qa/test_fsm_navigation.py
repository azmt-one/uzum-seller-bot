from __future__ import annotations

import unittest
from pathlib import Path
from types import SimpleNamespace
from typing import Any

from app.fsm_navigation import (
    FSMCallbackNavigationEscapeMiddleware,
    FSMNavigationEscapeMiddleware,
    FSMWaitingPromptMiddleware,
    collect_global_navigation_texts,
    resolve_global_callback_action,
    resolve_global_navigation_action,
)


REQUIRED_UZ = {
    "💎 Mening obunam",
    "💳 Tarifni tanlash",
    "🔐 Uzum ulanishi",
    "🌐 Til",
    "ℹ️ Yordam",
}
REQUIRED_RU = {
    "💎 Моя подписка",
    "💳 Выбрать тариф",
    "🔐 Подключение Uzum",
    "🌐 Язык",
    "ℹ️ Помощь",
}


class FakeState:
    def __init__(self, current: str | None, data: dict[str, Any] | None = None) -> None:
        self.current = current
        self.data = dict(data or {})
        self.clear_calls = 0

    async def get_state(self) -> str | None:
        return self.current

    async def get_data(self) -> dict[str, Any]:
        return dict(self.data)

    async def clear(self) -> None:
        self.current = None
        self.data.clear()
        self.clear_calls += 1


class FakeButton:
    def __init__(self, text: str) -> None:
        self.text = text


class FakeMarkup:
    def __init__(self, *texts: str) -> None:
        self.keyboard = [[FakeButton(text) for text in texts]]


class FSMNavigationRegressionTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        self.global_texts = frozenset(REQUIRED_UZ | REQUIRED_RU | {
            "🏠 Главное",
            "🏠 Asosiy",
            "❌ Отмена",
            "❌ Bekor qilish",
        })

    async def _dispatch(
        self,
        text: str,
        *,
        state_name: str = "ConnectStates:waiting_for_shop_id",
        before_clear: Any = None,
    ) -> tuple[FakeState, list[str | None]]:
        state = FakeState(state_name, {"connection_target": "full"})
        seen_states: list[str | None] = []

        async def downstream(event: Any, data: dict[str, Any]) -> str:
            del event
            seen_states.append(await data["state"].get_state())
            return "handled"

        middleware = FSMNavigationEscapeMiddleware(
            global_texts=self.global_texts,
            before_clear=before_clear,
        )
        event = SimpleNamespace(text=text, from_user=SimpleNamespace(id=777))
        result = await middleware(downstream, event, {"state": state})
        self.assertEqual(result, "handled")
        return state, seen_states

    async def test_required_uz_global_buttons_escape_waiting_shop_id(self) -> None:
        for text in REQUIRED_UZ:
            with self.subTest(text=text):
                state, seen = await self._dispatch(text)
                self.assertEqual(state.clear_calls, 1)
                self.assertEqual(seen, [None])

    async def test_required_ru_global_buttons_escape_waiting_shop_id(self) -> None:
        for text in REQUIRED_RU:
            with self.subTest(text=text):
                state, seen = await self._dispatch(text)
                self.assertEqual(state.clear_calls, 1)
                self.assertEqual(seen, [None])

    async def test_start_menu_and_cancel_escape_before_state_filters(self) -> None:
        for text in ("/start", "/menu", "❌ Bekor qilish", "❌ Отмена", "/cancel"):
            with self.subTest(text=text):
                state, seen = await self._dispatch(text)
                self.assertEqual(state.clear_calls, 1)
                self.assertEqual(seen, [None])

    async def test_reconnect_commands_escape_and_reach_normal_routing(self) -> None:
        for text in ("/connect", "/reconnect", "/connect_shop"):
            with self.subTest(text=text):
                state, seen = await self._dispatch(text)
                self.assertEqual(state.clear_calls, 1)
                self.assertEqual(seen, [None])

    async def test_valid_numeric_shop_id_remains_real_fsm_input(self) -> None:
        state, seen = await self._dispatch("113982")
        self.assertEqual(state.clear_calls, 0)
        self.assertEqual(seen, ["ConnectStates:waiting_for_shop_id"])

    async def test_invalid_shop_id_text_remains_validation_input(self) -> None:
        state, seen = await self._dispatch("test123")
        self.assertEqual(state.clear_calls, 0)
        self.assertEqual(seen, ["ConnectStates:waiting_for_shop_id"])

    async def test_unknown_text_and_unknown_command_do_not_escape(self) -> None:
        for text in ("abc", "/something_unknown"):
            with self.subTest(text=text):
                state, seen = await self._dispatch(text)
                self.assertEqual(state.clear_calls, 0)
                self.assertEqual(seen, ["ConnectStates:waiting_for_shop_id"])

    async def test_retry_state_can_escape_after_missing_shop_error(self) -> None:
        state, seen = await self._dispatch("💎 Mening obunam")
        self.assertEqual(state.clear_calls, 1)
        self.assertEqual(seen, [None])

    async def test_other_manual_input_states_use_same_global_escape(self) -> None:
        states = (
            "ConnectStates:waiting_for_token",
            "BarcodePrintStates:waiting_for_items",
            "PaymentStates:waiting_for_receipt",
            "ProductSettingsStates:waiting_for_value",
            "DailyReportStates:waiting_for_date",
            "ClaimProfileStates:waiting_for_value",
            "FboSlotStates:waiting_for_date_range",
            "FboSlotStates:waiting_for_time_range",
            "ReviewReplyStates:waiting_for_text",
            "BroadcastStates:waiting_for_ru",
            "BroadcastStates:waiting_for_uz",
        )
        for state_name in states:
            with self.subTest(state=state_name):
                state, seen = await self._dispatch("🏠 Главное", state_name=state_name)
                self.assertEqual(state.clear_calls, 1)
                self.assertEqual(seen, [None])

    async def test_before_clear_hook_sees_state_data_before_erasure(self) -> None:
        observed: list[tuple[str, str, str]] = []

        async def hook(state: Any, event: Any, previous: str, action: str) -> None:
            data = await state.get_data()
            observed.append((previous, action, str(data.get("connection_target"))))
            self.assertEqual(event.from_user.id, 777)

        await self._dispatch("❌ Отмена", before_clear=hook)
        self.assertEqual(
            observed,
            [("ConnectStates:waiting_for_shop_id", "cancel", "full")],
        )

    async def test_global_callback_namespaces_escape_state(self) -> None:
        for callback_data in (
            "conn:manager",
            "set_lang:uz",
            "payplan:1",
            "demo:plans",
            "shop_select:113982",
        ):
            with self.subTest(callback_data=callback_data):
                state = FakeState("ConnectStates:waiting_for_shop_id")
                seen: list[str | None] = []

                async def downstream(event: Any, data: dict[str, Any]) -> str:
                    del event
                    seen.append(await data["state"].get_state())
                    return "handled"

                middleware = FSMCallbackNavigationEscapeMiddleware(
                    global_prefixes=("set_lang:", "shop_select:", "payplan:", "demo:", "conn:"),
                )
                event = SimpleNamespace(data=callback_data, from_user=SimpleNamespace(id=777))
                result = await middleware(downstream, event, {"state": state})
                self.assertEqual(result, "handled")
                self.assertEqual(state.clear_calls, 1)
                self.assertEqual(seen, [None])

    async def test_shop_id_prompt_refresh_runs_when_state_stays_active(self) -> None:
        state = FakeState("ConnectStates:waiting_for_shop_id")
        prompts: list[tuple[str, str | None]] = []

        async def downstream(event: Any, data: dict[str, Any]) -> str:
            del event, data
            return "handled"

        async def prompt_hook(
            current_state: Any,
            event: Any,
            after: str,
            before: str | None,
        ) -> None:
            del current_state, event
            prompts.append((after, before))

        middleware = FSMWaitingPromptMiddleware(
            waiting_states=("ConnectStates:waiting_for_shop_id",),
            prompt_hook=prompt_hook,
        )
        event = SimpleNamespace(text="test123", from_user=SimpleNamespace(id=777))
        result = await middleware(downstream, event, {"state": state})
        self.assertEqual(result, "handled")
        self.assertEqual(
            prompts,
            [("ConnectStates:waiting_for_shop_id", "ConnectStates:waiting_for_shop_id")],
        )

    def test_collector_uses_exact_keyboard_texts_and_excludes_input_menus(self) -> None:
        texts = collect_global_navigation_texts(
            {
                "MAIN_MENU_UZ": FakeMarkup("💎 Mening obunam", "🌐 Til"),
                "SETTINGS_MENU_RU": FakeMarkup("ℹ️ Помощь"),
                "CONNECT_INPUT_MENU_UZ": FakeMarkup("this-must-not-be-global"),
                "not_a_constant": FakeMarkup("also-not-global"),
            }
        )
        self.assertIn("💎 Mening obunam", texts)
        self.assertIn("🌐 Til", texts)
        self.assertIn("ℹ️ Помощь", texts)
        self.assertIn("❌ Bekor qilish", texts)
        self.assertNotIn("this-must-not-be-global", texts)
        self.assertNotIn("also-not-global", texts)

    def test_resolvers_require_known_navigation_only(self) -> None:
        self.assertEqual(
            resolve_global_navigation_action("💎 Mening obunam", self.global_texts),
            "subscription",
        )
        self.assertEqual(
            resolve_global_navigation_action("/start@SellerProBot", self.global_texts),
            "start",
        )
        self.assertIsNone(resolve_global_navigation_action("💎 random user text", self.global_texts))
        self.assertIsNone(resolve_global_navigation_action("113982", self.global_texts))
        self.assertIsNone(resolve_global_navigation_action("test123", self.global_texts))
        self.assertEqual(
            resolve_global_callback_action("conn:manager_ready", ("conn:", "set_lang:")),
            "conn",
        )
        self.assertIsNone(
            resolve_global_callback_action("fboslot:start", ("conn:", "set_lang:"))
        )

    def test_main_source_keeps_strict_shop_id_and_api_ownership_checks(self) -> None:
        source = (Path(__file__).resolve().parents[1] / "main.py").read_text(encoding="utf-8")
        self.assertIn("if not shop_id_text.isdigit():", source)
        self.assertIn("existing_api_does_not_cover_manager_shop", source)
        self.assertIn("Bu Shop ID joriy API-kalitingizdagi do‘konlar orasida yo‘q", source)
        for label in REQUIRED_UZ | REQUIRED_RU:
            self.assertIn(label, source)

    def test_production_entrypoint_has_cancel_and_callback_routing(self) -> None:
        source = (Path(__file__).resolve().parents[1] / "run_bot.py").read_text(encoding="utf-8")
        self.assertIn("PaymentStates.waiting_for_receipt.state", source)
        self.assertIn("cancel_payment_request", source)
        self.assertIn("FSMNavigationEscapeMiddleware", source)
        self.assertIn("FSMCallbackNavigationEscapeMiddleware", source)
        self.assertIn("FSMWaitingPromptMiddleware", source)
        self.assertIn("rows.append([main.KeyboardButton(text=cancel_text)])", source)


if __name__ == "__main__":
    unittest.main()
