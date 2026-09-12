from __future__ import annotations

import unittest
from pathlib import Path
from types import SimpleNamespace
from typing import Any

from app.fsm_navigation import (
    FSMCallbackNavigationEscapeMiddleware,
    FSMNavigationEscapeMiddleware,
    FSMWaitingPromptMiddleware,
    canonical_global_navigation_text,
    collect_global_navigation_texts,
    resolve_global_callback_action,
    resolve_global_navigation_action,
)
from run_bot import install_fsm_navigation_runtime


REQUIRED_UZ = {
    "☰ Yana",
    "⚙️ Sozlamalar",
    "🔌 API-kalitni yangilash",
    "💎 Mening obunam",
    "💳 Tarifni tanlash",
    "🔐 Uzum ulanishi",
    "🌐 Til",
    "ℹ️ Yordam",
}
REQUIRED_RU = {
    "☰ Ещё",
    "⚙️ Настройки",
    "🔌 Обновить API-ключ",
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


class FakeRegistry:
    def __init__(self) -> None:
        self.middlewares: list[Any] = []

    def outer_middleware(self, middleware: Any) -> None:
        self.middlewares.append(middleware)


class FakeDispatcher:
    def __init__(self) -> None:
        self.message = FakeRegistry()
        self.callback_query = FakeRegistry()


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

    async def test_screenshot_more_alias_escapes_and_routes_canonical_text(self) -> None:
        dispatcher = FakeDispatcher()
        runtime = SimpleNamespace(
            dp=dispatcher,
            LIMITED_ALLOWED_CALLBACK_PREFIXES=("conn:", "set_lang:"),
            ConnectStates=SimpleNamespace(
                waiting_for_shop_id=SimpleNamespace(
                    state="ConnectStates:waiting_for_shop_id"
                )
            ),
            PaymentStates=SimpleNamespace(
                waiting_for_receipt=SimpleNamespace(
                    state="PaymentStates:waiting_for_receipt"
                )
            ),
            MAIN_MENU_UZ_CONNECTED=FakeMarkup("☰ Yana", "⚙️ Sozlamalar"),
            SETTINGS_MENU_RU=FakeMarkup("🔌 Обновить API-ключ"),
        )
        self.assertTrue(install_fsm_navigation_runtime(runtime))
        self.assertFalse(install_fsm_navigation_runtime(runtime))
        self.assertEqual(len(dispatcher.message.middlewares), 2)
        self.assertEqual(len(dispatcher.callback_query.middlewares), 2)

        escape = dispatcher.message.middlewares[0]
        state = FakeState("ConnectStates:waiting_for_shop_id")
        seen: list[tuple[str, str | None, str | None]] = []

        async def downstream(event: Any, data: dict[str, Any]) -> str:
            seen.append(
                (
                    str(event.text),
                    await data["state"].get_state(),
                    data.get("raw_state"),
                )
            )
            return "handled"

        result = await escape(
            downstream,
            SimpleNamespace(text="≡ Yana", from_user=SimpleNamespace(id=777)),
            {
                "state": state,
                "raw_state": "ConnectStates:waiting_for_shop_id",
            },
        )
        self.assertEqual(result, "handled")
        self.assertEqual(state.clear_calls, 1)
        self.assertEqual(seen, [("☰ Yana", None, None)])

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
        self.assertEqual(
            canonical_global_navigation_text("Настройки", self.global_texts),
            "⚙️ Настройки",
        )
        self.assertEqual(
            canonical_global_navigation_text("Обновить api", self.global_texts),
            "🔌 Обновить API-ключ",
        )
        self.assertEqual(
            canonical_global_navigation_text("≡ Yana", self.global_texts),
            "☰ Yana",
        )

    def test_main_source_keeps_strict_shop_id_and_api_ownership_checks(self) -> None:
        source = (Path(__file__).resolve().parents[1] / "main.py").read_text(encoding="utf-8")
        self.assertIn("if not shop_id_text.isdigit():", source)
        self.assertIn("await verify_openapi_shop_membership(client, shop_id)", source)
        self.assertIn("except OpenApiShopVerificationError as error:", source)
        self.assertIn("shop_verification_error_text(error, lang)", source)
        self.assertNotIn("existing_api_does_not_cover_manager_shop", source)
        for label in REQUIRED_UZ | REQUIRED_RU:
            self.assertIn(label, source)

    def test_production_entrypoint_has_cancel_and_callback_routing(self) -> None:
        main_source = (Path(__file__).resolve().parents[1] / "main.py").read_text(encoding="utf-8")
        source = (Path(__file__).resolve().parents[1] / "run_bot.py").read_text(encoding="utf-8")
        self.assertIn("PaymentStates.waiting_for_receipt.state", source)
        self.assertIn("cancel_payment_request", source)
        self.assertIn("FSMNavigationEscapeMiddleware", source)
        self.assertIn("FSMCallbackNavigationEscapeMiddleware", source)
        self.assertIn("FSMWaitingPromptMiddleware", source)
        self.assertIn("rows.append([runtime.KeyboardButton(text=cancel_text)])", source)
        self.assertIn("def install_fsm_navigation_runtime", source)
        self.assertIn(
            "install_fsm_navigation_runtime(sys.modules[__name__])",
            main_source,
        )


if __name__ == "__main__":
    unittest.main()
