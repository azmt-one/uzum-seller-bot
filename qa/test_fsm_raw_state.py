from __future__ import annotations

import unittest
from types import SimpleNamespace
from typing import Any

from app.fsm_navigation import (
    FSMCallbackNavigationEscapeMiddleware,
    FSMNavigationEscapeMiddleware,
)


class FakeState:
    def __init__(self, current: str | None) -> None:
        self.current = current
        self.clear_calls = 0

    async def get_state(self) -> str | None:
        return self.current

    async def get_data(self) -> dict[str, Any]:
        return {}

    async def clear(self) -> None:
        self.current = None
        self.clear_calls += 1


class FSMRawStateRegressionTests(unittest.IsolatedAsyncioTestCase):
    async def test_message_escape_clears_cached_raw_state_before_filters(self) -> None:
        state_name = "ConnectStates:waiting_for_shop_id"
        state = FakeState(state_name)
        observed: list[tuple[str | None, str | None]] = []

        async def downstream(event: Any, data: dict[str, Any]) -> str:
            del event
            observed.append((await data["state"].get_state(), data.get("raw_state")))
            return "handled"

        middleware = FSMNavigationEscapeMiddleware(
            global_texts={"💎 Mening obunam"},
        )
        result = await middleware(
            downstream,
            SimpleNamespace(text="💎 Mening obunam", from_user=SimpleNamespace(id=777)),
            {"state": state, "raw_state": state_name},
        )

        self.assertEqual(result, "handled")
        self.assertEqual(state.clear_calls, 1)
        self.assertEqual(observed, [(None, None)])

    async def test_real_shop_id_keeps_cached_raw_state_for_state_handler(self) -> None:
        state_name = "ConnectStates:waiting_for_shop_id"
        state = FakeState(state_name)
        observed: list[tuple[str | None, str | None]] = []

        async def downstream(event: Any, data: dict[str, Any]) -> str:
            del event
            observed.append((await data["state"].get_state(), data.get("raw_state")))
            return "handled"

        middleware = FSMNavigationEscapeMiddleware(
            global_texts={"💎 Mening obunam"},
        )
        result = await middleware(
            downstream,
            SimpleNamespace(text="113982", from_user=SimpleNamespace(id=777)),
            {"state": state, "raw_state": state_name},
        )

        self.assertEqual(result, "handled")
        self.assertEqual(state.clear_calls, 0)
        self.assertEqual(observed, [(state_name, state_name)])

    async def test_callback_escape_clears_cached_raw_state_before_filters(self) -> None:
        state_name = "ConnectStates:waiting_for_shop_id"
        state = FakeState(state_name)
        observed: list[tuple[str | None, str | None]] = []

        async def downstream(event: Any, data: dict[str, Any]) -> str:
            del event
            observed.append((await data["state"].get_state(), data.get("raw_state")))
            return "handled"

        middleware = FSMCallbackNavigationEscapeMiddleware(
            global_prefixes=("conn:", "set_lang:"),
        )
        result = await middleware(
            downstream,
            SimpleNamespace(data="conn:manager", from_user=SimpleNamespace(id=777)),
            {"state": state, "raw_state": state_name},
        )

        self.assertEqual(result, "handled")
        self.assertEqual(state.clear_calls, 1)
        self.assertEqual(observed, [(None, None)])


if __name__ == "__main__":
    unittest.main()
