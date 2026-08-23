from __future__ import annotations

import logging
from collections.abc import Awaitable, Callable, Collection, Mapping
from typing import Any

from aiogram import BaseMiddleware


EscapeHook = Callable[[Any, Any, str, str], Awaitable[None]]
PromptHook = Callable[[Any, Any, str, str | None], Awaitable[None]]

CANCEL_TEXTS = frozenset({"❌ Отмена", "❌ Bekor qilish"})
GLOBAL_COMMAND_ACTIONS = {
    "/start": "start",
    "/help": "help",
    "/menu": "menu",
    "/cancel": "cancel",
    "/status": "status",
    "/language": "language",
    "/lang": "language",
    "/til": "language",
    "/connect": "uzum_connection",
    "/reconnect": "uzum_reconnect",
    "/connect_shop": "uzum_connection",
    "/staff_connect": "uzum_connection",
    "/addshop": "uzum_connection",
    "/video": "connection_help",
    "/api_video": "connection_help",
    "/instruction": "connection_help",
    "/api_token": "connection_help",
    "/token_help": "connection_help",
    "/how_token": "connection_help",
    "/my_subscription": "subscription",
    "/subscription": "subscription",
    "/site": "web_cabinet",
    "/web": "web_cabinet",
    "/cabinet": "web_cabinet",
    "/claim_profile": "claim_profile",
    "/claim_details": "claim_profile",
}

# Used only for structured logs. Escape eligibility is based on exact keyboard
# texts collected from the bot's real ReplyKeyboardMarkup objects, not prefixes.
_ACTION_BY_PREFIX = {
    "💎": "subscription",
    "💳": "tariffs",
    "🔐": "uzum_connection",
    "🔌": "uzum_connection",
    "🌐": "language_or_web",
    "ℹ️": "help",
    "❓": "help",
    "🏠": "home",
    "☰": "more",
    "⚙️": "settings",
    "💰": "sales_or_finance",
    "📦": "stock",
    "📊": "reports",
    "⭐": "reviews",
    "🚚": "supplies",
    "👑": "admin",
}


def collect_global_navigation_texts(namespace: Mapping[str, Any]) -> frozenset[str]:
    """Collect exact texts from persistent ReplyKeyboardMarkup constants.

    Input-only keyboards are deliberately excluded: their values belong to the
    active FSM. Cancel is added separately because it is always a global escape.
    This keeps RU/UZ menu routing in one place without duplicating button labels.
    """
    texts: set[str] = set(CANCEL_TEXTS)
    for name, value in namespace.items():
        if not name.isupper() or "INPUT_MENU" in name:
            continue
        keyboard = getattr(value, "keyboard", None)
        if not isinstance(keyboard, (list, tuple)):
            continue
        for row in keyboard:
            if not isinstance(row, (list, tuple)):
                continue
            for button in row:
                text = str(getattr(button, "text", "") or "").strip()
                if text:
                    texts.add(text)
    return frozenset(texts)


def resolve_global_navigation_action(
    text: str | None,
    global_texts: Collection[str],
) -> str | None:
    """Return a global action only for a known command or exact menu button."""
    value = str(text or "").strip()
    if not value:
        return None
    if value in CANCEL_TEXTS:
        return "cancel"
    if value.startswith("/"):
        token = value.split(maxsplit=1)[0].lower().split("@", 1)[0]
        return GLOBAL_COMMAND_ACTIONS.get(token)
    if value not in global_texts:
        return None
    for prefix, action in _ACTION_BY_PREFIX.items():
        if value.startswith(prefix):
            return action
    return "menu_button"


def resolve_global_callback_action(
    callback_data: str | None,
    global_prefixes: Collection[str],
) -> str | None:
    value = str(callback_data or "").strip()
    if not value:
        return None
    for prefix in global_prefixes:
        normalized = str(prefix or "")
        if normalized and value.startswith(normalized):
            return normalized.rstrip(":") or "callback"
    return None


async def _clear_navigation_state(state: Any, data: dict[str, Any]) -> None:
    """Clear persisted FSM and aiogram's per-update cached raw_state.

    aiogram 3 StateFilter reads ``raw_state`` loaded by FSMContextMiddleware.
    Clearing only FSMContext would leave the old value cached for the current
    update and a state-specific handler could still match. Both values therefore
    must be cleared before handler filters are evaluated.
    """
    await state.clear()
    data["raw_state"] = None


class FSMNavigationEscapeMiddleware(BaseMiddleware):
    """Clear incompatible manual-input FSM before aiogram 3 message filters."""

    def __init__(
        self,
        *,
        global_texts: Collection[str],
        before_clear: EscapeHook | None = None,
    ) -> None:
        self._global_texts = frozenset(str(value).strip() for value in global_texts)
        self._before_clear = before_clear
        self._logger = logging.getLogger("app.fsm_navigation")

    async def __call__(
        self,
        handler: Callable[[Any, dict[str, Any]], Awaitable[Any]],
        event: Any,
        data: dict[str, Any],
    ) -> Any:
        state = data.get("state")
        action = resolve_global_navigation_action(
            getattr(event, "text", None),
            self._global_texts,
        )
        if state is None or action is None:
            return await handler(event, data)

        previous_state = await state.get_state()
        if not previous_state:
            return await handler(event, data)

        if self._before_clear is not None:
            await self._before_clear(state, event, str(previous_state), action)

        await _clear_navigation_state(state, data)
        self._log_escape(event, previous_state, action)
        return await handler(event, data)

    def _log_escape(self, event: Any, previous_state: str, action: str) -> None:
        user = getattr(event, "from_user", None)
        self._logger.info(
            "FSM_NAVIGATION_ESCAPE user_id=%s from_state=%s action=%s "
            "new_state=%s reason=global_navigation",
            getattr(user, "id", None),
            previous_state,
            action,
            None,
        )


class FSMCallbackNavigationEscapeMiddleware(BaseMiddleware):
    """Apply the same escape rule to explicitly global callback namespaces."""

    def __init__(self, *, global_prefixes: Collection[str]) -> None:
        self._global_prefixes = tuple(str(value) for value in global_prefixes)
        self._logger = logging.getLogger("app.fsm_navigation")

    async def __call__(
        self,
        handler: Callable[[Any, dict[str, Any]], Awaitable[Any]],
        event: Any,
        data: dict[str, Any],
    ) -> Any:
        state = data.get("state")
        action = resolve_global_callback_action(
            getattr(event, "data", None),
            self._global_prefixes,
        )
        if state is None or action is None:
            return await handler(event, data)
        previous_state = await state.get_state()
        if not previous_state:
            return await handler(event, data)
        await _clear_navigation_state(state, data)
        user = getattr(event, "from_user", None)
        self._logger.info(
            "FSM_NAVIGATION_ESCAPE user_id=%s from_state=%s action=callback:%s "
            "new_state=%s reason=global_navigation",
            getattr(user, "id", None),
            previous_state,
            action,
            None,
        )
        return await handler(event, data)


class FSMWaitingPromptMiddleware(BaseMiddleware):
    """Refresh the escape keyboard whenever a manual connection input stays active."""

    def __init__(
        self,
        *,
        waiting_states: Collection[str],
        prompt_hook: PromptHook,
    ) -> None:
        self._waiting_states = frozenset(str(value) for value in waiting_states)
        self._prompt_hook = prompt_hook

    async def __call__(
        self,
        handler: Callable[[Any, dict[str, Any]], Awaitable[Any]],
        event: Any,
        data: dict[str, Any],
    ) -> Any:
        state = data.get("state")
        before = await state.get_state() if state is not None else None
        result = await handler(event, data)
        if state is None:
            return result
        after = await state.get_state()
        if after in self._waiting_states:
            await self._prompt_hook(
                state,
                event,
                str(after),
                str(before) if before else None,
            )
        return result
