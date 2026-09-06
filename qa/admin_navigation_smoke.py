"""Exercise real aiogram filters/FSM with inert handlers and no network."""

from __future__ import annotations

import asyncio
import socket
from datetime import datetime, timezone
from types import SimpleNamespace


def no_network(*args, **kwargs):
    raise AssertionError("admin navigation attempted a network request")


socket.socket.connect = no_network
socket.create_connection = no_network

from aiogram import Bot, Dispatcher
from aiogram.filters import StateFilter
from aiogram.types import Chat, Message, Update, User

from app.admin_navigation import (
    ADMIN_NAVIGATION_TEXTS,
    BACK_LABELS,
    NEW_ACTIONS,
    SECTION_BY_LABEL,
    register_admin_navigation,
)
from run_bot import install_fsm_navigation_runtime


async def main():
    dispatcher = Dispatcher()
    bot = Bot(token="123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi")
    observed = []
    current_roles = {"owner"}
    stats = dict.fromkeys(
        (
            "total_users",
            "connected",
            "active",
            "pending_receipts",
            "paid",
            "trial",
            "pending",
            "expired",
            "blocked",
            "payments_today",
            "payments_30",
            "api_only_connected",
            "manager_connected",
        ),
        0,
    )

    async def answer(message, text, **kwargs):
        observed.append(("answer", text))

    async def legacy(message):
        observed.append(("legacy", message.text))

    runtime = {
        "dp": dispatcher,
        "ADMIN_NAVIGATION_TEXTS": ADMIN_NAVIGATION_TEXTS,
        "LIMITED_ALLOWED_CALLBACK_PREFIXES": (),
        "ConnectStates": SimpleNamespace(
            waiting_for_shop_id=SimpleNamespace(
                state="ConnectStates:waiting_for_shop_id"
            )
        ),
        "PaymentStates": SimpleNamespace(
            waiting_for_receipt=SimpleNamespace(
                state="PaymentStates:waiting_for_receipt"
            )
        ),
        "access_control": SimpleNamespace(roles_for=lambda actor_id: current_roles),
        "get_user_language": lambda actor_id: "ru",
        "upsert_from_message": lambda message: message.from_user.id,
        "main_menu_for_user": lambda actor_id: None,
        "answer_message": answer,
        "init_business_tables": lambda: None,
        "get_admin_stats": lambda: stats,
        "admin_panel": legacy,
    }
    for action in NEW_ACTIONS.values():
        runtime[action.handler] = legacy
    register_admin_navigation(runtime)
    install_fsm_navigation_runtime(SimpleNamespace(**runtime))

    @dispatcher.message(StateFilter("AdminClientManagementStates:waiting_for_id"))
    async def old_id_input(message):
        observed.append(("id_input", message.text))

    state = dispatcher.fsm.get_context(bot=bot, chat_id=700001, user_id=700001)

    async def send(text, update_id):
        message = Message(
            message_id=update_id,
            date=datetime.now(timezone.utc),
            chat=Chat(id=700001, type="private"),
            from_user=User(id=700001, is_bot=False, first_name="Test"),
            text=text,
        )
        await dispatcher.feed_update(bot, Update(update_id=update_id, message=message))

    try:
        for index, text in enumerate(
            (*SECTION_BY_LABEL, *BACK_LABELS, *NEW_ACTIONS), 1
        ):
            observed.clear()
            await state.set_state("AdminClientManagementStates:waiting_for_id")
            await send(text, index)
            assert await state.get_state() is None, text
            assert len(observed) == 1 and observed[0][0] != "id_input", (text, observed)
        observed.clear()
        await state.set_state("AdminClientManagementStates:waiting_for_id")
        await send("1139133259", 1000)
        assert observed == [("id_input", "1139133259")]
        assert await state.get_state() == "AdminClientManagementStates:waiting_for_id"
        current_roles.clear()
        observed.clear()
        await send("⚙️ Система", 1001)
        assert len(observed) == 1 and "Недостаточно прав" in observed[0][1]
        observed.clear()
        await send("🩺 Состояние бота", 1002)
        assert len(observed) == 1 and "Недостаточно прав" in observed[0][1]
    finally:
        await dispatcher.storage.close()
        await bot.session.close()
    print(
        "admin navigation real dispatcher ok: RU/UZ, FSM escape, numeric input, denied role; no network"
    )


if __name__ == "__main__":
    asyncio.run(main())
