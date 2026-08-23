from __future__ import annotations

import asyncio
from typing import Any

import main
from app.fsm_navigation import (
    FSMCallbackNavigationEscapeMiddleware,
    FSMNavigationEscapeMiddleware,
    FSMWaitingPromptMiddleware,
    collect_global_navigation_texts,
)


async def _before_fsm_navigation_clear(
    state: Any,
    event: Any,
    previous_state: str,
    action: str,
) -> None:
    """Keep state-specific cancellation side effects before FSM data is erased."""
    if action != "cancel":
        return
    if previous_state != main.PaymentStates.waiting_for_receipt.state:
        return
    data = await state.get_data()
    request_id = int(data.get("payment_request_id") or 0)
    user = getattr(event, "from_user", None)
    telegram_id = int(getattr(user, "id", 0) or 0)
    if request_id and telegram_id:
        main.cancel_payment_request(request_id, telegram_id)


def _shop_id_escape_markup(telegram_id: int) -> Any:
    base = main.main_menu_for_user(telegram_id)
    rows = [list(row) for row in base.keyboard]
    lang = main.get_user_language(telegram_id)
    cancel_text = "❌ Bekor qilish" if lang == "uz" else "❌ Отмена"
    if not any(
        str(getattr(button, "text", "") or "") == cancel_text
        for row in rows
        for button in row
    ):
        rows.append([main.KeyboardButton(text=cancel_text)])
    return main.ReplyKeyboardMarkup(
        keyboard=rows,
        resize_keyboard=True,
        input_field_placeholder=(
            "Shop ID kiriting yoki bekor qiling"
            if lang == "uz"
            else "Введите Shop ID или отмените"
        ),
    )


async def _refresh_shop_id_prompt(
    state: Any,
    event: Any,
    current_state: str,
    previous_state: str | None,
) -> None:
    del state, previous_state
    if current_state != main.ConnectStates.waiting_for_shop_id.state:
        return
    user = getattr(event, "from_user", None)
    telegram_id = int(getattr(user, "id", 0) or 0)
    if not telegram_id:
        return
    target_message = getattr(event, "message", None) or event
    if target_message is None:
        return
    lang = main.get_user_language(telegram_id)
    text = (
        "🏪 Boshqa Shop ID ni yuboring yoki <b>❌ Bekor qilish</b> tugmasini bosing. "
        "Asosiy menyu tugmalari ham ishlaydi."
        if lang == "uz"
        else "🏪 Отправьте другой Shop ID или нажмите <b>❌ Отмена</b>. "
        "Кнопки главного меню тоже работают."
    )
    await main.answer_message(
        target_message,
        text,
        reply_markup=_shop_id_escape_markup(telegram_id),
    )


GLOBAL_NAVIGATION_TEXTS = collect_global_navigation_texts(vars(main))
GLOBAL_CALLBACK_PREFIXES = tuple(main.LIMITED_ALLOWED_CALLBACK_PREFIXES)
WAITING_SHOP_ID_STATES = (main.ConnectStates.waiting_for_shop_id.state,)

main.dp.message.outer_middleware(
    FSMNavigationEscapeMiddleware(
        global_texts=GLOBAL_NAVIGATION_TEXTS,
        before_clear=_before_fsm_navigation_clear,
    )
)
main.dp.callback_query.outer_middleware(
    FSMCallbackNavigationEscapeMiddleware(
        global_prefixes=GLOBAL_CALLBACK_PREFIXES,
    )
)
main.dp.message.outer_middleware(
    FSMWaitingPromptMiddleware(
        waiting_states=WAITING_SHOP_ID_STATES,
        prompt_hook=_refresh_shop_id_prompt,
    )
)
main.dp.callback_query.outer_middleware(
    FSMWaitingPromptMiddleware(
        waiting_states=WAITING_SHOP_ID_STATES,
        prompt_hook=_refresh_shop_id_prompt,
    )
)


if __name__ == "__main__":
    asyncio.run(main.main())
