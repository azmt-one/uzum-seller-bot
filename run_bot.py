from __future__ import annotations

import asyncio
import logging
from typing import Any

from app.fsm_navigation import (
    FSMCallbackNavigationEscapeMiddleware,
    FSMNavigationEscapeMiddleware,
    FSMWaitingPromptMiddleware,
    collect_global_navigation_texts,
)

_INSTALL_MARKER = "_FSM_NAVIGATION_RUNTIME_INSTALLED"


def install_fsm_navigation_runtime(runtime: Any) -> bool:
    """Install navigation escape for either ``main.py`` or ``run_bot.py``.

    BotHost installations may override the container command and execute
    ``python main.py`` directly. Keeping this installer entrypoint-agnostic
    prevents manual-input FSM states from swallowing persistent menu buttons.
    """
    if bool(getattr(runtime, _INSTALL_MARKER, False)):
        return False

    async def before_clear(
        state: Any,
        event: Any,
        previous_state: str,
        action: str,
    ) -> None:
        if action != "cancel":
            return
        if previous_state != runtime.PaymentStates.waiting_for_receipt.state:
            return
        data = await state.get_data()
        request_id = int(data.get("payment_request_id") or 0)
        user = getattr(event, "from_user", None)
        telegram_id = int(getattr(user, "id", 0) or 0)
        if request_id and telegram_id:
            runtime.cancel_payment_request(request_id, telegram_id)

    def shop_id_escape_markup(telegram_id: int) -> Any:
        base = runtime.main_menu_for_user(telegram_id)
        rows = [list(row) for row in base.keyboard]
        lang = runtime.get_user_language(telegram_id)
        cancel_text = "❌ Bekor qilish" if lang == "uz" else "❌ Отмена"
        if not any(
            str(getattr(button, "text", "") or "") == cancel_text
            for row in rows
            for button in row
        ):
            rows.append([runtime.KeyboardButton(text=cancel_text)])
        return runtime.ReplyKeyboardMarkup(
            keyboard=rows,
            resize_keyboard=True,
            input_field_placeholder=(
                "Shop ID kiriting yoki bekor qiling"
                if lang == "uz"
                else "Введите Shop ID или отмените"
            ),
        )

    async def refresh_shop_id_prompt(
        state: Any,
        event: Any,
        current_state: str,
        previous_state: str | None,
    ) -> None:
        del state, previous_state
        if current_state != runtime.ConnectStates.waiting_for_shop_id.state:
            return
        user = getattr(event, "from_user", None)
        telegram_id = int(getattr(user, "id", 0) or 0)
        if not telegram_id:
            return
        target_message = getattr(event, "message", None) or event
        if target_message is None:
            return
        lang = runtime.get_user_language(telegram_id)
        text = (
            "🏪 Boshqa Shop ID ni yuboring yoki <b>❌ Bekor qilish</b> tugmasini bosing. "
            "Asosiy menyu tugmalari ham ishlaydi."
            if lang == "uz"
            else "🏪 Отправьте другой Shop ID или нажмите <b>❌ Отмена</b>. "
            "Кнопки главного меню тоже работают."
        )
        await runtime.answer_message(
            target_message,
            text,
            reply_markup=shop_id_escape_markup(telegram_id),
        )

    navigation_texts = collect_global_navigation_texts(vars(runtime)) | frozenset(
        getattr(runtime, "ADMIN_NAVIGATION_TEXTS", ())
    )
    callback_prefixes = tuple(runtime.LIMITED_ALLOWED_CALLBACK_PREFIXES)
    waiting_shop_id_states = (runtime.ConnectStates.waiting_for_shop_id.state,)
    runtime.dp.message.outer_middleware(
        FSMNavigationEscapeMiddleware(
            global_texts=navigation_texts,
            before_clear=before_clear,
        )
    )
    runtime.dp.callback_query.outer_middleware(
        FSMCallbackNavigationEscapeMiddleware(
            global_prefixes=callback_prefixes,
        )
    )
    runtime.dp.message.outer_middleware(
        FSMWaitingPromptMiddleware(
            waiting_states=waiting_shop_id_states,
            prompt_hook=refresh_shop_id_prompt,
        )
    )
    runtime.dp.callback_query.outer_middleware(
        FSMWaitingPromptMiddleware(
            waiting_states=waiting_shop_id_states,
            prompt_hook=refresh_shop_id_prompt,
        )
    )
    setattr(runtime, _INSTALL_MARKER, True)
    logging.getLogger("app.fsm_navigation").info(
        "FSM_NAVIGATION_RUNTIME_LOADED: entrypoint_agnostic=True texts=%s callbacks=%s",
        len(navigation_texts),
        len(callback_prefixes),
    )
    return True


if __name__ == "__main__":
    import main

    install_fsm_navigation_runtime(main)
    asyncio.run(main.main())
