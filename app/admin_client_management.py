from __future__ import annotations

import logging
from collections.abc import MutableMapping
from html import escape
from typing import TYPE_CHECKING, Any

from aiogram import F
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)

if TYPE_CHECKING:
    from aiogram.types import InaccessibleMessage

LOGGER = logging.getLogger(__name__)
_REGISTERED_DISPATCHERS: set[int] = set()


class AdminClientManagementStates(StatesGroup):
    waiting_for_id = State()


_ACTION_SPECS: dict[str, tuple[str, str, int | None]] = {
    "d": ("subscriptions.manage", "client.demo_reset", None),
    "3": ("subscriptions.manage", "client.subscription_extend", 30),
    "9": ("subscriptions.manage", "client.subscription_extend", 90),
    "b": ("users.block", "client.block", None),
    "u": ("users.block", "client.unblock", None),
}


def _uz(lang: str) -> bool:
    return str(lang or "").strip().lower() == "uz"


def _target_id(value: Any) -> int | None:
    text = str(value or "").strip()
    if not text.isdigit():
        return None
    result = int(text)
    return result if 0 < result < 10**20 else None


def _user_dict(user: Any) -> dict[str, Any]:
    if user is None:
        return {}
    if isinstance(user, dict):
        return dict(user)
    try:
        return dict(user)
    except (TypeError, ValueError):
        return {}


def _client_snapshot(
    runtime: MutableMapping[str, Any],
    target_id: int,
) -> dict[str, Any] | None:
    user = _user_dict(runtime["db"].get_user(int(target_id)))
    if not user:
        return None

    subscription = runtime["ensure_subscription"](int(target_id))
    shops: list[dict[str, Any]] = []
    for raw_shop in runtime["db"].list_shops(int(target_id)) or []:
        shop = _user_dict(raw_shop)
        try:
            shop_id = int(shop["shop_id"]) if shop.get("shop_id") is not None else 0
        except (TypeError, ValueError):
            continue
        if shop_id <= 0:
            continue
        shops.append(
            {
                "shop_id": shop_id,
                "title": str(shop.get("title") or "").strip(),
                "mode": runtime["get_shop_connection_mode"](
                    int(target_id),
                    shop_id,
                ),
            }
        )

    return {
        "telegram_id": int(target_id),
        "username": str(user.get("username") or "").strip(),
        "first_name": str(user.get("first_name") or "").strip(),
        "created_at": user.get("created_at"),
        "updated_at": user.get("updated_at"),
        "token_connected_at": user.get("token_connected_at"),
        "connected": bool(user.get("uzum_token_encrypted")),
        "default_shop_id": user.get("default_shop_id"),
        "shops": shops,
        "trial_started_at": subscription.get("trial_started_at"),
        "trial_until": subscription.get("trial_until"),
        "subscription_until": subscription.get("subscription_until"),
        "blocked": bool(int(subscription.get("blocked") or 0)),
        "access_level": runtime["subscription_access_level"](int(target_id)),
        "is_admin": bool(runtime["is_admin"](int(target_id))),
    }


def _access_text(level: str, lang: str) -> str:
    if _uz(lang):
        return {
            "admin": "👑 administrator",
            "paid": "✅ obuna faol",
            "trial": "🎁 demo faol",
            "pending": "⏳ demo ulanishdan keyin boshlanadi",
            "expired": "⌛ kirish tugagan",
            "blocked": "⛔ bloklangan",
        }.get(level, "—")
    return {
        "admin": "👑 администратор",
        "paid": "✅ подписка активна",
        "trial": "🎁 демо активно",
        "pending": "⏳ демо начнётся после подключения",
        "expired": "⌛ доступ закончился",
        "blocked": "⛔ заблокирован",
    }.get(level, "—")


def _client_card(
    snapshot: dict[str, Any],
    *,
    lang: str,
    format_datetime: Any,
    notice: str = "",
) -> str:
    uz = _uz(lang)
    first_name = str(snapshot.get("first_name") or "").strip()
    username = str(snapshot.get("username") or "").strip()
    shops = list(snapshot.get("shops") or [])
    connected = bool(snapshot.get("connected"))
    blocked = bool(snapshot.get("blocked"))

    lines = []
    if notice:
        lines.extend([notice, ""])
    lines.extend(
        [
            "👤 <b>Mijozni boshqarish</b>" if uz else "👤 <b>Управление клиентом</b>",
            "",
            f"Telegram ID: <code>{int(snapshot['telegram_id'])}</code>",
            (f"Ism: <b>{escape(first_name)}</b>" if uz else f"Имя: <b>{escape(first_name)}</b>")
            if first_name
            else ("Ism: —" if uz else "Имя: —"),
            f"Username: @{escape(username)}" if username else "Username: —",
            (
                f"Holat: <b>{_access_text(str(snapshot.get('access_level')), lang)}</b>"
                if uz
                else f"Статус: <b>{_access_text(str(snapshot.get('access_level')), lang)}</b>"
            ),
            (
                f"Demo boshlangan: <b>{format_datetime(snapshot.get('trial_started_at'))}</b>"
                if uz
                else f"Демо началось: <b>{format_datetime(snapshot.get('trial_started_at'))}</b>"
            ),
            (
                f"Demo muddati: <b>{format_datetime(snapshot.get('trial_until'))}</b>"
                if uz
                else f"Демо до: <b>{format_datetime(snapshot.get('trial_until'))}</b>"
            ),
            (
                f"Obuna muddati: <b>{format_datetime(snapshot.get('subscription_until'))}</b>"
                if uz
                else f"Подписка до: <b>{format_datetime(snapshot.get('subscription_until'))}</b>"
            ),
            "",
            (
                f"Uzum: <b>{'✅ ulangan' if connected else '❌ ulanmagan'}</b>"
                if uz
                else f"Uzum: <b>{'✅ подключён' if connected else '❌ не подключён'}</b>"
            ),
            (
                f"Do‘konlar: <b>{len(shops)}</b>"
                if uz
                else f"Магазины: <b>{len(shops)}</b>"
            ),
        ]
    )

    manager_mode = str(snapshot.get("manager_mode") or "manager")
    for shop in shops[:10]:
        shop_id = int(shop["shop_id"])
        title = escape(str(shop.get("title") or "—")[:80])
        mode = (
            "to‘liq" if uz else "полное"
        ) if str(shop.get("mode")) == manager_mode else "API"
        default_mark = (
            " ⭐"
            if str(snapshot.get("default_shop_id") or "") == str(shop_id)
            else ""
        )
        lines.append(
            f"• <code>{shop_id}</code>{default_mark} · {title} · <b>{mode}</b>"
        )
    if len(shops) > 10:
        remaining = len(shops) - 10
        lines.append(
            f"• … yana {remaining}" if uz else f"• … ещё {remaining}"
        )

    lines.extend(
        [
            "",
            (
                f"Botda: <b>{format_datetime(snapshot.get('created_at'))}</b> dan"
                if uz
                else f"В боте с: <b>{format_datetime(snapshot.get('created_at'))}</b>"
            ),
        ]
    )
    if blocked and snapshot.get("access_level") != "blocked":
        lines.append("⛔ Blok belgisi o‘rnatilgan" if uz else "⛔ Установлена блокировка")
    return "\n".join(lines)


def _actions_markup(
    runtime: MutableMapping[str, Any],
    *,
    actor_id: int,
    snapshot: dict[str, Any],
    lang: str,
) -> InlineKeyboardMarkup:
    target_id = int(snapshot["telegram_id"])
    uz = _uz(lang)
    rows: list[list[InlineKeyboardButton]] = []
    protected = bool(snapshot.get("is_admin"))

    if not protected and runtime["has_admin_permission"](
        actor_id, "subscriptions.manage"
    ):
        rows.append(
            [
                InlineKeyboardButton(
                    text="🎁 Demoni tiklash" if uz else "🎁 Сбросить демо",
                    callback_data=f"acma:d:{target_id}",
                )
            ]
        )
        rows.append(
            [
                InlineKeyboardButton(
                    text="➕ 30 kun" if uz else "➕ 30 дней",
                    callback_data=f"acma:3:{target_id}",
                ),
                InlineKeyboardButton(
                    text="➕ 90 kun" if uz else "➕ 90 дней",
                    callback_data=f"acma:9:{target_id}",
                ),
            ]
        )

    if not protected and runtime["has_admin_permission"](actor_id, "users.block"):
        if snapshot.get("blocked"):
            rows.append(
                [
                    InlineKeyboardButton(
                        text="✅ Blokdan chiqarish" if uz else "✅ Разблокировать",
                        callback_data=f"acma:u:{target_id}",
                    )
                ]
            )
        else:
            rows.append(
                [
                    InlineKeyboardButton(
                        text="⛔ Bloklash" if uz else "⛔ Заблокировать",
                        callback_data=f"acma:b:{target_id}",
                    )
                ]
            )

    rows.append(
        [
            InlineKeyboardButton(
                text="🔄 Yangilash" if uz else "🔄 Обновить",
                callback_data=f"acmr:{target_id}",
            ),
            InlineKeyboardButton(
                text="🔎 Boshqa mijoz" if uz else "🔎 Другой клиент",
                callback_data="acms",
            ),
        ]
    )
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _confirmation_text(
    code: str,
    target_id: int,
    *,
    lang: str,
) -> str:
    uz = _uz(lang)
    descriptions = {
        "d": (
            "Demo hisoblagichini tiklash. Agar do‘kon ulangan bo‘lsa, yangi 3 kun darhol boshlanadi."
            if uz
            else "Сбросить демо. Если магазин подключён, новые 3 дня начнутся сразу."
        ),
        "3": (
            "Kirishni 30 kunga uzaytirish va blokni olib tashlash."
            if uz
            else "Продлить доступ на 30 дней и снять блокировку."
        ),
        "9": (
            "Kirishni 90 kunga uzaytirish va blokni olib tashlash."
            if uz
            else "Продлить доступ на 90 дней и снять блокировку."
        ),
        "b": "Mijozni bloklash." if uz else "Заблокировать клиента.",
        "u": "Mijozni blokdan chiqarish." if uz else "Разблокировать клиента.",
    }
    return (
        "⚠️ <b>Amalni tasdiqlang</b>\n\n"
        if uz
        else "⚠️ <b>Подтвердите действие</b>\n\n"
    ) + (
        f"Mijoz: <code>{target_id}</code>\n{descriptions[code]}\n\nTugma 5 daqiqa amal qiladi."
        if uz
        else f"Клиент: <code>{target_id}</code>\n{descriptions[code]}\n\nКнопка действует 5 минут."
    )


def _confirmation_markup(
    code: str,
    target_id: int,
    token: str,
    *,
    lang: str,
) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="✅ Tasdiqlash" if _uz(lang) else "✅ Подтвердить",
                    callback_data=f"acmc:{code}:{target_id}:{token}",
                )
            ],
            [
                InlineKeyboardButton(
                    text="❌ Bekor qilish" if _uz(lang) else "❌ Отмена",
                    callback_data=f"acmr:{target_id}",
                )
            ],
        ]
    )


async def _safe_edit(
    runtime: MutableMapping[str, Any],
    message: Any,
    text: str,
    reply_markup: InlineKeyboardMarkup,
) -> None:
    try:
        await message.edit_text(text, reply_markup=reply_markup)
    except TelegramBadRequest:
        await runtime["answer_message"](
            message,
            text,
            reply_markup=reply_markup,
        )


async def _show_card(
    runtime: MutableMapping[str, Any],
    message: Any,
    *,
    actor_id: int,
    target_id: int,
    lang: str,
    edit: bool,
    notice: str = "",
) -> bool:
    snapshot = _client_snapshot(runtime, target_id)
    if snapshot is None:
        text = (
            f"❌ <code>{target_id}</code> Telegram ID foydalanuvchisi topilmadi."
            if _uz(lang)
            else f"❌ Пользователь с Telegram ID <code>{target_id}</code> не найден."
        )
        await runtime["answer_message"](
            message,
            text,
            reply_markup=runtime["admin_menu_for_user"](actor_id, "clients"),
        )
        return False

    snapshot["manager_mode"] = runtime["CONNECTION_MODE_MANAGER"]
    text = _client_card(
        snapshot,
        lang=lang,
        format_datetime=runtime["_fmt_dt"],
        notice=notice,
    )
    markup = _actions_markup(
        runtime,
        actor_id=actor_id,
        snapshot=snapshot,
        lang=lang,
    )
    if edit:
        await _safe_edit(runtime, message, text, markup)
    else:
        await runtime["answer_message"](message, text, reply_markup=markup)
    return True


def _permission_denied(lang: str) -> str:
    return "⛔ Huquqlar yetarli emas." if _uz(lang) else "⛔ Недостаточно прав."


def register_admin_client_management(runtime: MutableMapping[str, Any]) -> None:
    """Register a Telegram-ID client card with confirmed admin actions."""

    dispatcher = runtime["dp"]
    identity = id(dispatcher)
    if identity in _REGISTERED_DISPATCHERS:
        return
    _REGISTERED_DISPATCHERS.add(identity)

    async def prompt_for_id(
        message: Message | InaccessibleMessage,
        state: FSMContext,
        actor_id: int,
        lang: str,
    ) -> None:
        await state.clear()
        await state.set_state(AdminClientManagementStates.waiting_for_id)
        await runtime["answer_message"](
            message,
            (
                "👤 <b>Mijozni boshqarish</b>\n\nMijozning Telegram ID raqamini yuboring.\n"
                "Misol: <code>1139133259</code>"
                if _uz(lang)
                else "👤 <b>Управление клиентом</b>\n\nОтправьте Telegram ID клиента.\n"
                "Пример: <code>1139133259</code>"
            ),
            reply_markup=runtime["admin_menu_for_user"](actor_id, "clients"),
        )

    @dispatcher.message(Command("client"))
    async def client_command(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        if not runtime["has_admin_permission"](actor_id, "users.view"):
            await runtime["answer_message"](message, _permission_denied(lang))
            return
        parts = str(message.text or "").split(maxsplit=1)
        target_id = _target_id(parts[1] if len(parts) > 1 else "")
        if target_id is None:
            await prompt_for_id(message, state, actor_id, lang)
            return
        await state.clear()
        shown = await _show_card(
            runtime,
            message,
            actor_id=actor_id,
            target_id=target_id,
            lang=lang,
            edit=False,
        )
        if shown:
            runtime["access_control"].audit(
                actor_id=actor_id,
                action="client.management.view",
                target_type="user",
                target_id=str(target_id),
            )

    @dispatcher.message(
        F.text.in_({"👤 Управление клиентом", "👤 Mijozni boshqarish"})
    )
    async def client_management_button(
        message: Message,
        state: FSMContext,
    ) -> None:
        actor_id = runtime["upsert_from_message"](message)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        if not runtime["has_admin_permission"](actor_id, "users.view"):
            await runtime["answer_message"](message, _permission_denied(lang))
            return
        await prompt_for_id(message, state, actor_id, lang)

    @dispatcher.message(AdminClientManagementStates.waiting_for_id)
    async def client_id_received(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        if not runtime["has_admin_permission"](actor_id, "users.view"):
            await state.clear()
            await runtime["answer_message"](message, _permission_denied(lang))
            return
        target_id = _target_id(message.text)
        if target_id is None:
            await runtime["answer_message"](
                message,
                "Faqat Telegram ID raqamlarini yuboring."
                if _uz(lang)
                else "Отправьте Telegram ID только цифрами.",
                reply_markup=runtime["admin_menu_for_user"](actor_id, "clients"),
            )
            return
        await state.clear()
        shown = await _show_card(
            runtime,
            message,
            actor_id=actor_id,
            target_id=target_id,
            lang=lang,
            edit=False,
        )
        if shown:
            runtime["access_control"].audit(
                actor_id=actor_id,
                action="client.management.view",
                target_type="user",
                target_id=str(target_id),
            )

    @dispatcher.callback_query(F.data == "acms")
    async def client_search_again(
        callback: CallbackQuery,
        state: FSMContext,
    ) -> None:
        if not callback.from_user or not callback.message:
            return
        actor_id = int(callback.from_user.id)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        if not runtime["has_admin_permission"](actor_id, "users.view"):
            await callback.answer(_permission_denied(lang), show_alert=True)
            return
        await callback.answer()
        await prompt_for_id(callback.message, state, actor_id, lang)

    @dispatcher.callback_query(F.data.startswith("acmr:"))
    async def client_card_refresh(callback: CallbackQuery) -> None:
        if not callback.from_user or not callback.message:
            return
        actor_id = int(callback.from_user.id)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        if not runtime["has_admin_permission"](actor_id, "users.view"):
            await callback.answer(_permission_denied(lang), show_alert=True)
            return
        target_id = _target_id(str(callback.data or "").split(":", 1)[-1])
        if target_id is None:
            await callback.answer("Некорректный ID", show_alert=True)
            return
        await _show_card(
            runtime,
            callback.message,
            actor_id=actor_id,
            target_id=target_id,
            lang=lang,
            edit=True,
        )
        await callback.answer()

    @dispatcher.callback_query(F.data.startswith("acma:"))
    async def client_action_request(callback: CallbackQuery) -> None:
        if not callback.from_user or not callback.message:
            return
        actor_id = int(callback.from_user.id)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        parts = str(callback.data or "").split(":")
        if len(parts) != 3 or parts[1] not in _ACTION_SPECS:
            await callback.answer("Некорректное действие", show_alert=True)
            return
        code = parts[1]
        target_id = _target_id(parts[2])
        permission, action, days = _ACTION_SPECS[code]
        if target_id is None or not runtime["has_admin_permission"](
            actor_id, permission
        ):
            await callback.answer(_permission_denied(lang), show_alert=True)
            return
        if runtime["db"].get_user(target_id) is None:
            await callback.answer("Пользователь не найден", show_alert=True)
            return
        if runtime["is_admin"](target_id):
            await callback.answer(
                "Аккаунт администратора защищён",
                show_alert=True,
            )
            return

        token = runtime["issue_confirmation"](
            runtime["db"].connect,
            actor_id=actor_id,
            action=action,
            target_id=str(target_id),
            details={"days": days} if days else {},
        )
        runtime["access_control"].audit(
            actor_id=actor_id,
            action=f"{action}.requested",
            target_type="user",
            target_id=str(target_id),
            details={"days": days} if days else {},
        )
        markup = _confirmation_markup(
            code,
            target_id,
            token,
            lang=lang,
        )
        if len((markup.inline_keyboard[0][0].callback_data or "").encode("utf-8")) > 64:
            LOGGER.error("Admin client confirmation callback exceeds Telegram limit")
            await callback.answer("Не удалось создать подтверждение", show_alert=True)
            return
        await _safe_edit(
            runtime,
            callback.message,
            _confirmation_text(code, target_id, lang=lang),
            markup,
        )
        await callback.answer()

    @dispatcher.callback_query(F.data.startswith("acmc:"))
    async def client_action_confirm(callback: CallbackQuery) -> None:
        if not callback.from_user or not callback.message:
            return
        actor_id = int(callback.from_user.id)
        lang = runtime["normalize_lang"](runtime["get_user_language"](actor_id))
        parts = str(callback.data or "").split(":", 3)
        if len(parts) != 4 or parts[1] not in _ACTION_SPECS:
            await callback.answer("Некорректное подтверждение", show_alert=True)
            return
        code = parts[1]
        target_id = _target_id(parts[2])
        permission, action, days = _ACTION_SPECS[code]
        if target_id is None or not runtime["has_admin_permission"](
            actor_id, permission
        ):
            await callback.answer(_permission_denied(lang), show_alert=True)
            return
        if runtime["db"].get_user(target_id) is None:
            await callback.answer("Пользователь не найден", show_alert=True)
            return
        if runtime["is_admin"](target_id):
            await callback.answer("Аккаунт администратора защищён", show_alert=True)
            return
        if not runtime["consume_confirmation"](
            runtime["db"].connect,
            actor_id=actor_id,
            action=action,
            target_id=str(target_id),
            token=parts[3],
        ):
            await callback.answer(
                "Tasdiqlash muddati tugagan yoki ishlatilgan"
                if _uz(lang)
                else "Подтверждение истекло или уже использовано",
                show_alert=True,
            )
            return

        try:
            if code == "d":
                result, trial_until = runtime["reset_client_demo"](target_id)
                if result == "blocked":
                    notice = (
                        "ℹ️ Mijoz bloklangan. Demo o‘zgarmadi."
                        if _uz(lang)
                        else "ℹ️ Клиент заблокирован. Демо не изменено."
                    )
                elif result == "paid":
                    notice = (
                        "ℹ️ Faol pullik obuna bor. Demo o‘zgarmadi."
                        if _uz(lang)
                        else "ℹ️ Есть оплаченная подписка. Демо не изменено."
                    )
                elif result == "started":
                    until_text = runtime["_fmt_dt"](trial_until)
                    notice = (
                        f"✅ Demo tiklandi: {until_text} gacha."
                        if _uz(lang)
                        else f"✅ Демо сброшено и запущено до {until_text}."
                    )
                else:
                    notice = (
                        "✅ Demo tiklandi. 3 kun do‘kon ulangandan keyin boshlanadi."
                        if _uz(lang)
                        else "✅ Демо сброшено. 3 дня начнутся после подключения магазина."
                    )
                details = {"result": result}
            elif code in {"3", "9"} and days is not None:
                new_until = runtime["extend_subscription_days"](target_id, days)
                until_text = runtime["_fmt_dt"](new_until)
                notice = (
                    f"✅ Kirish {days} kunga uzaytirildi: {until_text} gacha."
                    if _uz(lang)
                    else f"✅ Доступ продлён на {days} дней до {until_text}."
                )
                target_lang = runtime["normalize_lang"](
                    runtime["get_user_language"](target_id)
                )
                await runtime["send_critical_client_message"](
                    target_id,
                    (
                        f"✅ Obunangiz {days} kunga uzaytirildi.\n"
                        f"Faol: <b>{until_text}</b> gacha."
                        if _uz(target_lang)
                        else f"✅ Ваша подписка продлена на {days} дней.\n"
                        f"Активна до: <b>{until_text}</b>."
                    ),
                    event_key=f"subscription:extended:{target_id}:{until_text}",
                    reply_markup=runtime["main_menu_for_user"](target_id),
                )
                details = {"days": days, "until": until_text}
            elif code == "b":
                runtime["set_blocked"](target_id, True)
                notice = "✅ Mijoz bloklandi." if _uz(lang) else "✅ Клиент заблокирован."
                details = {"blocked": True}
            else:
                runtime["set_blocked"](target_id, False)
                notice = (
                    "✅ Mijoz blokdan chiqarildi."
                    if _uz(lang)
                    else "✅ Клиент разблокирован."
                )
                details = {"blocked": False}
        except Exception:
            LOGGER.exception(
                "Admin client action failed actor=%s target=%s action=%s",
                actor_id,
                target_id,
                action,
            )
            await callback.answer(
                "Amalni bajarib bo‘lmadi"
                if _uz(lang)
                else "Не удалось выполнить действие",
                show_alert=True,
            )
            return

        runtime["access_control"].audit(
            actor_id=actor_id,
            action=action,
            target_type="user",
            target_id=str(target_id),
            details=details,
        )
        await _show_card(
            runtime,
            callback.message,
            actor_id=actor_id,
            target_id=target_id,
            lang=lang,
            edit=True,
            notice=notice,
        )
        await callback.answer("Готово")


__all__ = [
    "AdminClientManagementStates",
    "register_admin_client_management",
]
