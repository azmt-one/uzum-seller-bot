from __future__ import annotations

from collections.abc import Collection, Mapping, MutableMapping
from dataclasses import dataclass
from typing import Any

from aiogram import F
from aiogram.fsm.context import FSMContext
from aiogram.types import KeyboardButton, Message, ReplyKeyboardMarkup

from app.access_control import PERMISSIONS


@dataclass(frozen=True)
class AdminAction:
    ru: str
    uz: str
    permissions: tuple[str, ...]
    handler: str = ""

    def label(self, lang: str) -> str:
        return self.uz if lang == "uz" else self.ru


@dataclass(frozen=True)
class AdminSection:
    ru: str
    uz: str
    hint_ru: str
    hint_uz: str
    actions: tuple[AdminAction, ...]
    permissions: tuple[str, ...] = ()

    def label(self, lang: str) -> str:
        return self.uz if lang == "uz" else self.ru


CLIENT_CARD = AdminAction(
    "👤 Управление клиентом", "👤 Mijozni boshqarish", ("users.view",)
)
SECTIONS = {
    "clients": AdminSection(
        "👥 Клиенты",
        "👥 Mijozlar",
        "Найдите клиента по Telegram ID: его магазины, доступ и действия — в карточке.",
        "Mijozni Telegram ID orqali toping: do‘konlari, kirishi va amallari kartada.",
        (
            CLIENT_CARD,
            AdminAction("👥 Пользователи", "👥 Foydalanuvchilar", ("users.view",)),
            AdminAction("⛔ Заблокированные", "⛔ Bloklanganlar", ("users.view",)),
        ),
    ),
    "billing": AdminSection(
        "💳 Оплаты и демо",
        "💳 To‘lovlar va demo",
        "Чеки и сроки доступа находятся здесь. Для действий с демо и подпиской "
        "откройте «Управление клиентом» и укажите Telegram ID.",
        "Cheklar va kirish muddatlari shu yerda. Demo va obuna amallari uchun "
        "«Mijozni boshqarish» tugmasini bosing va Telegram ID kiriting.",
        (
            AdminAction("💳 Оплаты", "💳 To‘lovlar", ("payments.view",)),
            AdminAction(
                "⏳ Скоро заканчиваются", "⏳ Tugayotganlar", ("subscriptions.manage",)
            ),
            CLIENT_CARD,
        ),
        ("payments.view", "subscriptions.manage"),
    ),
    "connections": AdminSection(
        "🔌 Подключения",
        "🔌 Ulanishlar",
        "Подключения клиентов и заявки на полный доступ к Uzum. "
        "«Проверить подключение» проверяет ваш собственный активный магазин.",
        "Mijozlar ulanishlari va Uzum to‘liq kirish so‘rovlari. "
        "«Ulanishni tekshirish» sizning faol do‘koningizni tekshiradi.",
        (
            AdminAction(
                "🔌 Подключения Uzum", "🔌 Uzum ulanishlari", ("connections.view",)
            ),
            AdminAction(
                "📥 Заявки на подключение",
                "📥 Ulanish so‘rovlari",
                ("connections.view",),
                "staff_connections_admin",
            ),
            AdminAction(
                "🩺 Сессия менеджера",
                "🩺 Menejer sessiyasi",
                ("connections.view",),
                "manager_health_admin",
            ),
            AdminAction(
                "✅ Проверить подключение",
                "✅ Ulanishni tekshirish",
                ("connections.view",),
            ),
            AdminAction(
                "🎥 Видеоинструкция", "🎥 API ulash videosi", ("connections.view",)
            ),
        ),
    ),
    "broadcasts": AdminSection(
        "📢 Рассылки",
        "📢 Ommaviy xabarlar",
        "Создайте сообщение и проверьте текст и аудиторию. "
        "Отправка начнётся только после отдельного подтверждения.",
        "Xabar yarating, matn va auditoriyani tekshiring. "
        "Yuborish faqat alohida tasdiqdan keyin boshlanadi.",
        (AdminAction("📢 Рассылка", "📢 Xabar yuborish", ("broadcast.manage",)),),
    ),
    "system": AdminSection(
        "⚙️ Система",
        "⚙️ Tizim",
        "Состояние бота, проблемные уведомления и служебные инструменты. "
        "Диагностика потерь — техническая проверка выбранного магазина.",
        "Bot holati, muammoli bildirishnomalar va xizmat vositalari. "
        "Yo‘qotish diagnostikasi tanlangan do‘konning texnik tekshiruvidir.",
        (
            AdminAction(
                "🩺 Состояние бота", "🩺 Bot holati", ("health.view",), "admin_health"
            ),
            AdminAction(
                "🔔 Ошибки уведомлений",
                "🔔 Bildirishnoma xatolari",
                ("health.view",),
                "admin_dead_letters",
            ),
            AdminAction(
                "📊 Показатели бота",
                "📊 Bot ko‘rsatkichlari",
                ("analytics.view",),
                "admin_product_metrics",
            ),
            AdminAction(
                "🧪 Диагностика потерь",
                "🧪 Yo‘qotish diagnostikasi",
                ("health.view", "connections.view"),
            ),
            AdminAction("📦 Бэкап базы", "📦 Baza zaxirasi", ("*",)),
            AdminAction(
                "🔐 Роли доступа", "🔐 Kirish rollari", ("roles.manage",), "admin_roles"
            ),
        ),
    ),
}
BACK_LABELS = ("⬅️ Админ", "⬅️ Admin")
SECTION_BY_LABEL = {
    label: key
    for key, section in SECTIONS.items()
    for label in (section.ru, section.uz)
}
NEW_ACTIONS = {
    label: action
    for section in SECTIONS.values()
    for action in section.actions
    if action.handler
    for label in (action.ru, action.uz)
}
ADMIN_NAVIGATION_TEXTS = frozenset(
    (
        *SECTION_BY_LABEL,
        *BACK_LABELS,
        "⬅️ Главное меню",
        "⬅️ Asosiy menyu",
        *(
            label
            for section in SECTIONS.values()
            for action in section.actions
            for label in (action.ru, action.uz)
        ),
    )
)


def permissions_for_roles(roles: Collection[str]) -> frozenset[str]:
    return frozenset(
        permission for role in roles for permission in PERMISSIONS.get(role, ())
    )


def permits(grants: Collection[str], required: Collection[str]) -> bool:
    return "*" in grants or all(permission in grants for permission in required)


def visible_sections(grants: Collection[str]) -> tuple[str, ...]:
    if not permits(grants, ("users.view",)):
        return ()
    return tuple(
        key
        for key, section in SECTIONS.items()
        if (
            not section.permissions
            or any(permits(grants, (p,)) for p in section.permissions)
        )
        and any(permits(grants, action.permissions) for action in section.actions)
    )


def build_admin_keyboard(
    lang: str,
    grants: Collection[str],
    section: str = "root",
) -> ReplyKeyboardMarkup:
    visible = visible_sections(grants)
    is_section = section in visible
    if is_section:
        labels = [
            action.label(lang)
            for action in SECTIONS[section].actions
            if permits(grants, action.permissions)
        ]
        title = SECTIONS[section].label(lang)
    else:
        labels = [SECTIONS[key].label(lang) for key in visible]
        title = "Admin" if lang == "uz" else "Админ"
    rows = [
        [KeyboardButton(text=label) for label in labels[i : i + 2]]
        for i in range(0, len(labels), 2)
    ]
    back = [KeyboardButton(text=BACK_LABELS[lang == "uz"])] if is_section else []
    rows.append(
        back + [KeyboardButton(text="🏠 Asosiy" if lang == "uz" else "🏠 Главное")]
    )
    return ReplyKeyboardMarkup(
        keyboard=rows, resize_keyboard=True, input_field_placeholder=title
    )


def grants_for_user(runtime: Mapping[str, Any], actor_id: int | None) -> frozenset[str]:
    if actor_id is None:
        return frozenset()
    return permissions_for_roles(runtime["access_control"].roles_for(int(actor_id)))


def menu_for_user(
    runtime: Mapping[str, Any],
    actor_id: int | None,
    section: str = "root",
) -> ReplyKeyboardMarkup:
    grants = grants_for_user(runtime, actor_id)
    if not permits(grants, ("users.view",)):
        return runtime["main_menu_for_user"](actor_id)
    return build_admin_keyboard(runtime["get_user_language"](actor_id), grants, section)


def panel_text(stats: Mapping[str, Any], lang: str, grants: Collection[str]) -> str:
    if lang == "uz":
        lines = [
            "👑 <b>Admin</b>",
            "",
            f"👥 Mijozlar: <b>{int(stats['total_users'])}</b>",
            f"🔌 Uzum ulangan: <b>{int(stats['connected'])}</b>",
            f"✅ Faol kirishlar: <b>{int(stats['active'])}</b>",
        ]
        if permits(grants, ("payments.view",)):
            lines.append(
                f"🧾 Tekshirishdagi cheklar: <b>{int(stats['pending_receipts'])}</b>"
            )
        lines.extend(("", "Quyidagi bo‘limni tanlang."))
    else:
        lines = [
            "👑 <b>Админ</b>",
            "",
            f"👥 Клиентов: <b>{int(stats['total_users'])}</b>",
            f"🔌 Подключили Uzum: <b>{int(stats['connected'])}</b>",
            f"✅ Активных доступов: <b>{int(stats['active'])}</b>",
        ]
        if permits(grants, ("payments.view",)):
            lines.append(
                f"🧾 Чеков на проверке: <b>{int(stats['pending_receipts'])}</b>"
            )
        lines.extend(("", "Выберите раздел ниже."))
    return "\n".join(lines)


def section_text(
    key: str,
    lang: str,
    grants: Collection[str],
    stats: Mapping[str, Any],
) -> str:
    section = SECTIONS[key]
    uz = lang == "uz"
    lines = [
        f"<b>{section.label(lang)}</b>",
        "",
        section.hint_uz if uz else section.hint_ru,
    ]
    if key == "clients":
        for ru, uz_label, field in (
            ("Платных", "Pullik", "paid"),
            ("Демо", "Demo", "trial"),
            ("Демо ещё не запущено", "Demo hali boshlanmagan", "pending"),
            ("Срок закончился", "Muddati tugagan", "expired"),
            ("Заблокированы", "Bloklangan", "blocked"),
        ):
            lines.append(f"{uz_label if uz else ru}: <b>{int(stats[field])}</b>")
    elif key == "billing":
        if permits(grants, ("payments.view",)):
            for ru, uz_label, field in (
                ("Оплаты сегодня", "Bugungi to‘lovlar", "payments_today"),
                ("Оплаты за 30 дней", "30 kunlik to‘lovlar", "payments_30"),
            ):
                money = f"{int(stats[field]):,}".replace(",", " ")
                lines.append(
                    f"{uz_label if uz else ru}: <b>{money}</b> {'so‘m' if uz else 'сум'}"
                )
        if permits(grants, ("subscriptions.manage",)):
            lines.append(
                "\nDemo: mijoz kartasi → «🎁 Demoni tiklash» → tasdiqlash.\n"
                "Avvalgi buyruq ham ishlaydi: <code>/reset_trial TELEGRAM_ID</code>"
                if uz
                else "\nДемо: карточка клиента → «🎁 Сбросить демо» → подтверждение.\n"
                "Старая команда тоже работает: <code>/reset_trial TELEGRAM_ID</code>"
            )
    elif key == "connections":
        lines.extend(
            (
                f"API: <b>{int(stats['api_only_connected'])}</b>",
                f"API + {'menejer' if uz else 'менеджер'}: <b>{int(stats['manager_connected'])}</b>",
            )
        )
    return "\n".join(lines)


def register_admin_navigation(runtime: MutableMapping[str, Any]) -> None:
    if runtime.get("_ADMIN_NAVIGATION_REGISTERED"):
        return
    dispatcher = runtime["dp"]

    async def denied(message: Message, actor_id: int) -> None:
        await runtime["answer_message"](
            message,
            "⛔ Huquqlar yetarli emas."
            if runtime["get_user_language"](actor_id) == "uz"
            else "⛔ Недостаточно прав.",
            reply_markup=menu_for_user(runtime, actor_id),
        )

    @dispatcher.message(F.text.in_(set(SECTION_BY_LABEL)))
    async def admin_section(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        grants = grants_for_user(runtime, actor_id)
        key = SECTION_BY_LABEL[str(message.text)]
        if key not in visible_sections(grants):
            await denied(message, actor_id)
            return
        await state.clear()
        lang = runtime["get_user_language"](actor_id)
        runtime["init_business_tables"]()
        stats = (
            runtime["get_admin_stats"]()
            if key in {"clients", "billing", "connections"}
            else {}
        )
        await runtime["answer_message"](
            message,
            section_text(key, lang, grants, stats),
            reply_markup=build_admin_keyboard(lang, grants, key),
        )

    @dispatcher.message(F.text.in_(set(BACK_LABELS)))
    async def admin_back(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        if not permits(grants_for_user(runtime, actor_id), ("users.view",)):
            await denied(message, actor_id)
            return
        await state.clear()
        await runtime["admin_panel"](message)

    @dispatcher.message(F.text.in_(set(NEW_ACTIONS)))
    async def admin_action(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        action = NEW_ACTIONS[str(message.text)]
        grants = grants_for_user(runtime, actor_id)
        if not permits(grants, ("users.view", *action.permissions)):
            await denied(message, actor_id)
            return
        await state.clear()
        await runtime[action.handler](message)

    runtime["_ADMIN_NAVIGATION_REGISTERED"] = True
