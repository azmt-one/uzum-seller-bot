from __future__ import annotations

from collections.abc import Iterable
from datetime import datetime, timedelta, timezone
from html import escape

CONNECTION_TITLES = {
    "api_connected": ("🔑", "Клиент подключил API", "API"),
    "api_updated": ("🔄", "Клиент обновил API-ключ", "API"),
    "manager_connected": (
        "🌟",
        "Клиент подключил менеджерский доступ",
        "API + менеджер",
    ),
}

CONNECTION_TITLES_UZ = {
    "api_connected": ("🔑", "Mijoz API’ni uladi", "API"),
    "api_updated": ("🔄", "Mijoz API-kalitni yangiladi", "API"),
    "manager_connected": (
        "🌟", "Mijoz menejer orqali ulanishni yakunladi", "API + menejer",
    ),
}


def connection_subscription_text(
    level: str, *, until: str = "—", lang: str = "ru",
) -> str:
    """Localize subscription metadata without touching customer-supplied data."""
    uz = str(lang).lower().startswith("uz")
    if level == "paid":
        return f"✅ Pulli obuna muddati: {until}" if uz else f"✅ Платная до {until}"
    if level == "trial":
        return f"🎁 Demo muddati: {until}" if uz else f"🎁 Демо до {until}"
    labels = {
        "admin": ("👑 Администратор", "👑 Administrator"),
        "pending": ("⏳ Демо ещё не запущено", "⏳ Demo hali boshlanmagan"),
        "blocked": ("🚫 Заблокирован", "🚫 Bloklangan"),
        "expired": ("⛔ Доступ закончился", "⛔ Kirish muddati tugagan"),
    }
    return labels.get(level, ("—", "—"))[int(uz)]


def _clean(value: object, *, fallback: str = "—", limit: int = 120) -> str:
    text = " ".join(str(value or "").split())
    if not text:
        return fallback
    if len(text) > limit:
        text = text[: max(1, limit - 1)].rstrip() + "…"
    return text


def build_connection_admin_notice(
    *,
    connection_kind: str,
    telegram_id: int,
    first_name: str,
    username: str,
    shops: Iterable[tuple[int, str]],
    default_shop_id: int | None,
    subscription_text: str,
    client_language: str,
    lang: str = "ru",
    full_flow: bool = False,
    now: datetime | None = None,
) -> str:
    """Render in the admin's language; client_language is metadata only."""

    uz = str(lang).lower().startswith("uz")

    def label(ru: str, uzbek: str) -> str:
        return uzbek if uz else ru

    try:
        icon, title, method = (
            CONNECTION_TITLES_UZ if uz else CONNECTION_TITLES
        )[connection_kind]
    except KeyError as error:
        raise ValueError(f"Unsupported connection kind: {connection_kind}") from error

    normalized_shops = list(shops)
    shown_shops = normalized_shops[:10]
    shop_lines = [
        f"• <b>{escape(_clean(title))}</b> — <code>{int(shop_id)}</code>"
        for shop_id, title in shown_shops
    ]
    if len(normalized_shops) > len(shown_shops):
        shop_lines.append(
            label("• …и ещё ", "• …yana ")
            + f"<b>{len(normalized_shops) - len(shown_shops)}</b>"
        )
    if not shop_lines:
        shop_lines.append("• —")

    clean_username = _clean(username, fallback="", limit=64).lstrip("@")
    username_text = f" @{escape(clean_username)}" if clean_username else ""
    created_at = now or datetime.now(timezone(timedelta(hours=5)))
    if created_at.tzinfo is None:
        created_at = created_at.replace(tzinfo=timezone.utc)
    created_at = created_at.astimezone(timezone(timedelta(hours=5)))

    lines = [
        f"{icon} <b>{title}</b>",
        "",
        label("Клиент: ", "Mijoz: ")
        + f"<b>{escape(_clean(first_name))}</b>{username_text}",
        f"Telegram ID: <code>{int(telegram_id)}</code>",
        label("Способ: ", "Usul: ") + f"<b>{method}</b>",
    ]
    if connection_kind.startswith("api_") and full_flow:
        lines.append(label(
            "Этап: <b>1 из 2 — API подключён</b>\n"
            "Следующий шаг: проверка менеджерского доступа.",
            "Bosqich: <b>1/2 — API ulangan</b>\n"
            "Keyingi qadam: menejer kirishini tekshirish.",
        ))
    lines.extend(
        [
            label("Язык клиента: ", "Mijoz tili: ")
            + f"<b>{'UZ' if str(client_language).lower().startswith('uz') else 'RU'}</b>",
            label("Подписка: ", "Obuna: ")
            + escape(_clean(subscription_text, limit=250)),
            "",
            label("Магазины: ", "Do‘konlar: ") + f"<b>{len(normalized_shops)}</b>",
            *shop_lines,
            label("Основной магазин: ", "Asosiy do‘kon: ")
            + (
                f"<code>{int(default_shop_id)}</code>"
                if default_shop_id is not None
                else "—"
            ),
        ]
    )
    if connection_kind == "manager_connected":
        lines.extend(
            [
                label(
                    "Проверка: ✅ личный API и служебный менеджер видят один магазин",
                    "Tekshiruv: ✅ shaxsiy API va xizmat menejeri bir xil do‘konga kira oladi",
                ),
                label(
                    "Доступ: ✅ отзывы и таймслоты подключены",
                    "Imkoniyatlar: ✅ sharhlar va taymslotlar ulangan",
                ),
            ]
        )
    lines.extend(
        [
            "",
            label("Время: ", "Vaqt: ") + created_at.strftime("%d.%m.%Y %H:%M")
            + label(" (Ташкент)", " (Toshkent)"),
        ]
    )
    return "\n".join(lines)
