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
    full_flow: bool = False,
    now: datetime | None = None,
) -> str:
    """Build a secret-free Russian notice about a verified connection."""

    try:
        icon, title, method = CONNECTION_TITLES[connection_kind]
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
            f"• …и ещё <b>{len(normalized_shops) - len(shown_shops)}</b>"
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
        f"Клиент: <b>{escape(_clean(first_name))}</b>{username_text}",
        f"Telegram ID: <code>{int(telegram_id)}</code>",
        f"Способ: <b>{method}</b>",
    ]
    if connection_kind.startswith("api_") and full_flow:
        lines.append("Этап: <b>1 из 2 полного подключения</b>")
    lines.extend(
        [
            f"Язык клиента: <b>{'UZ' if str(client_language).lower().startswith('uz') else 'RU'}</b>",
            f"Подписка: {escape(_clean(subscription_text, limit=250))}",
            "",
            f"Магазины: <b>{len(normalized_shops)}</b>",
            *shop_lines,
            "Основной магазин: "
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
                "Проверка: ✅ личный API и служебный менеджер видят один магазин",
                "Доступ: ✅ отзывы и таймслоты подключены",
            ]
        )
    lines.extend(
        [
            "",
            "Время: " + created_at.strftime("%d.%m.%Y %H:%M") + " (Ташкент)",
        ]
    )
    return "\n".join(lines)
