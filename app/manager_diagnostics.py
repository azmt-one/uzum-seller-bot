"""Read-only manager directory probe. Never render upstream messages or tokens."""
from __future__ import annotations

import asyncio
import logging
from typing import Any

from app.connection_verification import manager_connection_rate_limit_text
from uzum_cabinet import CabinetApiError

LOG = logging.getLogger(__name__)


def manager_failure(status: int, lang: str) -> str:
    uz = lang == "uz"
    if status == 429:
        return manager_connection_rate_limit_text(lang)
    if status == 401:
        return (
            "⚠️ Uzum xizmat menejerining sessiyasini qabul qilmadi. "
            "API-kalitingizni almashtirmang. Bot administratoriga murojaat qiling."
            if uz else
            "⚠️ Uzum не принял сессию служебного менеджера. "
            "Ваш API-ключ менять не нужно. Обратитесь к администратору бота."
        )
    if status == 403:
        return (
            "⛔ Uzum xizmat menejeriga do‘konlar ro‘yxatini ko‘rishni taqiqladi. "
            "Menejer huquqlarini tekshiring."
            if uz else
            "⛔ Uzum запретил служебному менеджеру просматривать список магазинов. "
            "Проверьте права менеджера."
        )
    return (
        "⚠️ Xizmat menejeri tekshirilmadi. Keyinroq qayta urinib ko‘ring."
        if uz else "⚠️ Не удалось проверить служебного менеджера. Повторите попытку позже."
    )


def _directory(payload: Any) -> set[int] | None:
    for _ in range(6):
        if isinstance(payload, list):
            ids = set()
            for item in payload:
                if not isinstance(item, dict):
                    return None
                raw = next((item[k] for k in ("id", "shopId", "shop_id", "storeId")
                            if item.get(k) is not None), None)
                if not str(raw).isascii() or not str(raw).isdigit() or len(str(raw)) > 19:
                    return None
                if int(raw) <= 0:
                    return None
                ids.add(int(raw))
            return ids
        if not isinstance(payload, dict):
            break
        payload = next((payload[k] for k in ("shops", "stores", "payload", "data",
                                            "content", "items", "result", "rows")
                        if isinstance(payload.get(k), (dict, list))), None)
    return None


async def probe(client: Any, expected: set[int], target: int | None, lang: str) -> str:
    uz = lang == "uz"
    if client is None:
        return ("⚠️ Sessiya yuklanmadi. Server sozlamalarini tekshiring." if uz else
                "⚠️ Сессия не загружена. Проверьте настройку и расшифровку сессии.")
    try:
        payload = await asyncio.wait_for(client.get_shops(), timeout=20)
    except CabinetApiError as exc:
        LOG.warning("MANAGER_SESSION_CHECK status=%s", exc.status)
        if exc.status == 401:
            return ("🔴 401 · Menejer qayta kirishi kerak." if uz else
                    "🔴 401 · Авторизация отклонена. Повторно войдите как служебный менеджер.")
        if exc.status == 429:
            return ("🟠 429 · So‘rovlar cheklangan. Keyinroq tekshiring." if uz else
                    "🟠 429 · Uzum ограничил запросы. Повторите проверку позже.")
        return f"{exc.status or '—'} · " + manager_failure(exc.status, lang)
    except Exception as exc:
        LOG.warning("MANAGER_SESSION_CHECK failed type=%s", type(exc).__name__)
        return manager_failure(0, lang)
    visible = _directory(payload)
    if visible is None:
        return ("⚠️ Ro‘yxat formati noma’lum." if uz else
                "⚠️ Формат ответа не распознан. Видимость магазинов неизвестна.")
    lines = [
        "✅ Menejer sessiyasi faol" if uz else "✅ Сессия менеджера действует",
        (f"Ro‘yxatdagi do‘konlar · {len(visible)}" if uz else
         f"Магазинов в ответе Uzum · {len(visible)}"),
        (f"To‘liq ulanganlardan ko‘rinadi · {len(expected & visible)}/{len(expected)}" if uz else
         f"Видно среди подключённых в полном режиме · {len(expected & visible)} из {len(expected)}"),
    ]
    if target:
        found = ("ko‘rinadi" if uz else "виден") if target in visible else (
            "ro‘yxatda yo‘q" if uz else "нет в ответе Uzum")
        lines.append(f"Shop ID {target} · {found}")
    missing = expected - visible
    if missing:
        lines.append(("Ro‘yxatda yo‘q · " if uz else "Нет в ответе Uzum · ") +
                     ", ".join(map(str, sorted(missing)[:15])) + ("…" if len(missing) > 15 else ""))
    return "\n".join(lines)
