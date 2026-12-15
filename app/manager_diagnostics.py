"""Read-only manager directory probe. Never render upstream messages or tokens."""
from __future__ import annotations

import asyncio
import logging
from typing import Any

import httpx

from app.connection_verification import (
    OpenApiShopVerificationError,
    complete_shop_directory,
    manager_connection_rate_limit_text,
)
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


def session_detail(exc: CabinetApiError, lang: str) -> str:
    """Render local stage labels only. Never forward server messages or OAuth codes."""
    uz = lang == "uz"
    status = exc.refresh_status
    if exc.auth_stage == "refresh_rejected":
        return (f"🔴 Sessiyani yangilash rad etildi (HTTP {status}). Menejerni qayta ulang."
                if uz else f"🔴 Uzum отклонил обновление сессии (HTTP {status}). "
                "Проверьте авторизацию служебного менеджера на сервере.")
    if exc.auth_stage == "refresh_invalid":
        return ("⚠️ Yangilash javobida kirish tokeni yo‘q." if uz else
                "⚠️ В ответе обновления нет пригодного токена доступа. Проверьте формат ответа.")
    if exc.auth_stage == "refresh_missing":
        return ("⚠️ Yangilash tokeni yo‘q." if uz else
                "⚠️ Отсутствует токен обновления менеджера.")
    if exc.auth_stage == "after_refresh" and exc.status == 401:
        return ("🔴 Yangilashdan keyin ham so‘rov rad etildi (401)." if uz else
                "🔴 Повторный запрос после обновления сессии отклонён (401).")
    if exc.auth_stage == "refresh_transport":
        code = status or "—"
        return (f"⚠️ Sessiyani yangilashda xato ({code}). Keyinroq tekshiring." if uz else
                f"⚠️ Сбой при обновлении сессии ({code}). Повторите проверку позже.")
    if exc.status == 401:
        return ("🔴 401 · Menejer sessiyasi rad etildi." if uz else
                "🔴 401 · Авторизация менеджера отклонена. Этап не установлен.")
    return f"{exc.status or '—'} · " + manager_failure(exc.status, lang)


async def probe(client: Any, expected: set[int], target: int | None, lang: str) -> str:
    uz = lang == "uz"
    if client is None:
        return ("⚠️ Sessiya yuklanmadi. Server sozlamalarini tekshiring." if uz else
                "⚠️ Сессия не загружена. Проверьте настройку и расшифровку сессии.")
    try:
        payload = await asyncio.wait_for(client.get_shops(), timeout=20)
    except CabinetApiError as exc:
        LOG.warning("MANAGER_SESSION_CHECK status=%s stage=%s refresh_status=%s",
                    exc.status, exc.auth_stage, exc.refresh_status)
        if exc.status == 429:
            return ("🟠 429 · So‘rovlar cheklangan. Keyinroq tekshiring." if uz else
                    "🟠 429 · Uzum ограничил запросы. Повторите проверку позже.")
        return session_detail(exc, lang)
    except (TimeoutError, OSError, httpx.TransportError, ValueError) as exc:
        LOG.warning("MANAGER_SESSION_CHECK failed type=%s", type(exc).__name__)
        return manager_failure(0, lang)
    try:
        if isinstance(payload, dict) and "stores" in payload and "shops" not in payload:
            payload = {**payload, "shops": payload["stores"]}
        visible = {row["id"] for row in complete_shop_directory(payload)}
    except (OpenApiShopVerificationError, ValueError):
        return ("⚠️ Ro‘yxat to‘liq emas yoki formati noma’lum." if uz else
                "⚠️ Список неполный или формат не распознан. Видимость магазинов неизвестна.")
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
