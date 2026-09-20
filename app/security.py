from __future__ import annotations

import hashlib
import json
import logging
import re
import secrets
import traceback
from dataclasses import dataclass
from typing import Any

_SENSITIVE_ASSIGNMENT = re.compile(
    r"(?ix)"
    r"(?P<prefix>"
    r"(?P<key_quote>[\"']?)"
    r"(?P<key>"
    r"(?:[a-z0-9]+[_-])?token"
    r"|(?:client[_-]?)?secret"
    r"|password|passphrase|(?:proxy[_-]?)?authorization"
    r"|api[_-]?key|secret[_-]?access[_-]?key|session(?:[_-]?id)?|(?:set[_-]?)?cookie"
    r")"
    r"(?P=key_quote)"
    r"(?P<separator>\s*[:=]\s*)"
    r")"
    r"(?P<value>"
    r"[\"'][^\"'\r\n]*[\"']"
    r"|bearer\s+[A-Za-z0-9._~+/=-]+"
    r"|[^\s,;&}\]]+"
    r")"
)
_AUTHORIZATION_HEADER = re.compile(
    r"(?i)(?P<prefix>\b(?:proxy[-_])?authorization\s*[:=]\s*)"
    r"(?P<value>[^&;\r\n}]+)"
)
_BEARER = re.compile(r"(?i)\bbearer\s+[A-Za-z0-9._~+/=-]{8,}")
_COOKIE_HEADER = re.compile(
    r"(?im)(?P<prefix>\b(?:set[-_])?cookie\s*[:=]\s*)[^\r\n]+"
)
_TELEGRAM_TOKEN = re.compile(r"(?<!\d)\d{5,20}:[A-Za-z0-9_-]{30,}(?![A-Za-z0-9_-])")


def _redact_assignment(match: re.Match[str]) -> str:
    raw_value = match.group("value")
    if (
        len(raw_value) >= 2
        and raw_value[0] in {"'", '"'}
        and raw_value[-1] == raw_value[0]
    ):
        replacement = f"{raw_value[0]}[redacted]{raw_value[-1]}"
    else:
        replacement = "[redacted]"
    return f"{match.group('prefix')}{replacement}"


def redact_sensitive(value: Any, *, limit: int = 1200) -> str:
    text = str(value or "")
    text = _COOKIE_HEADER.sub(r"\g<prefix>[redacted]", text)
    text = _SENSITIVE_ASSIGNMENT.sub(_redact_assignment, text)
    text = _AUTHORIZATION_HEADER.sub(r"\g<prefix>[redacted]", text)
    text = _BEARER.sub("Bearer [redacted]", text)
    text = _TELEGRAM_TOKEN.sub("[redacted]", text)
    return text[: max(0, int(limit))]


def excel_safe_text(value: Any) -> Any:
    """Keep untrusted spreadsheet strings as text, never as formulas."""

    if not isinstance(value, str):
        return value
    if value[:1] in {"=", "+", "-", "@"}:
        return "'" + value
    return value


def excel_safe_data(value: Any) -> Any:
    """Recursively neutralize untrusted strings before workbook generation."""

    if isinstance(value, dict):
        return {
            key: excel_safe_data(item)
            for key, item in value.items()
        }
    if isinstance(value, list):
        return [excel_safe_data(item) for item in value]
    if isinstance(value, tuple):
        return tuple(excel_safe_data(item) for item in value)
    return excel_safe_text(value)


def error_id(
    *,
    action: str,
    user_id: int | None = None,
    shop_id: int | None = None,
) -> str:
    prefix = hashlib.sha256(str(action or "error").encode("utf-8")).hexdigest()[:4]
    return f"{prefix}-{secrets.token_hex(4)}"


def log_exception_with_id(
    logger: logging.Logger,
    error: BaseException,
    *,
    action: str,
    user_id: int | None = None,
    shop_id: int | None = None,
    extra: dict[str, Any] | None = None,
) -> str:
    incident = error_id(action=action, user_id=user_id, shop_id=shop_id)
    payload = {
        "event": "application_error",
        "error_id": incident,
        "action": str(action),
        "user_id": int(user_id or 0),
        "shop_id": int(shop_id or 0),
        "error_type": type(error).__name__,
        "error": redact_sensitive(error),
    }
    if extra:
        payload["context"] = {
            str(key): redact_sensitive(value, limit=300)
            for key, value in extra.items()
        }
    payload["trace"] = [
        {
            "file": frame.filename.rsplit("/", 1)[-1],
            "line": frame.lineno,
            "function": frame.name,
        }
        for frame in traceback.extract_tb(error.__traceback__)[-12:]
    ]
    logger.error(json.dumps(payload, ensure_ascii=False, sort_keys=True))
    return incident


@dataclass(frozen=True)
class ClientError:
    title_ru: str
    body_ru: str
    title_uz: str
    body_uz: str


def classify_client_error(error: BaseException) -> ClientError | None:
    raw = str(error)
    low = raw.lower()
    if "token inactive" in low:
        return ClientError(
            "API-ключ Uzum больше не активен",
            "Создайте новый ключ и откройте «Ещё → Настройки → Подключение Uzum → Обновить API-ключ».",
            "Uzum API-kaliti endi faol emas",
            "Yangi kalit yarating va «Yana → Sozlamalar → Uzum ulanishi → API-kalitni yangilash» bo‘limini oching.",
        )
    if "shop is not available" in low:
        return ClientError(
            "Магазин недоступен для этого API-ключа",
            "Обновите API-ключ или выберите доступный магазин в настройках.",
            "Bu API-kalit uchun do‘kon mavjud emas",
            "API-kalitni yangilang yoki sozlamalarda mavjud do‘konni tanlang.",
        )
    if "401" in raw or "unauthorized" in low:
        return ClientError(
            "Uzum не принял API-ключ",
            "Обновите API-ключ в настройках подключения.",
            "Uzum API-kalitni qabul qilmadi",
            "Ulanish sozlamalarida API-kalitni yangilang.",
        )
    if "403" in raw or "rbac" in low or "forbidden" in low:
        return ClientError(
            "Uzum запретил доступ",
            "Проверьте права API-ключа и доступ к выбранному магазину.",
            "Uzum kirishni taqiqladi",
            "API-kalit huquqlari va tanlangan do‘konga kirishni tekshiring.",
        )
    if "429" in raw or "too many" in low or "rate limit" in low:
        return ClientError(
            "Uzum временно ограничил запросы",
            "Бот повторит фоновые проверки автоматически. Для ручного запроса попробуйте немного позже.",
            "Uzum so‘rovlarni vaqtincha chekladi",
            "Bot fon tekshiruvlarini avtomatik takrorlaydi. Qo‘lda so‘rov uchun biroz keyin urinib ko‘ring.",
        )
    if any(code in raw for code in ("500", "502", "503", "504")):
        return ClientError(
            "Uzum временно недоступен",
            "Данные сохранены. Попробуйте ещё раз немного позже.",
            "Uzum vaqtincha ishlamayapti",
            "Ma’lumotlar saqlandi. Biroz keyin qayta urinib ko‘ring.",
        )
    return None
