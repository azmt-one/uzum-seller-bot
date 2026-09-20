"""Fail-closed ownership checks for the personal API + manager connection."""

from __future__ import annotations

import asyncio
import logging
from typing import Any

import httpx

from uzum_client import UzumApiError, UzumClient, UzumNetworkUnavailableError

LOGGER = logging.getLogger(__name__)
SHOP_LIST_ENDPOINT = "/v1/shops"
_LIST_KEYS = (
    "payload",
    "content",
    "items",
    "data",
    "result",
    "rows",
    "shops",
    "elements",
    "values",
)
_ID_KEYS = ("id", "shopId", "shop_id", "storeId")


class OpenApiShopVerificationError(Exception):
    """Safe error code; never retain a response body, URL or API key in text."""

    def __init__(
        self,
        reason: str,
        *,
        status: int | None = None,
        error_type: str = "",
    ) -> None:
        self.reason = reason
        self.status = status
        self.error_type = error_type
        super().__init__(reason)


def _nonnegative_int(value: Any) -> int:
    if type(value) is int and value >= 0:
        return value
    if isinstance(value, str) and value.strip().isascii() and value.strip().isdigit():
        return int(value.strip())
    raise OpenApiShopVerificationError("invalid_shop_response")


def _shop_ids(payload: Any) -> tuple[set[int], list[dict[str, Any]]]:
    """Only recognized list envelopes are evidence, not arbitrary JSON objects."""
    envelopes: list[dict[str, Any]] = []
    node = payload
    for _ in range(8):
        if isinstance(node, list):
            ids: set[int] = set()
            for shop in node:
                if not isinstance(shop, dict):
                    raise OpenApiShopVerificationError("invalid_shop_response")
                aliases = {
                    _nonnegative_int(shop[key])
                    for key in _ID_KEYS
                    if shop.get(key) is not None
                }
                if len(aliases) != 1 or 0 in aliases:
                    raise OpenApiShopVerificationError("invalid_shop_response")
                ids.update(aliases)
            return ids, envelopes
        if not isinstance(node, dict):
            break
        if node.get("success") is False or node.get("error") or node.get("errors"):
            break
        envelopes.append(node)
        containers = [
            node[key] for key in _LIST_KEYS if key in node and node[key] is not None
        ]
        if len(containers) != 1:
            break
        node = containers[0]
    raise OpenApiShopVerificationError("invalid_shop_response")


def _assert_complete(envelopes: list[dict[str, Any]], count: int) -> None:
    """A missing ID in a partial list must not be called an ownership failure."""
    for envelope in envelopes:
        metadata = [envelope]
        metadata.extend(
            envelope[key]
            for key in ("page", "pagination", "pageable")
            if isinstance(envelope.get(key), dict)
        )
        for info in metadata:
            if info.get("last") is False or info.get("hasNext") is True:
                raise OpenApiShopVerificationError("incomplete_shop_response")
            for key in ("total", "totalElements", "totalCount", "totalShops"):
                if key in info and _nonnegative_int(info[key]) > count:
                    raise OpenApiShopVerificationError("incomplete_shop_response")
            if "totalPages" in info and _nonnegative_int(info["totalPages"]) > 1:
                raise OpenApiShopVerificationError("incomplete_shop_response")
            for key in ("number", "pageNumber"):
                if key in info and _nonnegative_int(info[key]) > 0:
                    raise OpenApiShopVerificationError("incomplete_shop_response")


async def verify_openapi_shop_membership(client: UzumClient, shop_id: int) -> None:
    """Use the same live shop-list endpoint as API-key onboarding.

    Products/finance availability does not prove ownership. Never fall back to
    a cached DB list or the service-manager session if this read fails.
    """
    target = _nonnegative_int(shop_id)
    if target == 0:
        raise OpenApiShopVerificationError("invalid_shop_response")
    try:
        payload = await client.get_shops()
    except asyncio.CancelledError:
        raise
    except UzumApiError as error:
        reason = {
            401: "personal_api_unauthorized",
            403: "personal_api_forbidden",
            429: "shop_check_rate_limited",
        }.get(
            error.status,
            "shop_check_unavailable" if error.status >= 500 else "shop_check_failed",
        )
        raise OpenApiShopVerificationError(
            reason,
            status=error.status,
            error_type=type(error).__name__,
        ) from error
    except (
        UzumNetworkUnavailableError,
        httpx.TransportError,
        TimeoutError,
        OSError,
    ) as error:
        raise OpenApiShopVerificationError(
            "shop_check_unavailable",
            error_type=type(error).__name__,
        ) from error
    except Exception as error:
        # Unknown failures remain closed and distinguishable in diagnostics.
        raise OpenApiShopVerificationError(
            "shop_check_failed",
            error_type=type(error).__name__,
        ) from error
    ids, envelopes = _shop_ids(payload)
    if target in ids:
        return
    _assert_complete(envelopes, len(ids))
    raise OpenApiShopVerificationError("shop_not_in_personal_api")


def complete_shop_directory(payload: Any) -> list[dict[str, Any]]:
    """Validate a replacement directory before deleting any saved shop rows."""
    ids, envelopes = _shop_ids(payload)
    _assert_complete(envelopes, len(ids))
    node = payload
    for envelope in envelopes:
        node = next(envelope[key] for key in _LIST_KEYS
                    if key in envelope and envelope[key] is not None)
    shops: dict[int, dict[str, Any]] = {}
    for row in node:
        shop_id = next(_nonnegative_int(row[key]) for key in _ID_KEYS
                       if row.get(key) is not None)
        shops[shop_id] = {**row, "id": shop_id}
    return list(shops.values())


def log_shop_verification_failure(
    error: OpenApiShopVerificationError,
    telegram_id: int,
    shop_id: int,
    *,
    stage: str,
) -> None:
    # Do not log str(error.__cause__), traceback locals, headers or response
    # bodies: even unlabelled API keys can occur in upstream error messages.
    LOGGER.warning(
        "MANAGER_CONNECTION_CHECK_FAILED user=%s shop=%s stage=%s endpoint=%s "
        "reason=%s status=%s error_type=%s",
        int(telegram_id),
        int(shop_id),
        stage,
        SHOP_LIST_ENDPOINT,
        error.reason,
        error.status,
        error.error_type or type(error).__name__,
    )


def manager_connection_rate_limit_text(lang: str) -> str:
    """A failed manual connection is not automatically completed by a watcher."""
    return (
        "⏳ Uzum xizmat menejeri so‘rovlarini vaqtincha chekladi.\n\n"
        "To‘liq ulanish hali yakunlanmadi. API-kalitingiz saqlangan. "
        "Kalitni almashtirish yoki menejerni qayta qo‘shish shart emas.\n\n"
        "Birozdan keyin Shop ID ni qayta yuboring."
        if str(lang).lower().startswith("uz")
        else "⏳ Uzum временно ограничил запросы служебного менеджера.\n\n"
        "Полное подключение пока не завершено. Ваш API-ключ сохранён. "
        "Менять ключ или заново добавлять менеджера не требуется.\n\n"
        "Повторите отправку Shop ID немного позже."
    )


def shop_verification_error_text(error: OpenApiShopVerificationError, lang: str) -> str:
    uz = str(lang).lower().startswith("uz")
    if error.reason == "shop_not_in_personal_api":
        return (
            "⚠️ Bu Shop ID ulangan API-kalit orqali olingan do‘konlar ro‘yxatida yo‘q.\n\n"
            "Shop ID va API-kalitning do‘konlarga kirish huquqlarini tekshiring. "
            "Bir nechta do‘kon bitta kalit orqali ochilishi mumkin; har biriga "
            "alohida kalit yaratish shart emas."
            if uz
            else "⚠️ Этого Shop ID нет в списке магазинов, полученном по подключённому API-ключу.\n\n"
            "Проверьте Shop ID и доступ ключа к нужному магазину. Один ключ может "
            "давать доступ к нескольким магазинам — отдельный ключ для каждого не требуется."
        )
    if error.reason == "personal_api_unauthorized":
        return (
            "🔑 Uzum ulangan API-kalitni qabul qilmadi.\n\n"
            "Kalitning amal qilishini tekshiring va botning API ulanish bo‘limida yangilang. "
            "Shop ID maydoniga faqat do‘kon raqamini yuboring."
            if uz
            else "🔑 Uzum не принял подключённый API-ключ.\n\n"
            "Проверьте, действует ли ключ, и обновите его в разделе подключения API. "
            "В поле Shop ID отправляйте только номер магазина."
        )
    if error.reason == "personal_api_forbidden":
        return (
            "⛔ Uzum API-kalit bilan do‘konlar ro‘yxatini olishga ruxsat bermadi.\n\n"
            "Egasi kabinetida kalitning huquqlarini tekshiring. Bu xato "
            "Shop ID noto‘g‘ri yoki menejer qo‘shilmagan degani emas."
            if uz
            else "⛔ Uzum запретил получать список магазинов по этому API-ключу.\n\n"
            "Проверьте права ключа в кабинете владельца. Эта ошибка не означает, "
            "что Shop ID неверный или менеджер не добавлен."
        )
    if error.reason == "shop_check_rate_limited":
        return (
            "⏳ Uzum so‘rovlarni vaqtincha chekladi. Do‘konni tekshirish yakunlanmadi.\n\n"
            "Birozdan keyin Shop ID ni qayta yuboring. Shu xato sababli API-kalitni "
            "almashtirish yoki menejerni qayta qo‘shish kerak emas."
            if uz
            else "⏳ Uzum временно ограничил запросы. Проверка магазина не завершена.\n\n"
            "Повторите отправку Shop ID немного позже. Из-за этой ошибки "
            "не нужно менять API-ключ или повторно добавлять менеджера."
        )
    return (
        "⚠️ Hozir do‘konni tekshirib bo‘lmadi. Bu uning API-kalitda yo‘qligini anglatmaydi.\n\n"
        "API-kalitingiz va mavjud sozlamalar saqlangan. Keyinroq qayta urinib ko‘ring. "
        "Xato takrorlansa, administratorga yozing."
        if uz
        else "⚠️ Сейчас не удалось проверить магазин. Это не означает, что его нет в API-ключе.\n\n"
        "Ваш API-ключ и существующие настройки сохранены. Повторите попытку позже. "
        "Если ошибка повторится, напишите администратору."
    )
