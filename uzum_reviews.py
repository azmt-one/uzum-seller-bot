from __future__ import annotations

import asyncio
import json
import time
from collections.abc import Awaitable, Callable
from html import escape
from typing import Any
from urllib.parse import urlencode


OFFICIAL_REVIEW_LIST_PATH = "/seller/product-reviews"
OFFICIAL_REVIEW_REPLY_PATH = "/seller/product-reviews/reply/create"
OFFICIAL_REVIEW_FILTERS = {
    "ALL",
    "NEW",
    "NO_REPLY",
    "WITH_REPLY",
    "PINNED",
}


REVIEW_ID_KEYS = (
    "id",
    "reviewId",
    "feedbackId",
    "commentId",
    "uuid",
    "uid",
)
REVIEW_TEXT_KEYS = (
    "text",
    "comment",
    "commentText",
    "review",
    "reviewText",
    "feedbackText",
    "content",
    "message",
    "description",
    "body",
    "advantages",
    "advantage",
    "pros",
    "prosText",
    "positiveText",
    "disadvantages",
    "disadvantage",
    "cons",
    "consText",
    "negativeText",
    "shortcomings",
    "flaws",
    "minuses",
)
REVIEW_COMMENT_KEYS = (
    "text",
    "comment",
    "commentText",
    "review",
    "reviewText",
    "feedbackText",
    "content",
    "message",
    "description",
    "body",
)
REVIEW_ADVANTAGE_KEYS = (
    "advantages",
    "advantage",
    "pros",
    "prosText",
    "positiveText",
    "merits",
    "pluses",
)
REVIEW_DISADVANTAGE_KEYS = (
    "disadvantages",
    "disadvantage",
    "cons",
    "consText",
    "negativeText",
    "shortcomings",
    "flaws",
    "minuses",
)
REVIEW_RATING_KEYS = (
    "rating",
    "stars",
    "mark",
    "grade",
    "score",
)
REVIEW_ANSWER_KEYS = (
    "answer",
    "reply",
    "sellerAnswer",
    "sellerReply",
    "response",
    "commentAnswer",
    "replyText",
    "answerText",
)
REVIEW_ANSWER_FLAG_KEYS = (
    "hasReply",
    "hasAnswer",
    "answered",
    "isAnswered",
    "replied",
    "isReplied",
    "sellerReplied",
)
REVIEW_ANSWER_STATUS_KEYS = (
    "replyStatus",
    "answerStatus",
    "responseStatus",
    "status",
)
REVIEW_LIST_KEYS = (
    "reviews",
    "feedbacks",
    "comments",
    "items",
    "content",
    "results",
)
REVIEW_ENVELOPE_KEYS = (
    "payload",
    "data",
    "result",
    "page",
)

ReviewPage = tuple[
    list[dict[str, Any]],
    str | None,
    str | None,
    str | None,
]


class ReviewFetchCoalescer:
    """Short-lived per-scope cache that shares one in-flight review scan."""

    def __init__(self, *, ttl_seconds: float = 20.0, max_entries: int = 200) -> None:
        self.ttl_seconds = max(0.0, float(ttl_seconds))
        self.max_entries = max(1, int(max_entries))
        self.cache: dict[tuple[Any, ...], tuple[float, ReviewPage]] = {}
        self.locks: dict[tuple[Any, ...], asyncio.Lock] = {}

    @staticmethod
    def _copy(result: ReviewPage) -> ReviewPage:
        items, path, error, seller_id = result
        return list(items), path, error, seller_id

    def _fresh(self, key: tuple[Any, ...]) -> ReviewPage | None:
        cached = self.cache.get(key)
        if cached is None:
            return None
        if time.monotonic() - cached[0] > self.ttl_seconds:
            return None
        return self._copy(cached[1])

    async def load(
        self,
        key: tuple[Any, ...],
        loader: Callable[[], Awaitable[ReviewPage]],
        *,
        force_refresh: bool = False,
    ) -> ReviewPage:
        requested_at = time.monotonic()
        if not force_refresh:
            cached = self._fresh(key)
            if cached is not None:
                return cached
        lock = self.locks.setdefault(key, asyncio.Lock())
        async with lock:
            # A forced refresh bypasses an older cache, but another scan that
            # completed while this call waited already satisfies this request.
            completed = self.cache.get(key)
            if force_refresh and completed is not None and completed[0] >= requested_at:
                return self._copy(completed[1])
            if not force_refresh:
                cached = self._fresh(key)
                if cached is not None:
                    return cached
            result = await loader()
            self.cache[key] = (time.monotonic(), self._copy(result))
            if len(self.cache) > self.max_entries:
                oldest = min(self.cache, key=lambda item: self.cache[item][0])
                self.cache.pop(oldest, None)
                self.locks.pop(oldest, None)
            return self._copy(result)

REVIEW_PARTIAL_WINDOW_ERRORS = frozenset(
    {
        "review_pagination_stalled",
        "review_pagination_incomplete",
        "review_pagination_rate_limited",
        "review_pagination_transient",
    }
)


def review_error_is_transient(error: str | None) -> bool:
    """Recognize temporary cabinet failures without treating auth errors alike."""

    text = str(error or "").strip().lower()
    if not text:
        return False
    if any(
        marker in text
        for marker in (
            " 429",
            "429 ",
            "429:",
            "error 429",
            "too many requests",
            "rate limit",
            "network_error",
            "networkerror",
            "timeout",
            "temporar",
            "connection reset",
            "connectionerror",
            "review_refresh_",
        )
    ):
        return True
    return any(
        marker in text
        for marker in (
            " 500",
            " 502",
            " 503",
            " 504",
            "error 500",
            "error 502",
            "error 503",
            "error 504",
            "cabinet_500",
            "cabinet_502",
            "cabinet_503",
            "cabinet_504",
        )
    )


def review_error_is_rate_limited(error: str | None) -> bool:
    text = str(error or "").strip().lower()
    return any(
        marker in text
        for marker in (
            " 429",
            "429 ",
            "429:",
            "error 429",
            "too many requests",
            "rate limit",
        )
    )


def review_partial_window_available(
    items: list[dict[str, Any]],
    error: str | None,
) -> bool:
    """Return true only for a non-empty, bounded review window.

    Uzum has deployments where the review endpoint returns page zero again for
    every subsequent page.  Those rows are still useful for the current inbox,
    but the accompanying pagination error must remain visible so callers never
    present the window as a complete archive.
    """

    return bool(items and str(error or "") in REVIEW_PARTIAL_WINDOW_ERRORS)


def review_stored_window_available(
    items: list[dict[str, Any]],
    error: str | None,
) -> bool:
    """Allow durable reviews to remain usable during a temporary refresh error."""

    return bool(items and review_error_is_transient(error))


def review_menu_summary_text(
    *,
    lang: str,
    shop_id: int,
    pending_count: int,
    critical_count: int,
    answered_count: int,
    auto_enabled: bool,
    partial_window: bool,
    stored_window: bool = False,
    refresh_pending: bool = False,
) -> str:
    uz = str(lang).lower() == "uz"
    auto = (
        f"🤖 Avtojavoblar: <b>{'yoqilgan' if auto_enabled else 'o‘chiq'}</b>\n"
        if uz
        else f"🤖 Автоответы: <b>{'включены' if auto_enabled else 'выключены'}</b>\n"
    )
    partial = (
        "⏳ Saqlangan sharhlar ko‘rsatildi; yangilash davom etmoqda.\n"
        if refresh_pending and uz
        else "⏳ Показаны сохранённые отзывы; обновление выполняется в фоне.\n"
        if refresh_pending
        else "⚠️ Hozir yangilab bo‘lmadi; avval yuklangan sharhlar "
        "ko‘rsatildi.\n"
        if stored_window and uz
        else "⚠️ Обновить пока не удалось; показаны ранее "
        "загруженные отзывы.\n"
        if stored_window
        else "ℹ️ Joriy sharhlar oynasi ko‘rsatildi; bu to‘liq arxiv emas.\n"
        if partial_window and uz
        else "ℹ️ Показано текущее окно отзывов, а не полный архив.\n"
        if partial_window
        else ""
    )
    footer = (
        "Yuklangan sharhlar bo‘yicha hisob. Tarix yoki filtrni tanlang."
        if uz else "Счётчики — по загруженным отзывам. Выберите историю или фильтр."
    )
    return (
        "⭐ <b>Sharhlar</b>\n\n"
        f"🏪 Do‘kon: <code>{int(shop_id)}</code>\n"
        f"🟠 Javob kutilmoqda: <b>{pending_count}</b>\n"
        f"⚠️ 1–3 yulduz va javobsiz: <b>{critical_count}</b>\n"
        f"✅ Javob berilgan: <b>{answered_count}</b>\n\n"
        f"{partial}{auto}\n"
        f"{footer}"
        if uz
        else "⭐ <b>Отзывы</b>\n\n"
        f"🏪 Магазин: <code>{int(shop_id)}</code>\n"
        f"🟠 Ждут ответа: <b>{pending_count}</b>\n"
        f"⚠️ Оценка 1–3 и без ответа: <b>{critical_count}</b>\n"
        f"✅ С ответом: <b>{answered_count}</b>\n\n"
        f"{partial}{auto}\n"
        f"{footer}"
    )


def review_check_success_text(
    lang: str,
    shop_id: int,
    count: int,
    *,
    partial_window: bool,
) -> str:
    uz = str(lang).lower() == "uz"
    partial = (
        "⚠️ To‘liq arxiv vaqtincha mavjud emas; joriy oyna yuklandi.\n"
        if partial_window and uz
        else "⚠️ Полный архив временно недоступен; текущее окно загружено.\n"
        if partial_window
        else ""
    )
    return (
        "✅ <b>Sharhlarga kirish ishlayapti</b>\n\n"
        f"Do‘kon: <code>{int(shop_id)}</code>\n"
        "Manba: <b>xizmat menejeri sessiyasi</b>\n"
        f"Yuklangan sharhlar: <b>{int(count)}</b>\n"
        f"{partial}\nEndi «⭐ Sharhlar» tugmasi orqali ularni ko‘rish mumkin."
        if uz
        else "✅ <b>Доступ к отзывам работает</b>\n\n"
        f"Магазин: <code>{int(shop_id)}</code>\n"
        "Источник: <b>сессия служебного менеджера</b>\n"
        f"Загружено отзывов: <b>{int(count)}</b>\n"
        f"{partial}\nТеперь их можно смотреть кнопкой «⭐ Отзывы»."
    )


def review_check_failure_text(lang: str, error_summary: str) -> str:
    result = escape(str(error_summary))
    if str(lang).lower() == "uz":
        return (
            "⚠️ <b>Sharhlarni olishning iloji bo‘lmadi</b>\n\n"
            "Xizmat menejeriga aynan shu do‘kon uchun «Menejer» huquqi "
            "berilganini tekshiring. Agar huquq mavjud bo‘lsa, Uzum kabinetining "
            "ichki so‘rovi o‘zgargan bo‘lishi mumkin.\n\n"
            f"Natija: <code>{result}</code>"
        )
    return (
        "⚠️ <b>Не удалось получить отзывы</b>\n\n"
        "Проверьте, что служебному номеру дана роль «Менеджер» именно "
        "для этого магазина. Если доступ уже есть, возможно, Uzum изменил "
        "внутренний запрос кабинета.\n\n"
        f"Результат: <code>{result}</code>"
    )


def review_menu_failure_text(
    lang: str,
    error: str,
    *,
    error_summary: str = "",
) -> str:
    """Render a refresh failure while keeping auth and rate limits distinct."""

    uz = str(lang).lower() == "uz"
    if "manager_session_missing" in str(error):
        return (
            "⏸ <b>Menejer sessiyasi ulanmagan</b>"
            if uz
            else "⏸ <b>Сессия служебного менеджера не подключена</b>"
        )
    if "403" in str(error):
        return (
            "⛔ <b>Xizmat menejeri bu do‘kon sharhlarini ko‘rmayapti</b>\n\n"
            "Uzum Seller'da xizmat raqamiga aynan shu do‘kon uchun "
            "«Menejer» huquqini bering."
            if uz
            else "⛔ <b>Служебный менеджер не видит отзывы этого магазина</b>\n\n"
            "В Uzum Seller дайте служебному номеру роль «Менеджер» "
            "именно для этого магазина."
        )
    if review_error_is_transient(error):
        return (
            "⏳ <b>Sharhlarni hozir yangilab bo‘lmadi</b>\n\n"
            "Birozdan so‘ng «Yangilash»ni bosing. Do‘konni qayta ulash kerak emas."
            if uz else "⏳ <b>Обновление отзывов временно недоступно</b>\n\n"
            "Чуть позже нажмите «Обновить». Переподключать магазин не нужно."
        )
    result = escape(str(error_summary or error))
    return (
        "⚠️ <b>Sharhlarni hozir yuklab bo‘lmadi</b>\n\n"
        "Uzum kabineti so‘rovi o‘zgargan bo‘lishi mumkin. "
        "Administrator diagnostika orqali yo‘lni tekshirishi kerak.\n\n"
        f"Natija: <code>{result}</code>"
        if uz
        else "⚠️ <b>Сейчас не удалось загрузить отзывы</b>\n\n"
        "Возможно, Uzum изменил внутренний запрос кабинета. "
        "Передайте владельцу код ниже.\n\n"
        f"Результат: <code>{result}</code>"
    )


def _review_pagination_key(item: dict[str, Any]) -> str:
    for key in REVIEW_ID_KEYS:
        value = item.get(key)
        if value not in (None, ""):
            return f"{key}:{value}"
    return "payload:" + json.dumps(
        item,
        ensure_ascii=False,
        sort_keys=True,
        default=str,
        separators=(",", ":"),
    )


async def collect_review_pages(
    fetch_page: Callable[[int, int], Awaitable[ReviewPage]],
    *,
    page_size: int = 50,
    max_pages: int = 20,
) -> ReviewPage:
    """Load reviews and preserve partial rows with an explicit scope error.

    A later-page failure, repeated page, or page limit never becomes a complete
    snapshot.  Keeping the already fetched rows lets the interactive inbox work
    while the non-null error prevents archival or baseline claims.
    """

    size = max(1, int(page_size))
    limit = max(1, int(max_pages))
    collected: list[dict[str, Any]] = []
    seen: set[str] = set()
    last_path: str | None = None
    seller_id: str | None = None
    for page in range(limit):
        items, path, error, current_seller_id = await fetch_page(page, size)
        last_path = path or last_path
        seller_id = current_seller_id or seller_id
        if error:
            if collected and review_error_is_rate_limited(error):
                error = "review_pagination_rate_limited"
            elif collected and review_error_is_transient(error):
                error = "review_pagination_transient"
            return collected, last_path, error, seller_id
        added = 0
        for item in items:
            if not isinstance(item, dict):
                continue
            key = _review_pagination_key(item)
            if key in seen:
                continue
            seen.add(key)
            collected.append(item)
            added += 1
        if len(items) < size:
            return collected, last_path, None, seller_id
        if page > 0 and added == 0:
            return collected, last_path, "review_pagination_stalled", seller_id
    return collected, last_path, "review_pagination_incomplete", seller_id


def format_review_path(
    template: str,
    *,
    shop_id: int,
    seller_id: int | str | None = None,
    review_id: str = "",
    page: int = 0,
    size: int = 20,
    rating: str = "ALL",
) -> str:
    seller_value = str(seller_id if seller_id not in (None, "") else shop_id)
    return (
        str(template or "")
        .replace("{shop_id}", str(int(shop_id)))
        .replace("{shopId}", str(int(shop_id)))
        .replace("{seller_id}", seller_value)
        .replace("{sellerId}", seller_value)
        .replace("{review_id}", str(review_id))
        .replace("{reviewId}", str(review_id))
        .replace("{page}", str(max(0, int(page))))
        .replace("{size}", str(max(1, int(size))))
        .replace("{rating}", str(rating or "ALL"))
    )


def review_list_candidates(
    *,
    shop_id: int,
    seller_id: int | str | None,
    page: int,
    size: int,
    rating: str = "ALL",
    configured_path: str = "",
) -> list[str]:
    if configured_path:
        return [
            format_review_path(
                configured_path,
                shop_id=shop_id,
                seller_id=seller_id,
                page=page,
                size=size,
                rating=rating,
            )
        ]

    query = urlencode(
        {
            "page": max(0, int(page)),
            "size": max(1, int(size)),
        }
    )
    return [f"{OFFICIAL_REVIEW_LIST_PATH}?{query}"]


def build_review_list_payload(
    *,
    shop_id: int,
    review_filter: str = "ALL",
) -> dict[str, Any]:
    """Build the request body used by the current Uzum Seller cabinet."""

    normalized_filter = str(review_filter or "ALL").strip().upper()
    if normalized_filter not in OFFICIAL_REVIEW_FILTERS:
        normalized_filter = "ALL"
    return {
        "shopIds": [int(shop_id)],
        "filter": normalized_filter,
    }


def review_reply_candidates(
    *,
    shop_id: int,
    seller_id: int | str | None,
    review_id: str,
    configured_path: str = "",
) -> list[str]:
    if configured_path:
        return [
            format_review_path(
                configured_path,
                shop_id=shop_id,
                seller_id=seller_id,
                review_id=review_id,
            )
        ]
    return [OFFICIAL_REVIEW_REPLY_PATH]


def _meaningful(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    if isinstance(value, str):
        return value.strip().casefold() not in {"", "none", "null", "—", "-"}
    if isinstance(value, dict):
        return any(_meaningful(item) for item in value.values())
    if isinstance(value, (list, tuple, set)):
        return any(_meaningful(item) for item in value)
    return True


def _first_present(value: dict[str, Any], keys: tuple[str, ...]) -> Any:
    lower_map = {str(key).casefold(): key for key in value}
    for key in keys:
        actual = lower_map.get(key.casefold())
        if actual is not None:
            candidate = value.get(actual)
            if _meaningful(candidate):
                return candidate
    return None


def _text_value(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, str):
        text = " ".join(value.split())
        return "" if text.casefold() in {"", "none", "null", "—", "-"} else text
    if isinstance(value, (int, float)):
        return ""
    if isinstance(value, dict):
        lower_map = {str(key).casefold(): key for key in value}
        for key in (
            "text",
            "value",
            "content",
            "comment",
            "message",
            "description",
            "body",
        ):
            actual = lower_map.get(key.casefold())
            if actual is None:
                continue
            text = _text_value(value.get(actual))
            if text:
                return text
        return ""
    if isinstance(value, (list, tuple)):
        values = [_text_value(item) for item in value]
        return "\n".join(item for item in values if item)
    return ""


_REVIEW_TEXT_SKIP_CONTAINERS = {
    "answer",
    "reply",
    "selleranswer",
    "sellerreply",
    "response",
    "commentanswer",
    "replytext",
    "answertext",
    "product",
    "productdata",
    "productinfo",
    "sku",
    "skudata",
    "seller",
    "author",
    "customer",
    "buyer",
    "photos",
    "photo",
    "images",
    "image",
    "media",
    "attachments",
}


def _review_text_mappings(
    review: Any,
    *,
    max_depth: int = 4,
) -> list[dict[str, Any]]:
    if not isinstance(review, dict):
        return []
    mappings: list[dict[str, Any]] = []
    queue: list[tuple[dict[str, Any], int]] = [(review, 0)]
    visited: set[int] = set()
    while queue:
        mapping, depth = queue.pop(0)
        identity = id(mapping)
        if identity in visited:
            continue
        visited.add(identity)
        mappings.append(mapping)
        if depth >= max_depth:
            continue
        for key, nested in mapping.items():
            normalized_key = "".join(
                character
                for character in str(key).casefold()
                if character.isalnum()
            )
            if normalized_key in _REVIEW_TEXT_SKIP_CONTAINERS:
                continue
            if isinstance(nested, dict):
                queue.append((nested, depth + 1))
            elif isinstance(nested, list):
                queue.extend(
                    (item, depth + 1)
                    for item in nested
                    if isinstance(item, dict)
                )
    return mappings


def _review_section_text(
    mappings: list[dict[str, Any]],
    keys: tuple[str, ...],
) -> str:
    for mapping in mappings:
        value = _first_present(mapping, keys)
        text = _text_value(value)
        if text:
            return text
    return ""


def review_text_sections(review: Any) -> list[tuple[str, str]]:
    """Return all buyer-written review sections without seller replies.

    Uzum can store a review in separate advantages/disadvantages fields while
    the general comment is empty. Returning named sections prevents a real
    complaint from being rendered as an em dash.
    """

    mappings = _review_text_mappings(review)
    raw_sections = (
        ("advantages", _review_section_text(mappings, REVIEW_ADVANTAGE_KEYS)),
        (
            "disadvantages",
            _review_section_text(mappings, REVIEW_DISADVANTAGE_KEYS),
        ),
        ("comment", _review_section_text(mappings, REVIEW_COMMENT_KEYS)),
    )
    sections: list[tuple[str, str]] = []
    seen: set[str] = set()
    for kind, text in raw_sections:
        normalized = text.casefold()
        if not text or normalized in seen:
            continue
        seen.add(normalized)
        sections.append((kind, text))
    return sections


def _looks_like_review(value: Any) -> bool:
    """Accept only real review rows, not pagination/summary/service objects."""

    if not isinstance(value, dict):
        return False

    review_id = _first_present(value, REVIEW_ID_KEYS)
    if not _meaningful(review_id):
        return False

    rating = _first_present(value, REVIEW_RATING_KEYS)
    return bool(review_text_sections(value)) or _meaningful(rating)


def _answer_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        text = value.strip()
        return "" if text.casefold() in {"", "none", "null", "—", "-"} else text
    if isinstance(value, dict):
        for key in (
            "text",
            "content",
            "comment",
            "message",
            "description",
            "answer",
            "reply",
            "value",
        ):
            text = _answer_text(value.get(key))
            if text:
                return text
    if isinstance(value, list):
        for item in value:
            text = _answer_text(item)
            if text:
                return text
    return ""


def _has_seller_reply(value: dict[str, Any]) -> tuple[bool, str]:
    for key in REVIEW_ANSWER_KEYS:
        if key not in value:
            continue
        text = _answer_text(value.get(key))
        if text:
            return True, text

    for key in REVIEW_ANSWER_FLAG_KEYS:
        if key not in value:
            continue
        raw = value.get(key)
        if raw is True or str(raw or "").strip().casefold() in {
            "1",
            "true",
            "yes",
            "answered",
            "replied",
            "with_reply",
            "with-reply",
        }:
            return True, ""

    answered_statuses = {
        "answered",
        "replied",
        "with_reply",
        "with-reply",
        "reply_created",
        "published",
    }
    for key in REVIEW_ANSWER_STATUS_KEYS:
        if key not in value:
            continue
        status = str(value.get(key) or "").strip().casefold()
        if status in answered_statuses:
            return True, ""

    return False, ""


def _normalize_review_item(value: dict[str, Any]) -> dict[str, Any]:
    """Expose cabinet reply state through fields consumed by main.py.

    Different cabinet versions represent a seller answer as text, nested JSON,
    a boolean flag or a status. main.py already understands sellerAnswer, so we
    normalize all those variants here without coupling the UI to one API shape.
    """

    row = dict(value)
    answered, answer_text = _has_seller_reply(row)
    if answered:
        current = _answer_text(row.get("sellerAnswer"))
        row["sellerAnswer"] = current or answer_text or "answered"
    return row


def _clean_review_rows(value: list[Any]) -> list[dict[str, Any]]:
    return [
        _normalize_review_item(item)
        for item in value
        if isinstance(item, dict) and _looks_like_review(item)
    ]


def extract_review_items(payload: Any) -> tuple[list[dict[str, Any]], bool]:
    """Return real review rows and whether the response shape was recognized.

    Explicitly empty review/content arrays remain valid responses. Non-review
    dictionaries inside a recognized list are filtered instead of becoming
    phantom unanswered reviews.
    """

    if isinstance(payload, list):
        rows = _clean_review_rows(payload)
        return rows, not payload or bool(rows)
    if not isinstance(payload, dict):
        return [], False

    for key in REVIEW_LIST_KEYS:
        if key not in payload:
            continue
        value = payload.get(key)
        if isinstance(value, list):
            rows = _clean_review_rows(value)
            if not value or rows:
                return rows, True
        elif isinstance(value, dict):
            rows, recognized = extract_review_items(value)
            if recognized:
                return rows, True

    for key in REVIEW_ENVELOPE_KEYS:
        if key not in payload:
            continue
        rows, recognized = extract_review_items(payload.get(key))
        if recognized:
            return rows, True

    for value in payload.values():
        if isinstance(value, dict):
            rows, recognized = extract_review_items(value)
            if recognized:
                return rows, True
    return [], False


def build_review_reply_payload(
    *,
    text: str,
    field: str = "text",
    review_id: str = "",
    shop_id: int | None = None,
    seller_id: int | str | None = None,
    include_ids: bool = False,
    official: bool = True,
) -> list[dict[str, Any]] | dict[str, Any]:
    if official:
        review_value: int | str
        normalized_review_id = str(review_id or "").strip()
        if normalized_review_id.isdigit():
            review_value = int(normalized_review_id)
        else:
            review_value = normalized_review_id
        return [
            {
                "reviewId": review_value,
                "content": str(text),
            }
        ]

    payload: dict[str, Any] = {str(field or "text"): str(text)}
    if include_ids:
        if review_id:
            payload["reviewId"] = str(review_id)
        if shop_id is not None:
            payload["shopId"] = int(shop_id)
        if seller_id not in (None, ""):
            payload["sellerId"] = seller_id
    return payload
