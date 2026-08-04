from __future__ import annotations

import re
from collections.abc import Awaitable, Callable
from datetime import datetime, timedelta, timezone
from difflib import SequenceMatcher
from html import escape
from typing import Any

_UZBEK_MARKERS = {
    "afsus",
    "ammo",
    "bilan",
    "bo'ldi",
    "bo‘ldi",
    "ekan",
    "emas",
    "ham",
    "juda",
    "keladi",
    "keldi",
    "kechik",
    "ketvotti",
    "komplekt",
    "mahsulot",
    "menga",
    "mos",
    "noqulay",
    "o'lcham",
    "o‘ lcham",
    "o‘lcham",
    "qadoq",
    "qulay",
    "rahmat",
    "sifat",
    "tovar",
    "uchun",
    "ishlam",
    "yaxshi",
    "yetishm",
    "yoqmadi",
    "yoqdi",
    "yomon",
    "zo'r",
    "zo‘r",
}

_UZBEK_CYRILLIC_MARKERS = {
    "жуда",
    "лекин",
    "махсулот",
    "маҳсулот",
    "рахмат",
    "раҳмат",
    "сифат",
    "учун",
    "яхши",
    "ёмон",
}

_FORBIDDEN_REPLY_PATTERNS = (
    re.compile(r"https?://|www\.|t\.me/|@[a-z0-9_]{4,}", re.IGNORECASE),
    re.compile(r"\b[\w.+-]+@[\w.-]+\.[a-z]{2,}\b", re.IGNORECASE),
    re.compile(r"(?:\+?\d[\s()\-]*){9,}"),
)

_FORBIDDEN_PROMISES = (
    "вернем деньги",
    "вернём деньги",
    "возместим",
    "компенсируем",
    "гарантируем",
    "дадим скидку",
    "предоставим скидку",
    "напишите в telegram",
    "напишите в телеграм",
    "свяжитесь по номеру",
    "pulni qaytaramiz",
    "zararni qoplaymiz",
    "kompensatsiya beramiz",
    "kafolat beramiz",
    "chegirma beramiz",
    "telegramga yozing",
    "raqamga qo'ng'iroq",
    "raqamga qo‘ng‘iroq",
)

_NEGATIVE_TOPIC_MARKERS = (
    (
        "completeness",
        (
            "не хватает",
            "нет в комплект",
            "отсутств",
            "не положили",
            "yetishm",
            "komplektda yo'q",
            "komplektda yo‘q",
            "kam chiq",
        ),
    ),
    (
        "quality",
        (
            "брак",
            "слом",
            "не работ",
            "не включ",
            "не держ",
            "застеж",
            "застёж",
            "раскрыв",
            "расстег",
            "протека",
            "течет",
            "течёт",
            "yirtil",
            "buzil",
            "ishlam",
            "ochil",
            "ocil",
            "brak",
        ),
    ),
    (
        "packaging",
        ("помят", "поврежд", "разорван", "ezil", "shikast", "yirtilgan qadoq"),
    ),
    (
        "delivery",
        ("задерж", "долго достав", "не достав", "kechik", "yetib kelmadi"),
    ),
    (
        "appearance",
        (
            "не совпад",
            "другой цвет",
            "не как на фото",
            "не такой",
            "boshqacha",
            "rasmdagidek emas",
            "rang mos emas",
        ),
    ),
    (
        "size",
        (
            "не подош",
            "маломер",
            "большемер",
            "тесн",
            "слишком мал",
            "слишком больш",
            "mos kelm",
            "tor ekan",
            "keng ekan",
        ),
    ),
    (
        "use",
        ("неудоб", "не помог", "нет эффекта", "noqulay", "yordam bermadi"),
    ),
)

_TOPIC_MARKERS = (
    (
        "completeness",
        ("комплект", "комплектац", "набор", "komplekt", "to'plam", "to‘plam"),
    ),
    (
        "size",
        (
            "размер",
            "маломер",
            "большемер",
            "подош",
            "сидит",
            "o'lcham",
            "o‘lcham",
            "olcham",
            "razmer",
            "mos keldi",
        ),
    ),
    (
        "quality",
        (
            "качест",
            "материал",
            "ткан",
            "шов",
            "брак",
            "застеж",
            "застёж",
            "sifat",
            "material",
            "mato",
            "tikuv",
        ),
    ),
    ("packaging", ("упаков", "короб", "qadoq", "quti")),
    ("delivery", ("достав", "курьер", "быстр", "yetkaz", "kuryer", "tez keldi")),
    (
        "appearance",
        ("цвет", "вид", "фото", "красив", "rang", "ko'rin", "ko‘rin", "rasm", "chiroy"),
    ),
    ("use", ("работ", "эффект", "помог", "удоб", "ishla", "natija", "yordam", "qulay")),
)

_GENERAL_NEGATIVE_MARKERS = (
    "не понрав",
    "не соответствует",
    "плох",
    "ужас",
    "разочар",
    "yoqmadi",
    "yomon",
    "hafsalam",
)


def _normalize_review_text(text: str) -> str:
    return " ".join(
        str(text or "").casefold().replace("’", "'").replace("‘", "'").split()
    )


def review_has_negative_cue(text: str) -> bool:
    normalized = _normalize_review_text(text)
    markers = _GENERAL_NEGATIVE_MARKERS + tuple(
        marker
        for _, topic_markers in _NEGATIVE_TOPIC_MARKERS
        for marker in topic_markers
    )
    return any(marker in normalized for marker in markers)


def review_reply_topic(text: str) -> str:
    """Classify the concrete issue before generic positive mentions."""

    normalized = _normalize_review_text(text)
    scored = [
        (sum(marker in normalized for marker in markers), topic)
        for topic, markers in _NEGATIVE_TOPIC_MARKERS
    ]
    issue_score, issue_topic = max(scored, default=(0, "general"))
    if issue_score:
        return issue_topic
    for topic, markers in _TOPIC_MARKERS:
        if any(marker in normalized for marker in markers):
            return topic
    return "general"


def detect_review_language(text: str, fallback: str = "ru") -> str:
    """Return ru/uz without sending buyer data to a separate detector."""

    normalized_fallback = "uz" if str(fallback).lower() == "uz" else "ru"
    normalized = " ".join(
        str(text or "").casefold().replace("’", "'").replace("‘", "'").split()
    )
    if not normalized:
        return normalized_fallback
    if any(marker in normalized for marker in _UZBEK_CYRILLIC_MARKERS):
        return "uz"
    if any(marker in normalized for marker in _UZBEK_MARKERS):
        return "uz"
    cyrillic = len(re.findall(r"[а-яё]", normalized, re.IGNORECASE))
    latin = len(re.findall(r"[a-z]", normalized, re.IGNORECASE))
    if cyrillic >= max(3, latin):
        return "ru"
    return normalized_fallback


def _normalized_similarity_text(value: str) -> str:
    return " ".join(
        re.findall(
            r"[a-zа-яё0-9']+",
            str(value or "").casefold().replace("’", "'").replace("‘", "'"),
            re.IGNORECASE,
        )
    )


def review_reply_similarity(left: str, right: str) -> float:
    normalized_left = _normalized_similarity_text(left)
    normalized_right = _normalized_similarity_text(right)
    if not normalized_left or not normalized_right:
        return 0.0
    sequence_score = SequenceMatcher(
        None,
        normalized_left,
        normalized_right,
    ).ratio()
    left_tokens = set(normalized_left.split())
    right_tokens = set(normalized_right.split())
    union = left_tokens | right_tokens
    token_score = len(left_tokens & right_tokens) / len(union) if union else 0.0
    return max(sequence_score, token_score)


def review_reply_is_near_duplicate(
    candidate: str,
    recent_replies: list[str] | tuple[str, ...] | set[str],
    *,
    threshold: float = 0.82,
) -> bool:
    return any(
        review_reply_similarity(candidate, previous) >= float(threshold)
        for previous in recent_replies
        if str(previous or "").strip()
    )


def review_reply_is_safe(text: str, lang: str) -> bool:
    """Validate a local reply before it is written to Uzum."""

    cleaned = " ".join(str(text or "").split()).strip()
    language = "uz" if str(lang).lower() == "uz" else "ru"
    if not 20 <= len(cleaned) <= 600:
        return False
    if any(pattern.search(cleaned) for pattern in _FORBIDDEN_REPLY_PATTERNS):
        return False
    lowered = cleaned.casefold()
    if any(phrase in lowered for phrase in _FORBIDDEN_PROMISES):
        return False
    if "<" in cleaned or ">" in cleaned:
        return False
    if language == "ru":
        return len(re.findall(r"[а-яё]", cleaned, re.IGNORECASE)) >= 5
    return len(re.findall(r"[a-z]", cleaned, re.IGNORECASE)) >= 5


def load_review_reply_preferences(
    connect: Any,
    telegram_id: int | None,
    shop_id: int | None,
) -> dict[str, Any]:
    if telegram_id is None or shop_id is None:
        return {"tone": "warm", "signature": ""}
    with connect() as connection:
        row = connection.execute(
            """
            SELECT tone, signature, ai_personalization_enabled,
                   auto_reply_enabled
            FROM review_reply_preferences
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchone()
    return (
        dict(row)
        if row
        else {
            "tone": "warm",
            "signature": "",
            "ai_personalization_enabled": 0,
            "auto_reply_enabled": 0,
        }
    )


def recent_review_reply_texts(
    connect: Any,
    telegram_id: int | None,
    shop_id: int | None,
    *,
    limit: int = 12,
) -> list[str]:
    if telegram_id is None or shop_id is None:
        return []
    with connect() as connection:
        rows = connection.execute(
            """
            SELECT draft_text
            FROM cabinet_review_items
            WHERE telegram_id = ? AND shop_id = ?
              AND reply_status = 'sent'
              AND draft_text IS NOT NULL
            ORDER BY replied_at DESC, id DESC
            LIMIT ?
            """,
            (int(telegram_id), int(shop_id), max(1, int(limit))),
        ).fetchall()
    return [
        " ".join(str(row["draft_text"] or "").split())
        for row in rows
        if str(row["draft_text"] or "").strip()
    ]


def apply_review_reply_tone(
    text: str,
    *,
    lang: str,
    tone: str,
    signature: str = "",
) -> str:
    normalized = str(tone or "warm").lower()
    result = str(text or "").strip()
    if normalized == "brief":
        sentences = [
            part.strip() for part in result.replace("!", ".").split(".") if part.strip()
        ]
        result = ". ".join(sentences[:2]).strip()
        if result and not result.endswith((".", "!", "?")):
            result += "."
    elif normalized == "formal":
        prefix = "Hurmatli xaridor, " if lang == "uz" else "Уважаемый покупатель, "
        result = prefix + result[:1].lower() + result[1:]
        result = result.replace("!", ".")
    clean_signature = " ".join(str(signature or "").split())[:80]
    if clean_signature:
        result = f"{result}\n\n{clean_signature}"
    return result


def build_review_auto_reply_notification(
    base: str,
    lang: str,
    result: dict[str, Any],
) -> str:
    status = str(result.get("status") or "")
    reply_text = str(result.get("text") or "").strip()
    uz = str(lang).lower() == "uz"
    if status == "sent" and reply_text:
        suffix = (
            f"\n\n🤖 <b>Avtojavob nashr qilindi:</b>\n{escape(reply_text)}"
            if uz
            else f"\n\n🤖 <b>Автоответ опубликован:</b>\n{escape(reply_text)}"
        )
    elif status == "verification_required":
        suffix = (
            "\n\n⚠️ Avtojavob yuborildi, ammo Uzum natijani tasdiqlamadi. "
            "Takroriy javob yuborilmadi."
            if uz
            else "\n\n⚠️ Автоответ был отправлен, но Uzum не подтвердил "
            "результат. Повторный ответ не отправлялся."
        )
    elif status == "failed":
        suffix = (
            "\n\n⚠️ Avtojavob nashr qilinmadi. Sharhni ochib, qoralamani "
            "tekshirishingiz mumkin."
            if uz
            else "\n\n⚠️ Автоответ не опубликован. Откройте отзыв, чтобы "
            "проверить сохранённый черновик."
        )
    else:
        return base
    return base + suffix


def review_auto_reply_claim_is_stale(
    claim: dict[str, Any],
    *,
    stale_seconds: int = 15 * 60,
) -> bool:
    raw_claimed_at = claim.get("claimed_at")
    if not raw_claimed_at:
        return False
    try:
        claimed_at = datetime.fromisoformat(str(raw_claimed_at).replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return False
    if claimed_at.tzinfo is None:
        claimed_at = claimed_at.replace(tzinfo=timezone.utc)
    return claimed_at.astimezone(timezone.utc) <= datetime.now(
        timezone.utc
    ) - timedelta(seconds=max(1, int(stale_seconds)))


async def reconcile_stale_review_auto_reply_publish(
    row: dict[str, Any],
    claim: dict[str, Any],
    *,
    answer_visible: Callable[[int, str], Awaitable[bool]],
    update_record: Callable[..., None],
    update_claim: Callable[..., None],
) -> dict[str, Any]:
    """Resolve an ambiguous post-restart cabinet write without resending it."""

    reply_text = str(claim.get("reply_text") or "").strip()
    reply_language = str(claim.get("reply_language") or "")
    source = str(claim.get("source") or "local_rules")
    review_id = str(row.get("review_id") or "")
    last_error = "stale_publish_not_visible"
    try:
        visible = bool(
            review_id and await answer_visible(int(row["shop_id"]), review_id)
        )
    except (OSError, RuntimeError, TypeError, ValueError) as error:
        visible = False
        last_error = f"stale_publish_check_failed:{type(error).__name__}"

    if visible:
        status = "sent"
        update_record(
            int(row["id"]),
            draft_text=reply_text,
            draft_source=source,
            reply_status=status,
            replied=True,
        )
    else:
        status = "verification_required"
        update_record(
            int(row["id"]),
            draft_text=reply_text,
            draft_source=source,
            reply_status=status,
            last_error=last_error,
        )
    update_claim(
        row,
        status=status,
        reply_text=reply_text,
        reply_language=reply_language,
        source=source,
        last_error=None if visible else last_error,
        completed=True,
    )
    result = {
        "status": status,
        "text": reply_text,
        "language": reply_language,
        "source": source,
        "reconciled": True,
    }
    if not visible:
        result["error"] = last_error
    return result
