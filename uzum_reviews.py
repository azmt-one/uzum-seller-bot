from __future__ import annotations

from typing import Any
from urllib.parse import urlencode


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
    "review",
    "content",
    "message",
    "description",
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
            "rating": str(rating or "ALL"),
            "page": max(0, int(page)),
            "size": max(1, int(size)),
        }
    )
    seller_value = str(seller_id if seller_id not in (None, "") else shop_id)
    raw = [
        f"/seller/{seller_value}/reviews?{query}",
        f"/seller/{seller_value}/review?{query}",
        f"/seller/shop/{int(shop_id)}/reviews?{query}",
        f"/seller/shop/{int(shop_id)}/review?{query}",
        (
            "/seller/reviews?"
            + urlencode(
                {
                    "sellerId": seller_value,
                    "shopId": int(shop_id),
                    "rating": str(rating or "ALL"),
                    "page": max(0, int(page)),
                    "size": max(1, int(size)),
                }
            )
        ),
        (
            "/seller/review?"
            + urlencode(
                {
                    "sellerId": seller_value,
                    "shopId": int(shop_id),
                    "rating": str(rating or "ALL"),
                    "page": max(0, int(page)),
                    "size": max(1, int(size)),
                }
            )
        ),
        f"/seller/shop/{int(shop_id)}/feedbacks?{query}",
        f"/seller/shop/{int(shop_id)}/feedback?{query}",
    ]
    return list(dict.fromkeys(raw))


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
    seller_value = str(seller_id if seller_id not in (None, "") else shop_id)
    raw = [
        f"/seller/{seller_value}/reviews/{review_id}/reply",
        f"/seller/{seller_value}/reviews/{review_id}/answer",
        f"/seller/{seller_value}/review/{review_id}/reply",
        f"/seller/{seller_value}/review/{review_id}/answer",
        f"/seller/shop/{int(shop_id)}/reviews/{review_id}/reply",
        f"/seller/shop/{int(shop_id)}/reviews/{review_id}/answer",
    ]
    return list(dict.fromkeys(raw))


def _looks_like_review(value: Any) -> bool:
    if not isinstance(value, dict):
        return False
    keys = {str(key) for key in value}
    return bool(keys.intersection(REVIEW_ID_KEYS)) and bool(
        keys.intersection(REVIEW_TEXT_KEYS)
        or keys.intersection({"rating", "stars", "mark", "grade", "score"})
    )


def extract_review_items(payload: Any) -> tuple[list[dict[str, Any]], bool]:
    """Return review rows and whether the response shape was recognized.

    An explicitly empty ``reviews``/``content`` list is a valid response. A
    random empty object is not, which lets callers safely probe read-only
    candidate endpoints without treating an unrelated 200 response as success.
    """

    if isinstance(payload, list):
        rows = [item for item in payload if isinstance(item, dict)]
        return rows, not rows or any(_looks_like_review(item) for item in rows)
    if not isinstance(payload, dict):
        return [], False

    for key in REVIEW_LIST_KEYS:
        if key not in payload:
            continue
        value = payload.get(key)
        if isinstance(value, list):
            rows = [item for item in value if isinstance(item, dict)]
            if not rows or any(_looks_like_review(item) for item in rows):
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
) -> dict[str, Any]:
    payload: dict[str, Any] = {str(field or "text"): str(text)}
    if include_ids:
        if review_id:
            payload["reviewId"] = str(review_id)
        if shop_id is not None:
            payload["shopId"] = int(shop_id)
        if seller_id not in (None, ""):
            payload["sellerId"] = seller_id
    return payload
