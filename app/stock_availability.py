from __future__ import annotations

import math
from collections.abc import Mapping, MutableMapping
from typing import Any

SALE_ELIGIBLE_PRODUCT_STATUSES = {
    "ACTIVE",
    "IN_STOCK",
    "OUT_OF_STOCK",
    "RUN_OUT",
}
BLOCKED_PRODUCT_STATUSES = {
    "BLOCKED",
    "PERM_BANNED",
    "SKU_BLOCKED",
}
ARCHIVED_PRODUCT_STATUSES = {
    "ARCHIVED",
    "DELETED",
}
INACTIVE_PRODUCT_STATUSES = {
    "INACTIVE",
    "NOT_READY_TO_SEND",
    "NO_SKU",
    "READY_TO_SEND",
    "SENT",
}
BLOCKED_MODERATION_STATUSES = {
    "PERM_BANNED",
}
PENDING_MODERATION_STATUSES = {
    "NOT_MODERATED",
    "ON_MODERATION",
    "ON_PREMODERATION",
}

AVAILABILITY_PRIORITY = {
    "sellable": 0,
    "unknown": 1,
    "inactive": 2,
    "moderation": 3,
    "archived": 4,
    "blocked": 5,
}


def enum_code(value: Any) -> str:
    """Return a stable upper-case enum code from common Uzum response shapes."""
    if isinstance(value, Mapping):
        for key in ("value", "code", "status", "state", "name"):
            candidate = value.get(key)
            if candidate not in (None, ""):
                return enum_code(candidate)
        return ""
    text = str(value or "").strip()
    return text.upper().replace("-", "_").replace(" ", "_")


def optional_bool(value: Any) -> bool | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return bool(value)
    normalized = str(value).strip().lower()
    if normalized in {"1", "true", "yes", "y", "да", "ha"}:
        return True
    if normalized in {"0", "false", "no", "n", "нет", "yo'q", "yo‘q"}:
        return False
    return None


def finite_number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def classify_stock_availability(row: Mapping[str, Any]) -> str:
    """Classify whether a physical SKU balance can actually be sold.

    Uzum's Product API deliberately separates physical quantities from product
    and moderation state.  A positive ``quantityActive`` therefore does not by
    itself mean that buyers can order the SKU.
    """

    product_status = enum_code(
        row.get("product_status")
        or row.get("status")
    )
    moderation_status = enum_code(row.get("moderation_status"))
    sku_blocked = optional_bool(row.get("sku_blocked"))
    archived = optional_bool(row.get("archived"))
    has_any_sku_blocked = optional_bool(row.get("has_any_sku_blocked"))
    blocking_reason = str(row.get("blocking_reason") or "").strip()
    sku_block_reason = str(
        row.get("sku_block_reason_title")
        or row.get("sku_block_reason_message")
        or ""
    ).strip()

    if archived is True or product_status in ARCHIVED_PRODUCT_STATUSES:
        return "archived"
    if (
        sku_blocked is True
        or product_status in BLOCKED_PRODUCT_STATUSES
        or moderation_status in BLOCKED_MODERATION_STATUSES
        or (sku_blocked is not False and bool(blocking_reason or sku_block_reason))
    ):
        return "blocked"
    if product_status in SALE_ELIGIBLE_PRODUCT_STATUSES:
        # Uzum can keep the currently published SKU in sale while a card edit
        # is being moderated.  In that case ProductStatus remains IN_STOCK
        # (or another sale-eligible value), while moderationStatus temporarily
        # becomes ON_MODERATION/ON_PREMODERATION/NOT_MODERATED.  The explicit
        # SKU flags are authoritative: do not hide live stock merely because
        # an update to the card has not finished moderation.
        # The product-level flag only says that at least one SKU is blocked.
        # If this SKU has no explicit boolean, its availability is ambiguous
        # and must not be silently counted as sellable.
        if has_any_sku_blocked is True and sku_blocked is None:
            return "unknown"
        return "sellable"
    if moderation_status in PENDING_MODERATION_STATUSES:
        return "moderation"
    if product_status in INACTIVE_PRODUCT_STATUSES:
        return "inactive"
    return "unknown"


def stock_availability_rank(row_or_state: Mapping[str, Any] | str) -> int:
    state = (
        classify_stock_availability(row_or_state)
        if isinstance(row_or_state, Mapping)
        else str(row_or_state or "unknown")
    )
    return AVAILABILITY_PRIORITY.get(state, AVAILABILITY_PRIORITY["unknown"])


def annotate_stock_availability(
    row: MutableMapping[str, Any],
) -> MutableMapping[str, Any]:
    """Attach physical, sellable and unavailable quantities to one SKU row."""

    physical_fbo = max(
        0.0,
        float(
            finite_number(
                row.get("physical_fbo")
                if row.get("physical_fbo") is not None
                else row.get("fbo")
            )
            or 0.0
        ),
    )
    physical_fbs = max(
        0.0,
        float(
            finite_number(
                row.get("physical_fbs")
                if row.get("physical_fbs") is not None
                else row.get("fbs")
            )
            or 0.0
        ),
    )
    explicit_total = finite_number(
        row.get("physical_total")
        if row.get("physical_total") is not None
        else row.get("total")
    )
    physical_total = (
        max(0.0, float(explicit_total))
        if explicit_total is not None
        else physical_fbo + physical_fbs
    )
    state = classify_stock_availability(row)
    sale_eligible = state == "sellable"
    sellable_fbo = physical_fbo if sale_eligible else 0.0
    sellable_fbs = physical_fbs if sale_eligible else 0.0
    sellable_total = physical_total if sale_eligible else 0.0

    row["availability_state"] = state
    row["sale_eligible"] = sale_eligible
    row["physical_fbo"] = physical_fbo
    row["physical_fbs"] = physical_fbs
    row["physical_total"] = physical_total
    row["sellable_fbo"] = sellable_fbo
    row["sellable_fbs"] = sellable_fbs
    row["sellable_total"] = sellable_total
    row["unavailable_fbo"] = max(0.0, physical_fbo - sellable_fbo)
    row["unavailable_fbs"] = max(0.0, physical_fbs - sellable_fbs)
    row["unavailable_total"] = max(0.0, physical_total - sellable_total)
    return row


def stock_sale_eligible(row: Mapping[str, Any]) -> bool:
    value = optional_bool(row.get("sale_eligible"))
    if value is not None:
        return value
    return classify_stock_availability(row) == "sellable"


def stock_physical_quantity(row: Mapping[str, Any], field: str = "total") -> float:
    key = f"physical_{field}"
    value = finite_number(row.get(key))
    if value is None:
        value = finite_number(row.get(field))
    return max(0.0, float(value or 0.0))


def stock_sellable_quantity(row: Mapping[str, Any], field: str = "total") -> float:
    key = f"sellable_{field}"
    value = finite_number(row.get(key))
    if value is not None:
        return max(0.0, float(value))
    return stock_physical_quantity(row, field) if stock_sale_eligible(row) else 0.0


def stock_restriction_reason(row: Mapping[str, Any]) -> str:
    for key in (
        "sku_block_reason_message",
        "sku_block_reason_title",
        "blocking_reason",
        "product_status_description",
        "moderation_status_title",
        "product_status_title",
    ):
        value = " ".join(str(row.get(key) or "").split())
        if value:
            return value
    return ""


def stock_availability_label(state_or_row: Mapping[str, Any] | str, lang: str = "ru") -> str:
    state = (
        classify_stock_availability(state_or_row)
        if isinstance(state_or_row, Mapping)
        else str(state_or_row or "unknown")
    )
    uz = str(lang or "ru").lower().startswith("uz")
    labels = {
        "sellable": ("Доступен к продаже", "Sotuvga mavjud"),
        "blocked": ("Заблокирован", "Bloklangan"),
        "archived": ("В архиве", "Arxivda"),
        "moderation": ("Не продаётся: модерация", "Sotilmaydi: moderatsiya"),
        "inactive": ("Не активен для продажи", "Sotuv uchun faol emas"),
        "unknown": (
            "Доступность не подтверждена",
            "Sotuvga mavjudligi tasdiqlanmagan",
        ),
    }
    ru, uz_label = labels.get(state, labels["unknown"])
    return uz_label if uz else ru
