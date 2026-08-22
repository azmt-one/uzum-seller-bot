from __future__ import annotations

"""Strict FBO-only cancellation candidate extraction from Seller OpenAPI finance rows.

This module does not fetch data itself and does not write client loss state.  It
accepts rows already loaded by the production `_load_finance_range_flexible`
path and extracts only indirect shortage candidates with all of these facts:

* finance row is explicitly `scheme=FBO`;
* Uzum provided a positive cancelled quantity;
* Uzum provided a strong SKU identifier (skuId/sellerSku/shopSku/offerId/barcode);
* cancellation reason matches a narrow shortage/missing-product vocabulary.

These rows remain candidates, never confirmed warehouse losses.
"""

from collections import defaultdict
from collections.abc import Callable, Mapping, Sequence
from html import escape
from typing import Any

POLICY_VERSION = 108

_REASON_GROUPS: tuple[tuple[str, tuple[str, ...]], ...] = (
    (
        "Товара не оказалось в заказе",
        (
            "товара не оказалось в заказе",
            "товар не оказался в заказе",
            "item was not in the order",
            "item not in order",
        ),
    ),
    (
        "Недостача",
        (
            "недостач",
            "shortage",
        ),
    ),
    (
        "Товар отсутствует",
        (
            "товар отсутствует",
            "товар отсутствовал",
            "item missing",
            "product missing",
            "missing item",
            "not_found_on_warehouse",
            "not_found_in_warehouse",
            "out_of_stock",
        ),
    ),
)

_STRONG_SKU_KEYS: tuple[tuple[str, ...], ...] = (
    ("skuid",),
    ("sellersku", "shopsku", "offerid"),
    ("barcode",),
)


def _text(value: Any, *, limit: int = 240) -> str:
    return " ".join(str(value or "").split())[:limit]


def _walk(value: Any, *, depth: int = 0):
    if depth > 6:
        return
    if isinstance(value, Mapping):
        for raw_key, nested in value.items():
            key = _text(raw_key, limit=80)
            if not key:
                continue
            if isinstance(nested, (Mapping, list, tuple)):
                yield from _walk(nested, depth=depth + 1)
            else:
                yield key, nested
        return
    if isinstance(value, (list, tuple)):
        for nested in list(value)[:80]:
            yield from _walk(nested, depth=depth + 1)


def _normalized_key(value: Any) -> str:
    return _text(value, limit=80).replace("_", "").replace("-", "").casefold()


def strong_sku(row: Mapping[str, Any]) -> str:
    leaves = [(_normalized_key(key), value) for key, value in _walk(row)]
    for group in _STRONG_SKU_KEYS:
        wanted = set(group)
        for key, value in leaves:
            if key not in wanted:
                continue
            text = _text(value, limit=120)
            if text and text not in {"0", "-", "—", "None", "null"}:
                return text
    return ""


def classify_shortage_reason(reason: Any) -> str:
    normalized = _text(reason, limit=600).casefold()
    if not normalized:
        return ""
    for label, needles in _REASON_GROUPS:
        if any(needle in normalized for needle in needles):
            return label
    return ""


def collect_fbo_cancel_candidates(
    rows: Sequence[Mapping[str, Any]],
    *,
    scheme_fn: Callable[[dict[str, Any]], str],
    reason_fn: Callable[[dict[str, Any]], str],
    cancelled_qty_fn: Callable[[dict[str, Any]], float],
) -> dict[str, Any]:
    scanned = explicit_fbo = ignored_non_fbo = unknown_scheme = 0
    fbo_cancelled_rows = matched_rows = missing_strong_sku = 0
    matched_units = 0.0
    grouped: dict[tuple[str, str], float] = defaultdict(float)

    for raw in rows:
        if not isinstance(raw, Mapping):
            continue
        row = dict(raw)
        scanned += 1
        scheme = _text(scheme_fn(row), limit=20).upper()
        if scheme in {"FBS", "DBS"}:
            ignored_non_fbo += 1
            continue
        if scheme != "FBO":
            unknown_scheme += 1
            continue
        explicit_fbo += 1

        try:
            cancelled_qty = float(cancelled_qty_fn(row) or 0)
        except (TypeError, ValueError, OverflowError):
            cancelled_qty = 0.0
        if cancelled_qty <= 0:
            continue
        fbo_cancelled_rows += 1

        category = classify_shortage_reason(reason_fn(row))
        if not category:
            continue
        sku = strong_sku(row)
        if not sku:
            missing_strong_sku += 1
            continue
        matched_rows += 1
        matched_units += cancelled_qty
        grouped[(sku, category)] += cancelled_qty

    candidates = [
        {"sku": sku, "reason": reason, "quantity": quantity}
        for (sku, reason), quantity in grouped.items()
    ]
    candidates.sort(key=lambda item: (-float(item["quantity"]), str(item["sku"])))

    return {
        "policy_version": POLICY_VERSION,
        "scanned_rows": scanned,
        "explicit_fbo_rows": explicit_fbo,
        "ignored_non_fbo_rows": ignored_non_fbo,
        "unknown_scheme_rows": unknown_scheme,
        "fbo_cancelled_rows": fbo_cancelled_rows,
        "matched_rows": matched_rows,
        "matched_units": matched_units,
        "missing_strong_sku_rows": missing_strong_sku,
        "candidates": candidates,
        "confirmed_losses": 0,
        "client_loss_state_changed": False,
        "fbs_dbs_order_requests": 0,
    }


def _qty_text(value: Any) -> str:
    try:
        number = float(value or 0)
    except (TypeError, ValueError, OverflowError):
        return "0"
    if number.is_integer():
        return str(int(number))
    return f"{number:.3f}".rstrip("0").rstrip(".")


def render_fbo_cancel_candidates(result: Mapping[str, Any]) -> str:
    rows = result.get("candidates")
    candidates = rows if isinstance(rows, list) else []
    lines = [
        "🔍 <b>FBO · кандидаты по отменам Uzum</b>",
        "",
        "• Источник: <code>Seller OpenAPI /v1/finance/orders</code>",
        "• Правило: только <b>scheme=FBO</b> + положительное отменённое количество + сильный SKU + причина отсутствия товара.",
        "• FBS/DBS order API: <b>0 запросов</b>.",
        "",
        f"• Просмотрено finance-строк: <b>{int(result.get('scanned_rows') or 0)}</b>",
        f"• Явно FBO: <b>{int(result.get('explicit_fbo_rows') or 0)}</b>",
        f"• FBS/DBS отброшено: <b>{int(result.get('ignored_non_fbo_rows') or 0)}</b>",
        f"• Без доказанной схемы отброшено: <b>{int(result.get('unknown_scheme_rows') or 0)}</b>",
        f"• Отменённых FBO-строк: <b>{int(result.get('fbo_cancelled_rows') or 0)}</b>",
        f"• Совпадений по причине + SKU: <b>{int(result.get('matched_rows') or 0)}</b> · <b>{_qty_text(result.get('matched_units'))} ед.</b>",
    ]

    if candidates:
        lines.extend(["", "<b>Кандидаты:</b>"])
        for index, item in enumerate(candidates[:30], start=1):
            lines.append(
                f"{index}. SKU <code>{escape(_text(item.get('sku'), limit=120))}</code> · "
                f"<b>{_qty_text(item.get('quantity'))} ед.</b> · "
                f"{escape(_text(item.get('reason'), limit=160))}"
            )
        if len(candidates) > 30:
            lines.append(f"… ещё {len(candidates) - 30} SKU")
        lines.extend(
            [
                "",
                "⚠️ Это <b>косвенные кандидаты</b> по сообщению Uzum об отмене, а не подтверждённый складской реестр потерь.",
            ]
        )
    else:
        lines.extend(
            [
                "",
                "ℹ️ В проверенных OpenAPI finance-строках нет FBO-кандидатов, удовлетворяющих всем строгим условиям.",
                "Это не означает «0 потерь».",
            ]
        )

    return "\n".join(lines)


__all__ = [
    "POLICY_VERSION",
    "classify_shortage_reason",
    "collect_fbo_cancel_candidates",
    "render_fbo_cancel_candidates",
    "strong_sku",
]
