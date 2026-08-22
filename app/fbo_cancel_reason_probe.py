from __future__ import annotations

"""R105 admin-only probe for cancellation reasons that may evidence FBO shortage.

The probe reads only manager finance history. It never calls /seller/fbs/* or
/seller/dbs/* and never promotes a cancellation to a confirmed loss. Explicit
FBS/DBS rows are discarded. Rows without an explicit scheme remain unproven.
"""

from collections import Counter
from collections.abc import Mapping, Sequence
from datetime import datetime, timedelta, timezone
from html import escape
from typing import Any
from urllib.parse import urlencode

POLICY_VERSION = 105
FINANCE_ORDERS_URL = "https://api.uzum.uz/api/seller/finance/orders"
STATUSES = ("CANCELED", "PARTIALLY_CANCELLED")
NON_FBO_SCHEMES = frozenset({"FBS", "DBS"})
WINDOW_DAYS = 30
DEFAULT_LOOKBACK_DAYS = 365
MAX_LOOKBACK_DAYS = 1095
PAGE_SIZE = 1000
MAX_PAGES_PER_WINDOW = 3
MAX_FIELD_PATHS = 32
MAX_DEPTH = 5

_REASON_KEY_TOKENS = ("reason", "cancel", "cause", "причин", "отмен")
_SCHEME_KEY_TOKENS = (
    "scheme",
    "orderscheme",
    "deliveryscheme",
    "fulfillmentscheme",
    "fulfilmentscheme",
)

# Public Seller Helper copy names these three signals. We only classify text
# into bounded categories; arbitrary cancellation text is never rendered.
_REASON_CATEGORIES: tuple[tuple[str, tuple[str, ...]], ...] = (
    (
        "Товара не оказалось в заказе",
        (
            "товара не оказалось в заказе",
            "товар не оказался в заказе",
        ),
    ),
    ("Недостача", ("недостач", "shortage")),
    (
        "Товар отсутствует",
        (
            "товар отсутствует",
            "товар отсутствовал",
            "item missing",
            "product missing",
        ),
    ),
)


def _text(value: Any, *, limit: int = 220) -> str:
    return " ".join(str(value or "").split())[:limit]


def _enum(value: Any) -> str:
    return _text(value, limit=80).strip().upper()


def _rows(payload: Any) -> list[dict[str, Any]]:
    current = payload
    for _ in range(8):
        if isinstance(current, list):
            return [dict(row) for row in current if isinstance(row, Mapping)]
        if not isinstance(current, Mapping):
            return []
        nested = None
        for key in (
            "payload",
            "data",
            "orders",
            "orderItems",
            "content",
            "items",
            "rows",
        ):
            value = current.get(key)
            if value is not None and value is not current:
                nested = value
                break
        if nested is None:
            return []
        current = nested
    return []


def _walk_scalars(value: Any, *, path: str = "", depth: int = 0):
    if depth > MAX_DEPTH:
        return
    if isinstance(value, Mapping):
        for raw_key, nested in value.items():
            key = _text(raw_key, limit=80)
            if not key:
                continue
            child = f"{path}.{key}" if path else key
            yield from _walk_scalars(nested, path=child, depth=depth + 1)
        return
    if isinstance(value, (list, tuple)):
        for nested in list(value)[:80]:
            yield from _walk_scalars(nested, path=path, depth=depth + 1)
        return
    if value is not None and path:
        yield path, value


def _explicit_scheme(row: Mapping[str, Any]) -> str:
    for path, value in _walk_scalars(row):
        key = path.rsplit(".", 1)[-1].replace("_", "").casefold()
        if key in _SCHEME_KEY_TOKENS:
            scheme = _enum(value)
            if scheme in {"FBO", "FBS", "DBS"}:
                return scheme
    return ""


def _reason_paths(row: Mapping[str, Any]) -> set[str]:
    result: set[str] = set()
    for path, _value in _walk_scalars(row):
        key = path.rsplit(".", 1)[-1].casefold()
        if any(token in key for token in _REASON_KEY_TOKENS):
            result.add(path[:180])
    return result


def _reason_categories(row: Mapping[str, Any]) -> set[str]:
    categories: set[str] = set()
    for path, value in _walk_scalars(row):
        key = path.rsplit(".", 1)[-1].casefold()
        if not any(token in key for token in _REASON_KEY_TOKENS):
            continue
        normalized = _text(value, limit=500).casefold()
        if not normalized:
            continue
        for label, needles in _REASON_CATEGORIES:
            if any(needle in normalized for needle in needles):
                categories.add(label)
    return categories


def _status(row: Mapping[str, Any]) -> str:
    for key in ("status", "orderStatus", "state"):
        if key in row:
            value = _enum(row.get(key))
            if value:
                return value
    return ""


def _identifier(row: Mapping[str, Any], names: Sequence[str]) -> str:
    lowered = {name.casefold() for name in names}
    for path, value in _walk_scalars(row):
        key = path.rsplit(".", 1)[-1].replace("_", "").casefold()
        if key not in lowered:
            continue
        text = _text(value, limit=100)
        if text:
            return text
    return ""


def _window_bounds(*, now: datetime, lookback_days: int):
    end = now
    start_limit = now - timedelta(days=int(lookback_days))
    while end > start_limit:
        start = max(start_limit, end - timedelta(days=WINDOW_DAYS))
        yield int(start.timestamp() * 1000), int(end.timestamp() * 1000)
        end = start


async def _load_window(cabinet: Any, shop_id: int, start_ms: int, end_ms: int):
    rows: list[dict[str, Any]] = []
    complete = True
    pages = 0
    for page in range(MAX_PAGES_PER_WINDOW):
        params = {
            "page": page,
            "size": PAGE_SIZE,
            "shopIds": int(shop_id),
            "dateFrom": int(start_ms),
            "dateTo": int(end_ms),
            "statuses": ",".join(STATUSES),
        }
        payload = await cabinet.request(
            "GET",
            f"{FINANCE_ORDERS_URL}?{urlencode(params)}",
            audit_shop_id=int(shop_id),
            accept_language="ru",
        )
        batch = _rows(payload)
        pages += 1
        rows.extend(batch)
        if len(batch) < PAGE_SIZE:
            break
    else:
        if rows and len(rows[-PAGE_SIZE:]) >= PAGE_SIZE:
            complete = False
    return rows, complete, pages


async def probe_fbo_cancel_reasons(
    cabinet: Any,
    shop_id: int,
    *,
    lookback_days: int = DEFAULT_LOOKBACK_DAYS,
    now: datetime | None = None,
) -> dict[str, Any]:
    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")
    days = max(1, min(MAX_LOOKBACK_DAYS, int(lookback_days)))
    scan_now = now or datetime.now(timezone.utc)
    if scan_now.tzinfo is None:
        scan_now = scan_now.replace(tzinfo=timezone.utc)

    total_rows = 0
    kept_rows = 0
    explicit_fbo = 0
    unknown_scheme = 0
    ignored_non_fbo = 0
    pages = 0
    complete = True
    reason_fields: Counter[str] = Counter()
    statuses: Counter[str] = Counter()
    categories_fbo: Counter[str] = Counter()
    categories_unknown: Counter[str] = Counter()
    matched_skus_fbo: set[str] = set()
    matched_skus_unknown: set[str] = set()
    matched_products_fbo: set[str] = set()
    matched_products_unknown: set[str] = set()

    for start_ms, end_ms in _window_bounds(now=scan_now, lookback_days=days):
        batch, window_complete, window_pages = await _load_window(
            cabinet,
            normalized_shop,
            start_ms,
            end_ms,
        )
        pages += window_pages
        complete = complete and bool(window_complete)
        total_rows += len(batch)
        for row in batch:
            status = _status(row)
            if status:
                statuses[status] += 1
            scheme = _explicit_scheme(row)
            if scheme in NON_FBO_SCHEMES:
                ignored_non_fbo += 1
                continue
            kept_rows += 1
            if scheme == "FBO":
                explicit_fbo += 1
            else:
                unknown_scheme += 1
            for path in _reason_paths(row):
                reason_fields[path] += 1
            categories = _reason_categories(row)
            if not categories:
                continue
            sku = _identifier(row, ("skuid", "sku"))
            product = _identifier(row, ("productid", "product"))
            if scheme == "FBO":
                for category in categories:
                    categories_fbo[category] += 1
                if sku:
                    matched_skus_fbo.add(sku)
                if product:
                    matched_products_fbo.add(product)
            else:
                for category in categories:
                    categories_unknown[category] += 1
                if sku:
                    matched_skus_unknown.add(sku)
                if product:
                    matched_products_unknown.add(product)

    return {
        "policy_version": POLICY_VERSION,
        "shop_id": normalized_shop,
        "lookback_days": days,
        "windows": sum(1 for _ in _window_bounds(now=scan_now, lookback_days=days)),
        "pages": pages,
        "complete": complete,
        "read_only": True,
        "fbs_dbs_order_requests": 0,
        "total_rows": total_rows,
        "kept_rows": kept_rows,
        "explicit_fbo_rows": explicit_fbo,
        "unknown_scheme_rows": unknown_scheme,
        "ignored_non_fbo_rows": ignored_non_fbo,
        "status_counts": dict(statuses),
        "reason_field_paths": [path for path, _ in reason_fields.most_common(MAX_FIELD_PATHS)],
        "matched_reason_counts_fbo": dict(categories_fbo),
        "matched_reason_counts_unknown": dict(categories_unknown),
        "matched_sku_count_fbo": len(matched_skus_fbo),
        "matched_sku_count_unknown": len(matched_skus_unknown),
        "matched_product_count_fbo": len(matched_products_fbo),
        "matched_product_count_unknown": len(matched_products_unknown),
        "confirmed_losses": 0,
        "client_state_changed": False,
    }


def _html(value: Any, *, limit: int = 320) -> str:
    return escape(_text(value, limit=limit))


def _counts(value: Any) -> str:
    if not isinstance(value, Mapping) or not value:
        return "none"
    return ", ".join(
        f"{_html(key, limit=100)}={int(count or 0)}"
        for key, count in value.items()
    )


def render_fbo_cancel_reason_probe(result: Mapping[str, Any]) -> str:
    reason_paths = result.get("reason_field_paths")
    paths = reason_paths if isinstance(reason_paths, list) else []
    fbo_matches = result.get("matched_reason_counts_fbo")
    unknown_matches = result.get("matched_reason_counts_unknown")
    explicit_fbo = int(result.get("explicit_fbo_rows") or 0)
    unknown = int(result.get("unknown_scheme_rows") or 0)
    matched_fbo = sum(int(v or 0) for v in fbo_matches.values()) if isinstance(fbo_matches, Mapping) else 0
    matched_unknown = sum(int(v or 0) for v in unknown_matches.values()) if isinstance(unknown_matches, Mapping) else 0

    if matched_fbo > 0:
        conclusion = (
            "✅ Найдены явно FBO-строки с причинами отсутствия/недостачи. Это сильный "
            "источник-кандидат; они ещё не объявлены потерями до SKU-сверки."
        )
    elif matched_unknown > 0:
        conclusion = (
            "⚠️ Причины отсутствия/недостачи найдены, но схема в этих finance-строках "
            "не доказана как FBO. Использовать их как потери пока нельзя."
        )
    elif paths:
        conclusion = (
            "ℹ️ Поля причины отмены есть, но целевые причины отсутствия товара в "
            "проверенном периоде не найдены."
        )
    else:
        conclusion = (
            "❌ В finance-history не найдено поля причины отмены. Нужно искать другой "
            "manager-only источник, не FBS/DBS order detail."
        )

    return "\n".join(
        [
            "🧭 <b>R105 · FBO cancellation reason probe</b>",
            "",
            f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
            f"• Период: <b>{int(result.get('lookback_days') or 0)} дней</b> · окон: <b>{int(result.get('windows') or 0)}</b> · страниц: <b>{int(result.get('pages') or 0)}</b>",
            f"• Полнота пагинации: {'✅ да' if result.get('complete') else '❌ нет'}",
            "• Режим: <b>только чтение</b> · FBS/DBS order API: <b>0 запросов</b>",
            "",
            "<b>Finance cancellation scope:</b>",
            f"• Получено строк: <b>{int(result.get('total_rows') or 0)}</b>",
            f"• Явно FBO: <b>{explicit_fbo}</b>",
            f"• Схема не указана: <b>{unknown}</b>",
            f"• Явно FBS/DBS отброшено: <b>{int(result.get('ignored_non_fbo_rows') or 0)}</b>",
            f"• Status: <code>{_counts(result.get('status_counts'))}</code>",
            "",
            "<b>Поля причины:</b>",
            f"• Paths: <code>{_html(', '.join(paths[:20]) or 'none', limit=1300)}</code>",
            "",
            "<b>Причины отсутствия товара:</b>",
            f"• Явно FBO: <code>{_counts(fbo_matches)}</code>",
            f"• Схема не доказана: <code>{_counts(unknown_matches)}</code>",
            f"• SKU с совпадением: FBO=<b>{int(result.get('matched_sku_count_fbo') or 0)}</b> · unknown=<b>{int(result.get('matched_sku_count_unknown') or 0)}</b>",
            "",
            conclusion,
            "",
            "ℹ️ R105 ничего не добавляет в реестр потерь и не отправляет клиентские уведомления.",
        ]
    )


__all__ = [
    "POLICY_VERSION",
    "probe_fbo_cancel_reasons",
    "render_fbo_cancel_reason_probe",
]
