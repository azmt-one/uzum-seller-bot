from __future__ import annotations

"""Admin-only FBO-safe probe for shortage-like cancellation reasons.

Only manager finance history is read. /seller/fbs/* and /seller/dbs/* are never
called. Explicit FBS/DBS rows are discarded; unknown-scheme rows stay unproven.
No row is promoted to a confirmed loss.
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
MAX_DEPTH = 5
MAX_FIELD_PATHS = 32

_REASON_KEY_TOKENS = ("reason", "cancel", "cause", "причин", "отмен")
_SCHEME_KEYS = frozenset(
    {
        "scheme",
        "orderscheme",
        "deliveryscheme",
        "fulfillmentscheme",
        "fulfilmentscheme",
    }
)
_REASON_CATEGORIES: tuple[tuple[str, tuple[str, ...]], ...] = (
    (
        "Товара не оказалось в заказе",
        ("товара не оказалось в заказе", "товар не оказался в заказе"),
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
    return _text(value, limit=80).upper()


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


def _walk(value: Any, *, path: str = "", depth: int = 0):
    if depth > MAX_DEPTH:
        return
    if isinstance(value, Mapping):
        for raw_key, nested in value.items():
            key = _text(raw_key, limit=80)
            if not key:
                continue
            child = f"{path}.{key}" if path else key
            yield from _walk(nested, path=child, depth=depth + 1)
        return
    if isinstance(value, (list, tuple)):
        for nested in list(value)[:80]:
            yield from _walk(nested, path=path, depth=depth + 1)
        return
    if value is not None and path:
        yield path, value


def _leaf_key(path: str) -> str:
    return path.rsplit(".", 1)[-1].replace("_", "").casefold()


def _explicit_scheme(row: Mapping[str, Any]) -> str:
    for path, value in _walk(row):
        if _leaf_key(path) not in _SCHEME_KEYS:
            continue
        scheme = _enum(value)
        if scheme in {"FBO", "FBS", "DBS"}:
            return scheme
    return ""


def _is_reason_path(path: str) -> bool:
    key = path.rsplit(".", 1)[-1].casefold()
    return any(token in key for token in _REASON_KEY_TOKENS)


def _reason_paths(row: Mapping[str, Any]) -> set[str]:
    return {path[:180] for path, _ in _walk(row) if _is_reason_path(path)}


def _reason_categories(row: Mapping[str, Any]) -> set[str]:
    found: set[str] = set()
    for path, value in _walk(row):
        if not _is_reason_path(path):
            continue
        normalized = _text(value, limit=500).casefold()
        for label, needles in _REASON_CATEGORIES:
            if normalized and any(needle in normalized for needle in needles):
                found.add(label)
    return found


def _status(row: Mapping[str, Any]) -> str:
    for key in ("status", "orderStatus", "state"):
        value = _enum(row.get(key)) if key in row else ""
        if value:
            return value
    return ""


def _identifier(row: Mapping[str, Any], names: Sequence[str]) -> str:
    wanted = {name.replace("_", "").casefold() for name in names}
    for path, value in _walk(row):
        if _leaf_key(path) in wanted:
            text = _text(value, limit=100)
            if text:
                return text
    return ""


def _window_bounds(*, now: datetime, lookback_days: int):
    end = now
    limit = now - timedelta(days=int(lookback_days))
    while end > limit:
        start = max(limit, end - timedelta(days=WINDOW_DAYS))
        yield int(start.timestamp() * 1000), int(end.timestamp() * 1000)
        end = start


async def _load_window(cabinet: Any, shop_id: int, start_ms: int, end_ms: int):
    collected: list[dict[str, Any]] = []
    pages = 0
    complete = True
    for page in range(MAX_PAGES_PER_WINDOW):
        params: list[tuple[str, Any]] = [
            ("page", page),
            ("size", PAGE_SIZE),
            ("shopIds", int(shop_id)),
            ("dateFrom", int(start_ms)),
            ("dateTo", int(end_ms)),
        ]
        params.extend(("statuses", status) for status in STATUSES)
        payload = await cabinet.request(
            "GET",
            f"{FINANCE_ORDERS_URL}?{urlencode(params, doseq=True)}",
            audit_shop_id=int(shop_id),
            accept_language="ru",
        )
        batch = _rows(payload)
        pages += 1
        collected.extend(batch)
        if len(batch) < PAGE_SIZE:
            break
    else:
        complete = False
    return collected, complete, pages


async def probe_fbo_cancel_reasons(
    cabinet: Any,
    shop_id: int,
    *,
    lookback_days: int = DEFAULT_LOOKBACK_DAYS,
    now: datetime | None = None,
) -> dict[str, Any]:
    shop = int(shop_id)
    if shop <= 0:
        raise ValueError("shop_id must be positive")
    days = max(1, min(MAX_LOOKBACK_DAYS, int(lookback_days)))
    scan_now = now or datetime.now(timezone.utc)
    if scan_now.tzinfo is None:
        scan_now = scan_now.replace(tzinfo=timezone.utc)

    totals = Counter()
    statuses: Counter[str] = Counter()
    reason_fields: Counter[str] = Counter()
    fbo_reasons: Counter[str] = Counter()
    unknown_reasons: Counter[str] = Counter()
    fbo_skus: set[str] = set()
    unknown_skus: set[str] = set()
    fbo_products: set[str] = set()
    unknown_products: set[str] = set()
    complete = True
    windows = list(_window_bounds(now=scan_now, lookback_days=days))

    for start_ms, end_ms in windows:
        batch, window_complete, page_count = await _load_window(
            cabinet, shop, start_ms, end_ms
        )
        complete = complete and window_complete
        totals["pages"] += page_count
        totals["rows"] += len(batch)
        for row in batch:
            status = _status(row)
            if status:
                statuses[status] += 1
            scheme = _explicit_scheme(row)
            if scheme in NON_FBO_SCHEMES:
                totals["ignored_non_fbo"] += 1
                continue
            if scheme == "FBO":
                totals["explicit_fbo"] += 1
            else:
                totals["unknown_scheme"] += 1
            for path in _reason_paths(row):
                reason_fields[path] += 1
            categories = _reason_categories(row)
            if not categories:
                continue
            sku = _identifier(row, ("skuId", "sku"))
            product = _identifier(row, ("productId", "product"))
            reason_counter = fbo_reasons if scheme == "FBO" else unknown_reasons
            for category in categories:
                reason_counter[category] += 1
            if scheme == "FBO":
                if sku:
                    fbo_skus.add(sku)
                if product:
                    fbo_products.add(product)
            else:
                if sku:
                    unknown_skus.add(sku)
                if product:
                    unknown_products.add(product)

    return {
        "policy_version": POLICY_VERSION,
        "shop_id": shop,
        "lookback_days": days,
        "windows": len(windows),
        "pages": totals["pages"],
        "complete": complete,
        "read_only": True,
        "fbs_dbs_order_requests": 0,
        "total_rows": totals["rows"],
        "explicit_fbo_rows": totals["explicit_fbo"],
        "unknown_scheme_rows": totals["unknown_scheme"],
        "ignored_non_fbo_rows": totals["ignored_non_fbo"],
        "status_counts": dict(statuses),
        "reason_field_paths": [p for p, _ in reason_fields.most_common(MAX_FIELD_PATHS)],
        "matched_reason_counts_fbo": dict(fbo_reasons),
        "matched_reason_counts_unknown": dict(unknown_reasons),
        "matched_sku_count_fbo": len(fbo_skus),
        "matched_sku_count_unknown": len(unknown_skus),
        "matched_product_count_fbo": len(fbo_products),
        "matched_product_count_unknown": len(unknown_products),
        "confirmed_losses": 0,
        "client_state_changed": False,
    }


def _html(value: Any, *, limit: int = 320) -> str:
    return escape(_text(value, limit=limit))


def _counts(value: Any) -> str:
    if not isinstance(value, Mapping) or not value:
        return "none"
    return ", ".join(
        f"{_html(key, limit=100)}={int(count or 0)}" for key, count in value.items()
    )


def render_fbo_cancel_reason_probe(result: Mapping[str, Any]) -> str:
    paths = result.get("reason_field_paths")
    paths = paths if isinstance(paths, list) else []
    fbo = result.get("matched_reason_counts_fbo")
    unknown = result.get("matched_reason_counts_unknown")
    fbo_count = sum(int(v or 0) for v in fbo.values()) if isinstance(fbo, Mapping) else 0
    unknown_count = (
        sum(int(v or 0) for v in unknown.values()) if isinstance(unknown, Mapping) else 0
    )
    if fbo_count:
        conclusion = (
            "✅ Найдены явно FBO-строки с причинами отсутствия/недостачи. Это сильный "
            "источник-кандидат; до SKU-сверки они не объявляются потерями."
        )
    elif unknown_count:
        conclusion = (
            "⚠️ Причины отсутствия/недостачи найдены, но схема этих строк не доказана "
            "как FBO. Использовать их как потери пока нельзя."
        )
    elif paths:
        conclusion = (
            "ℹ️ Поля причины отмены есть, но целевые причины отсутствия товара в "
            "проверенном периоде не найдены."
        )
    else:
        conclusion = (
            "❌ Finance-history не содержит доступного поля причины отмены. Ищем "
            "другой manager-only источник, не FBS/DBS order detail."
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
            f"• Явно FBO: <b>{int(result.get('explicit_fbo_rows') or 0)}</b>",
            f"• Схема не указана: <b>{int(result.get('unknown_scheme_rows') or 0)}</b>",
            f"• Явно FBS/DBS отброшено: <b>{int(result.get('ignored_non_fbo_rows') or 0)}</b>",
            f"• Status: <code>{_counts(result.get('status_counts'))}</code>",
            "",
            "<b>Поля причины:</b>",
            f"• Paths: <code>{_html(', '.join(paths[:20]) or 'none', limit=1300)}</code>",
            "",
            "<b>Причины отсутствия товара:</b>",
            f"• Явно FBO: <code>{_counts(fbo)}</code>",
            f"• Схема не доказана: <code>{_counts(unknown)}</code>",
            f"• SKU с совпадением: FBO=<b>{int(result.get('matched_sku_count_fbo') or 0)}</b> · unknown=<b>{int(result.get('matched_sku_count_unknown') or 0)}</b>",
            "",
            conclusion,
            "",
            "ℹ️ R105 ничего не добавляет в реестр потерь и не отправляет клиентские уведомления.",
        ]
    )


__all__ = ["POLICY_VERSION", "probe_fbo_cancel_reasons", "render_fbo_cancel_reason_probe"]
