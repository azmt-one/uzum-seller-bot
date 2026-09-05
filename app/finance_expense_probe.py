from __future__ import annotations

"""R106 read-only manager finance-expense probe."""

from collections import Counter
from collections.abc import Mapping
from datetime import datetime, timedelta, timezone
from html import escape
from typing import Any
from urllib.parse import urlencode

POLICY_VERSION = 106
EXPENSE_PATH = "/seller/finance/expenses"
NON_FBO_SCHEMES = {"FBS", "DBS"}
WINDOW_DAYS = 30
PAGE_SIZE = 1000


def _rows(payload: Any) -> list[dict[str, Any]]:
    current = payload
    for _ in range(6):
        if isinstance(current, list):
            return [dict(row) for row in current if isinstance(row, Mapping)]
        if not isinstance(current, Mapping):
            return []
        for key in ("payload", "data", "payments", "expenses", "content", "items"):
            if current.get(key) is not None:
                current = current[key]
                break
        else:
            return []
    return []


def _scheme(row: Mapping[str, Any]) -> str:
    for key in ("scheme", "orderScheme", "deliveryScheme"):
        value = str(row.get(key) or "").upper()
        if value in {"FBO", "FBS", "DBS"}:
            return value
    return ""


def _category(row: Mapping[str, Any]) -> set[str]:
    text = " ".join(
        str(row.get(key) or "")
        for key in ("name", "source", "code", "type")
    ).casefold()
    result: set[str] = set()
    if any(x in text for x in ("недостач", "потер", "missing", "shortage", "lost", "loss")):
        result.add("LOSS_SHORTAGE")
    if any(x in text for x in ("компенсац", "возмещ", "compensat", "reimburse")):
        result.add("COMPENSATION")
    if any(x in text for x in ("списан", "writeoff", "write_off")):
        result.add("WRITEOFF")
    if any(x in text for x in ("брак", "повреж", "дефект", "damage", "defect")):
        result.add("DAMAGE_DEFECT")
    return result


async def probe_finance_expenses(cabinet: Any, shop_id: int, *, lookback_days: int = 365) -> dict[str, Any]:
    now = datetime.now(timezone.utc)
    start_limit = now - timedelta(days=max(1, min(1095, int(lookback_days))))
    end = now
    total = explicit_fbo = unknown = ignored = pages = 0
    complete = True
    categories_fbo: Counter[str] = Counter()
    categories_unknown: Counter[str] = Counter()
    enums: dict[str, set[str]] = {"source": set(), "code": set(), "type": set(), "status": set()}
    windows = 0

    while end > start_limit:
        start = max(start_limit, end - timedelta(days=WINDOW_DAYS))
        windows += 1
        for page in range(3):
            query = urlencode({
                "page": page,
                "size": PAGE_SIZE,
                "shopIds": int(shop_id),
                "dateFrom": int(start.timestamp() * 1000),
                "dateTo": int(end.timestamp() * 1000),
            })
            payload = await cabinet.request("GET", f"{EXPENSE_PATH}?{query}", audit_shop_id=int(shop_id), accept_language="ru")
            batch = _rows(payload)
            pages += 1
            total += len(batch)
            for row in batch:
                scheme = _scheme(row)
                if scheme in NON_FBO_SCHEMES:
                    ignored += 1
                    continue
                if scheme == "FBO":
                    explicit_fbo += 1
                    target = categories_fbo
                else:
                    unknown += 1
                    target = categories_unknown
                for cat in _category(row):
                    target[cat] += 1
                for key, values in enums.items():
                    value = str(row.get(key) or "").strip()
                    if value and len(value) <= 80 and value.replace("_", "").replace("-", "").replace(".", "").isalnum():
                        values.add(value)
            if len(batch) < PAGE_SIZE:
                break
        else:
            complete = False
        end = start

    return {
        "policy_version": POLICY_VERSION,
        "shop_id": int(shop_id),
        "lookback_days": int(lookback_days),
        "windows": windows,
        "pages": pages,
        "complete": complete,
        "total_rows": total,
        "explicit_fbo_rows": explicit_fbo,
        "unknown_scheme_rows": unknown,
        "ignored_non_fbo_rows": ignored,
        "category_counts_fbo": dict(categories_fbo),
        "category_counts_unknown": dict(categories_unknown),
        "enum_values": {k: sorted(v)[:24] for k, v in enums.items() if v},
        "fbs_dbs_order_requests": 0,
        "confirmed_losses": 0,
        "client_state_changed": False,
    }


def render_finance_expenses(result: Mapping[str, Any]) -> str:
    def counts(value: Any) -> str:
        if not isinstance(value, Mapping) or not value:
            return "none"
        return ", ".join(f"{escape(str(k))}={int(v or 0)}" for k, v in value.items())

    enum_values = result.get("enum_values") if isinstance(result.get("enum_values"), Mapping) else {}
    lines = [
        "💳 <b>R106 · Finance expense loss probe</b>",
        "",
        f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
        f"• Период: <b>{int(result.get('lookback_days') or 0)} дней</b> · окон: <b>{int(result.get('windows') or 0)}</b> · страниц: <b>{int(result.get('pages') or 0)}</b>",
        f"• Полнота пагинации: {'✅ да' if result.get('complete') else '❌ нет'}",
        "• Режим: <b>только чтение</b> · FBS/DBS order API: <b>0 запросов</b>",
        "",
        f"• Получено строк: <b>{int(result.get('total_rows') or 0)}</b>",
        f"• Явно FBO: <b>{int(result.get('explicit_fbo_rows') or 0)}</b>",
        f"• Схема не указана: <b>{int(result.get('unknown_scheme_rows') or 0)}</b>",
        f"• Явно FBS/DBS отброшено: <b>{int(result.get('ignored_non_fbo_rows') or 0)}</b>",
        "",
        f"• Категории FBO: <code>{counts(result.get('category_counts_fbo'))}</code>",
        f"• Категории unknown: <code>{counts(result.get('category_counts_unknown'))}</code>",
    ]
    for key in ("source", "code", "type", "status"):
        values = enum_values.get(key) if isinstance(enum_values, Mapping) else None
        if isinstance(values, list) and values:
            lines.append(f"• {key}: <code>{escape(', '.join(str(v) for v in values))}</code>")
    lines.append("")
    if sum((result.get("category_counts_fbo") or {}).values()):
        lines.append("✅ Есть явно FBO события недостачи/компенсации; следующим шагом ищем связь с SKU.")
    elif sum((result.get("category_counts_unknown") or {}).values()):
        lines.append("⚠️ Есть события недостачи/компенсации, но FBO-схема не доказана.")
    elif int(result.get("total_rows") or 0):
        lines.append("ℹ️ История расходов есть, но явных loss/compensation категорий не найдено.")
    else:
        lines.append("❌ finance/expenses не дал исторических строк; источник закрываем.")
    lines.extend(["", "ℹ️ R106 не выводит name/externalId, не создаёт потери и не отправляет уведомления."])
    return "\n".join(lines)


__all__ = ["probe_finance_expenses", "render_finance_expenses"]
