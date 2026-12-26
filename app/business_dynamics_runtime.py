from __future__ import annotations

"""Telegram runtime for period-over-period business dynamics.

The report is intentionally loaded for one Telegram owner at a time.  Admins
pick a client explicitly, so opening the admin screen never fans out requests
across every connected Uzum account.
"""

import asyncio
import logging
import math
import time
from collections.abc import Mapping, MutableMapping
from datetime import datetime, timedelta, timezone
from html import escape
from typing import TYPE_CHECKING, Any

from aiogram import F
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import Command
from aiogram.types import (
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)

from app.business_dynamics import build_business_dynamics, compare_values

if TYPE_CHECKING:
    from aiogram.types import InaccessibleMessage
from app.business_dynamics_pdf import build_business_dynamics_pdf

LOGGER = logging.getLogger("business_dynamics")
UZT = timezone(timedelta(hours=5))
REPORT_CACHE_SECONDS = 10 * 60
REPORT_CACHE_MAX_ENTRIES = 200
CLIENT_PAGE_SIZE = 8
_REPORT_CACHE: dict[tuple[int, str], tuple[float, dict[str, Any]]] = {}
_REPORT_LOCKS: dict[tuple[int, str], tuple[Any, asyncio.Lock]] = {}
_REGISTERED_DISPATCHERS: set[int] = set()


class BusinessDynamicsUnavailable(RuntimeError):
    """Raised when there is no connected shop to report."""


def _finite(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if math.isfinite(number) else None


def _period_code(value: Any, *, default: str | None = "30d") -> str | None:
    normalized = str(value or "").strip().lower()
    aliases = {
        "today": "today",
        "1": "today",
        "1d": "today",
        "day": "today",
        "сегодня": "today",
        "bugun": "today",
        "7": "7d",
        "7d": "7d",
        "week": "7d",
        "неделя": "7d",
        "hafta": "7d",
        "30": "30d",
        "30d": "30d",
        "month": "30d",
        "месяц": "30d",
        "oy": "30d",
    }
    return aliases.get(normalized, default)


def _period_window(runtime: Mapping[str, Any], period: str) -> dict[str, Any]:
    period = _period_code(period) or "30d"
    days = 1 if period == "today" else 7 if period == "7d" else 30
    if period == "today":
        date_from, date_to = runtime["_today_range_ms"]()
    else:
        date_from, date_to = runtime["_days_range_ms"](days)
    shift_ms = days * 24 * 60 * 60 * 1000
    return {
        "period": period,
        "days": days,
        "date_from": int(date_from),
        "date_to": int(date_to),
        "previous_from": int(date_from) - shift_ms,
        "previous_to": int(date_to) - shift_ms,
    }


def _period_label(period: str, *, lang: str) -> tuple[str, str]:
    uz = str(lang).lower().startswith("uz")
    if period == "today":
        return (
            ("bugun", "kecha shu vaqtgacha")
            if uz
            else ("сегодня", "вчера к этому времени")
        )
    if period == "7d":
        return (
            ("oxirgi 7 kun", "oldingi 7 kun")
            if uz
            else ("последние 7 дней", "предыдущие 7 дней")
        )
    return (
        ("oxirgi 30 kun", "oldingi 30 kun")
        if uz
        else ("последние 30 дней", "предыдущие 30 дней")
    )


def _prune_runtime_cache() -> None:
    stale_before = time.monotonic() - REPORT_CACHE_SECONDS * 3
    for key, (saved_at, _) in list(_REPORT_CACHE.items()):
        if saved_at < stale_before:
            _REPORT_CACHE.pop(key, None)
            _REPORT_LOCKS.pop(key, None)
    overflow = len(_REPORT_CACHE) - REPORT_CACHE_MAX_ENTRIES
    if overflow > 0:
        oldest = sorted(_REPORT_CACHE, key=lambda key: _REPORT_CACHE[key][0])
        for key in oldest[:overflow]:
            _REPORT_CACHE.pop(key, None)
            _REPORT_LOCKS.pop(key, None)


def _report_lock(key: tuple[int, str]) -> asyncio.Lock:
    loop = asyncio.get_running_loop()
    stored = _REPORT_LOCKS.get(key)
    if stored is None or stored[0] is not loop:
        lock = asyncio.Lock()
        _REPORT_LOCKS[key] = (loop, lock)
        return lock
    return stored[1]


async def _load_report(
    runtime: Mapping[str, Any],
    target_id: int,
    period: str,
    *,
    force: bool,
) -> tuple[dict[str, Any], bool]:
    period = _period_code(period) or "30d"
    key = (int(target_id), period)
    now_mono = time.monotonic()
    cached_before = _REPORT_CACHE.get(key)
    if (
        not force
        and cached_before
        and now_mono - cached_before[0] < REPORT_CACHE_SECONDS
    ):
        return cached_before[1], True

    observed_saved_at = cached_before[0] if cached_before else None
    async with _report_lock(key):
        cached = _REPORT_CACHE.get(key)
        if cached and time.monotonic() - cached[0] < REPORT_CACHE_SECONDS:
            refreshed_while_waiting = (
                observed_saved_at is None or cached[0] != observed_saved_at
            )
            if not force or refreshed_while_waiting:
                return cached[1], True

        client = runtime["get_uzum_for_user"](int(target_id))
        if client is None:
            raise BusinessDynamicsUnavailable("uzum_connection_missing")
        window = _period_window(runtime, period)
        loader = runtime["_all_shops_business_stats"]
        current_totals, current_shops, current_count = await loader(
            int(target_id),
            client,
            window["date_from"],
            window["date_to"],
            days=window["days"],
            force_expenses=force,
        )
        if int(current_count) <= 0:
            raise BusinessDynamicsUnavailable("connected_shops_missing")
        previous_totals, previous_shops, previous_count = await loader(
            int(target_id),
            client,
            window["previous_from"],
            window["previous_to"],
            days=window["days"],
            force_expenses=force,
        )
        payload = {
            **window,
            "current_totals": current_totals,
            "previous_totals": previous_totals,
            "current_shops": current_shops,
            "previous_shops": previous_shops,
            "shops_count": max(int(current_count), int(previous_count)),
            "generated_at": time.time(),
        }
        _REPORT_CACHE[key] = (time.monotonic(), payload)
        _prune_runtime_cache()
        return payload, False


def _signed_money(value: Any, formatter: Any) -> str:
    number = _finite(value)
    if number is None:
        return "—"
    prefix = "+" if number > 0.000001 else ""
    return prefix + str(formatter(number))


def _percentage(value: Any) -> str:
    number = _finite(value)
    return "—" if number is None else f"{number:.1f}%"


def _change_text(comparison: Mapping[str, Any], formatter: Any, *, lang: str) -> str:
    state = str(comparison.get("state") or "unavailable")
    uz = str(lang).lower().startswith("uz")
    if state == "unavailable":
        return "taqqoslash mavjud emas" if uz else "сравнение недоступно"
    delta = _finite(comparison.get("delta"))
    if state == "new":
        return (
            f"yangi qiymat ({_signed_money(delta, formatter)})"
            if uz
            else f"новое значение ({_signed_money(delta, formatter)})"
        )
    rate = _finite(comparison.get("rate"))
    arrow = "↗" if state == "up" else "↘" if state == "down" else "→"
    rate_text = "—" if rate is None else f"{rate * 100:+.1f}%"
    return f"{arrow} {_signed_money(delta, formatter)} ({rate_text})"


def _metric_line(
    dynamics: Mapping[str, Any],
    key: str,
    label: str,
    icon: str,
    formatter: Any,
    *,
    lang: str,
    share_key: str | None = None,
) -> str:
    comparison = dict((dynamics.get("comparisons") or {}).get(key) or {})
    current = _finite(comparison.get("current"))
    previous = _finite(comparison.get("previous"))
    if current is None or previous is None:
        unavailable = "vaqtincha mavjud emas" if lang == "uz" else "временно недоступно"
        return f"{icon} {label}: <b>{unavailable}</b>"
    current_share = previous_share = ""
    if share_key:
        current_snapshot = dict(dynamics.get("current") or {})
        previous_snapshot = dict(dynamics.get("previous") or {})
        current_share = f" ({_percentage(current_snapshot.get(share_key))} GMV)"
        previous_share = f" ({_percentage(previous_snapshot.get(share_key))})"
    was = "oldin" if lang == "uz" else "было"
    return (
        f"{icon} {label}: <b>{formatter(current)}</b>{current_share}\n"
        f"   {was} {formatter(previous)}{previous_share} · "
        f"{_change_text(comparison, formatter, lang=lang)}"
    )


def _component_lines(
    payload: Mapping[str, Any],
    dynamics: Mapping[str, Any],
    formatter: Any,
    *,
    lang: str,
) -> list[str]:
    if not (
        (dynamics.get("current") or {}).get("result_complete")
        and (dynamics.get("previous") or {}).get("result_complete")
    ):
        return []
    uz = lang == "uz"
    current = dict(payload.get("current_totals") or {})
    previous = dict(payload.get("previous_totals") or {})
    revenue = _finite(current.get("revenue"))
    definitions = [
        ("calculation_commission", "Uzum komissiyasi" if uz else "Комиссия Uzum", 1.0),
        ("calculation_logistics", "Logistika" if uz else "Логистика", 1.0),
        ("other_payout_deductions", "To‘lovdan boshqa ushlanmalar" if uz else "Прочие удержания из выплаты", 1.0),
        ("payout_adjustment", "To‘lov tuzatishi" if uz else "Корректировка выплаты", -1.0),
        ("uzum_storage_expense", "Uzum saqlash" if uz else "Хранение Uzum", 1.0),
        ("uzum_advertising_expense", "Uzum targ‘iboti" if uz else "Продвижение Uzum", 1.0),
        ("uzum_penalty_expense", "Uzum jarimalari" if uz else "Штрафы Uzum", 1.0),
        ("uzum_other_expense", "Uzum boshqa operatsiyalari" if uz else "Прочие операции Uzum", 1.0),
        ("cost_total", "Tannarx" if uz else "Себестоимость", 1.0),
        ("tax_expense", "Soliq" if uz else "Налог", 1.0),
        ("advertising_expense", "Tashqi reklama" if uz else "Внешняя реклама", 1.0),
        ("other_expense", "Boshqa tashqi xarajatlar" if uz else "Прочие внешние расходы", 1.0),
    ]
    rows: list[str] = []
    for field, label, multiplier in definitions:
        current_value = _finite(current.get(field))
        previous_value = _finite(previous.get(field))
        if current_value is None or previous_value is None:
            continue
        current_value *= multiplier
        previous_value *= multiplier
        if abs(current_value) < 0.5 and abs(previous_value) < 0.5:
            continue
        comparison = compare_values(current_value, previous_value)
        share = (
            current_value / revenue * 100.0
            if revenue is not None and abs(revenue) > 0.000001
            else None
        )
        rows.append(
            f"• {label}: <b>{formatter(current_value)}</b> · "
            f"{_percentage(share)} GMV · "
            f"{_change_text(comparison, formatter, lang=lang)}"
        )
    return rows


def _shop_snapshot(row: Mapping[str, Any] | None) -> dict[str, Any]:
    if not row:
        return {"shop_scope_complete": False}
    business = dict(row.get("business") or {})
    business["shop_scope_complete"] = not bool(row.get("error"))
    return business


def _short(value: Any, limit: int = 34) -> str:
    text = " ".join(str(value or "").split())
    return text if len(text) <= limit else text[: max(1, limit - 1)] + "…"


def _shop_lines(
    payload: Mapping[str, Any],
    formatter: Any,
    *,
    lang: str,
) -> list[str]:
    current_rows = {
        int(row.get("shop_id") or 0): row
        for row in payload.get("current_shops") or []
        if int(row.get("shop_id") or 0) > 0
    }
    previous_rows = {
        int(row.get("shop_id") or 0): row
        for row in payload.get("previous_shops") or []
        if int(row.get("shop_id") or 0) > 0
    }
    lines: list[str] = []
    for shop_id in sorted(set(current_rows) | set(previous_rows))[:8]:
        current_row = current_rows.get(shop_id)
        previous_row = previous_rows.get(shop_id)
        name = _short(
            (current_row or {}).get("name") or (previous_row or {}).get("name"),
        )
        dynamics = build_business_dynamics(
            _shop_snapshot(current_row),
            _shop_snapshot(previous_row),
        )
        revenue = dict((dynamics.get("comparisons") or {}).get("revenue") or {})
        revenue_now = _finite(revenue.get("current"))
        if revenue_now is None:
            status = "ma’lumot mavjud emas" if lang == "uz" else "данные недоступны"
            lines.append(
                f"• <code>{shop_id}</code> {escape(name)}: <b>{status}</b>"
            )
            continue
        current_snapshot = dict(dynamics.get("current") or {})
        expense_now = _finite(current_snapshot.get("marketplace_expenses"))
        profit_now = _finite(current_snapshot.get("net_profit"))
        change = _change_text(revenue, formatter, lang=lang)
        title = f"{escape(name)} · " if name else ""
        if expense_now is None or profit_now is None:
            unavailable = "xarajat/foyda mavjud emas" if lang == "uz" else "расходы/прибыль недоступны"
            lines.append(
                f"• {title}<code>{shop_id}</code>: GMV <b>{formatter(revenue_now)}</b> · "
                f"{change}; {unavailable}"
            )
            continue
        expense_share = _percentage(current_snapshot.get("marketplace_expense_share"))
        lines.append(
            f"• {title}<code>{shop_id}</code>: GMV <b>{formatter(revenue_now)}</b> · "
            f"{change}; "
            f"xarajat <b>{formatter(expense_now)}</b> ({expense_share}) · "
            f"foyda <b>{formatter(profit_now)}</b>"
            if lang == "uz"
            else f"• {title}<code>{shop_id}</code>: GMV <b>{formatter(revenue_now)}</b> · "
            f"{change}; "
            f"расходы <b>{formatter(expense_now)}</b> ({expense_share}) · "
            f"прибыль <b>{formatter(profit_now)}</b>"
        )
    total = len(set(current_rows) | set(previous_rows))
    if total > 8:
        lines.append(
            f"• … yana {total - 8} ta do‘kon"
            if lang == "uz"
            else f"• … ещё магазинов: {total - 8}"
        )
    return lines


def _incomplete_reason(
    current: Mapping[str, Any],
    previous: Mapping[str, Any],
    *,
    lang: str,
) -> str:
    failed = int(current.get("failed_shops") or 0) + int(previous.get("failed_shops") or 0)
    missing = int(current.get("missing_count") or 0) + int(previous.get("missing_count") or 0)
    if lang == "uz":
        reasons = []
        if failed:
            reasons.append(f"API xatosi: {failed} do‘kon/davr")
        if missing:
            reasons.append(f"purchasePrice yo‘q: {missing} SKU/davr")
        if not reasons:
            reasons.append("Uzum xarajatlari yoki moliya qatori to‘liq emas")
        return "; ".join(reasons)
    reasons = []
    if failed:
        reasons.append(f"ошибка API: {failed} магазин/период")
    if missing:
        reasons.append(f"нет purchasePrice: {missing} SKU/период")
    if not reasons:
        reasons.append("расходы Uzum или финансовые строки загружены не полностью")
    return "; ".join(reasons)


def _alert_lines(dynamics: Mapping[str, Any], formatter: Any, *, lang: str) -> list[str]:
    lines: list[str] = []
    for alert in dynamics.get("alerts") or []:
        kind = str(alert.get("kind") or "")
        value = _finite(alert.get("value"))
        if kind == "expenses_outpace_revenue" and value is not None:
            lines.append(
                f"⚠️ Barcha xarajatlar aylanmadan <b>{value:.1f} foiz punktga</b> tezroq o‘sdi."
                if lang == "uz"
                else f"⚠️ Все затраты выросли на <b>{value:.1f} п.п.</b> быстрее оборота."
            )
        elif kind == "expense_share_up" and value is not None and not lines:
            lines.append(
                f"⚠️ Barcha xarajatlarning GMVdagi ulushi <b>{value:.1f} foiz punktga</b> oshdi."
                if lang == "uz"
                else f"⚠️ Доля всех затрат в GMV выросла на <b>{value:.1f} п.п.</b>."
            )
        elif kind == "negative_profit" and value is not None:
            lines.append(
                f"🔴 Joriy davr sof natijasi manfiy: <b>{formatter(value)}</b>."
                if lang == "uz"
                else f"🔴 Чистый результат текущего периода отрицательный: <b>{formatter(value)}</b>."
            )
    return lines[:2]


def _client_label(row: Mapping[str, Any] | None, telegram_id: int) -> str:
    row = row or {}
    username = str(row.get("username") or "").strip().lstrip("@")
    first_name = " ".join(str(row.get("first_name") or "").split())
    if username:
        return f"@{username}"
    return first_name or f"Telegram {int(telegram_id)}"


def _client_row(runtime: Mapping[str, Any], telegram_id: int) -> dict[str, Any]:
    try:
        with runtime["db"].connect() as connection:
            row = connection.execute(
                "SELECT telegram_id, username, first_name FROM users WHERE telegram_id = ?",
                (int(telegram_id),),
            ).fetchone()
    except Exception:
        LOGGER.exception("Business dynamics client label lookup failed user=%s", telegram_id)
        row = None
    return dict(row) if row else {"telegram_id": int(telegram_id)}


def _audit_admin_view(
    runtime: Mapping[str, Any],
    *,
    viewer_id: int,
    target_id: int,
    period: str,
) -> None:
    try:
        runtime["access_control"].audit(
            actor_id=viewer_id,
            action="analytics.client_business_dynamics.view",
            target_type="telegram_user",
            target_id=str(target_id),
            details={"period": str(period)},
        )
    except Exception:
        LOGGER.exception(
            "Business dynamics audit failed viewer=%s target=%s",
            viewer_id,
            target_id,
        )


async def _safe_edit(message: Any, text: str, **kwargs: Any) -> None:
    try:
        await message.edit_text(text, **kwargs)
    except TelegramBadRequest as error:
        if "message is not modified" not in str(error).lower():
            raise


def _format_report(
    runtime: Mapping[str, Any],
    payload: Mapping[str, Any],
    *,
    viewer_id: int,
    target_id: int,
    admin_view: bool,
    cache_hit: bool,
) -> str:
    lang = runtime["normalize_lang"](runtime["get_user_language"](int(viewer_id)))
    uz = lang == "uz"
    formatter = runtime["_format_money"]
    period = str(payload.get("period") or "30d")
    current_label, previous_label = _period_label(period, lang=lang)
    current = dict(payload.get("current_totals") or {})
    previous = dict(payload.get("previous_totals") or {})
    dynamics = build_business_dynamics(current, previous)
    generated_at = datetime.fromtimestamp(
        float(payload.get("generated_at") or time.time()),
        tz=UZT,
    ).strftime("%d.%m.%Y %H:%M")
    lines = [
        "📈 <b>Biznes dinamikasi</b>" if uz else "📈 <b>Динамика бизнеса</b>",
    ]
    if admin_view:
        row = _client_row(runtime, int(target_id))
        lines.append(
            f"👤 Telegram: <b>{escape(_client_label(row, target_id))}</b> · "
            f"<code>{int(target_id)}</code>"
        )
    lines.extend(
        [
            f"🗓 <b>{current_label}</b> ↔ {previous_label}",
            (
                f"🏪 Do‘konlar: <b>{int(payload.get('shops_count') or 0)}</b>"
                if uz
                else f"🏪 Магазинов: <b>{int(payload.get('shops_count') or 0)}</b>"
            ),
            "",
            "<b>Umumiy natija</b>" if uz else "<b>Общий результат</b>",
            _metric_line(
                dynamics,
                "revenue",
                "GMV (aylanma)" if uz else "GMV (оборот)",
                "💰",
                formatter,
                lang=lang,
            ),
            _metric_line(
                dynamics,
                "marketplace_expenses",
                "Uzum xarajatlari" if uz else "Расходы Uzum",
                "💸",
                formatter,
                lang=lang,
                share_key="marketplace_expense_share",
            ),
            _metric_line(
                dynamics,
                "total_expenses",
                "Barcha xarajatlar" if uz else "Все затраты",
                "🧾",
                formatter,
                lang=lang,
                share_key="total_expense_share",
            ),
            _metric_line(
                dynamics,
                "net_profit",
                "Sof foyda" if uz else "Чистая прибыль",
                "✅",
                formatter,
                lang=lang,
                share_key="net_margin",
            ),
        ]
    )
    lines.extend(["", *_alert_lines(dynamics, formatter, lang=lang)])
    if not dynamics.get("comparison_complete"):
        lines.append(
            "⚠️ To‘liq bo‘lmagan ma’lumotlar umumiy xarajat va foyda sifatida ko‘rsatilmaydi: "
            + _incomplete_reason(current, previous, lang=lang)
            + "."
            if uz
            else "⚠️ Неполные данные не показаны как общий расход или прибыль: "
            + _incomplete_reason(current, previous, lang=lang)
            + "."
        )

    components = _component_lines(payload, dynamics, formatter, lang=lang)
    if components:
        lines.extend(
            [
                "",
                "<b>Xarajatlar tarkibi</b>" if uz else "<b>Детализация затрат</b>",
                *components,
            ]
        )

    shops = _shop_lines(payload, formatter, lang=lang)
    if shops:
        lines.extend(
            [
                "",
                "<b>Do‘konlar bo‘yicha</b>" if uz else "<b>По магазинам</b>",
                *shops,
            ]
        )
    source = (
        "10 daqiqalik tayyor natija"
        if uz and cache_hit
        else "10-минутный готовый результат"
        if cache_hit
        else "Uzum’dan yangi hisob"
        if uz
        else "свежий расчёт из Uzum"
    )
    lines.extend(
        [
            "",
            f"🕒 {generated_at} · {source}",
            (
                "ℹ️ Komissiya va logistika qayta hisoblanmaydi; yetishmagan ma’lumot 0 deb olinmaydi."
                if uz
                else "ℹ️ Комиссия и логистика не считаются повторно; отсутствующие данные не принимаются за 0."
            ),
        ]
    )
    return "\n".join(line for line in lines if line is not None)


def _format_chat_summary(
    runtime: Mapping[str, Any],
    payload: Mapping[str, Any],
    *,
    viewer_id: int,
    target_id: int,
    admin_view: bool,
    cache_hit: bool,
) -> str:
    """Keep Telegram compact; the detailed comparison is delivered as PDF."""

    lang = runtime["normalize_lang"](runtime["get_user_language"](int(viewer_id)))
    uz = lang == "uz"
    formatter = runtime["_format_money"]
    period = str(payload.get("period") or "30d")
    current_label, previous_label = _period_label(period, lang=lang)
    current = dict(payload.get("current_totals") or {})
    previous = dict(payload.get("previous_totals") or {})
    dynamics = build_business_dynamics(current, previous)
    lines = [
        "📈 <b>Biznes dinamikasi</b>" if uz else "📈 <b>Динамика бизнеса</b>",
    ]
    if admin_view:
        row = _client_row(runtime, int(target_id))
        lines.append(
            f"👤 Telegram: <b>{escape(_client_label(row, target_id))}</b> · "
            f"<code>{int(target_id)}</code>"
        )
    lines.extend(
        [
            f"🗓 <b>{current_label}</b> ↔ {previous_label}",
            (
                f"🏪 Do‘konlar: <b>{int(payload.get('shops_count') or 0)}</b>"
                if uz
                else f"🏪 Магазинов: <b>{int(payload.get('shops_count') or 0)}</b>"
            ),
            "",
            _metric_line(
                dynamics,
                "revenue",
                "GMV (aylanma)" if uz else "GMV (оборот)",
                "💰",
                formatter,
                lang=lang,
            ),
            _metric_line(
                dynamics,
                "total_expenses",
                "Barcha xarajatlar" if uz else "Все затраты",
                "🧾",
                formatter,
                lang=lang,
                share_key="total_expense_share",
            ),
            _metric_line(
                dynamics,
                "net_profit",
                "Sof foyda" if uz else "Чистая прибыль",
                "✅",
                formatter,
                lang=lang,
                share_key="net_margin",
            ),
        ]
    )
    lines.extend(["", *_alert_lines(dynamics, formatter, lang=lang)])
    if not dynamics.get("comparison_complete"):
        lines.append(
            "⚠️ To‘liq bo‘lmagan ma’lumot 0 deb olinmadi."
            if uz
            else "⚠️ Неполные данные не заменены нулями."
        )
    lines.extend(
        [
            "",
            (
                "📄 Xarajatlar tarkibi va barcha do‘konlar — batafsil PDFda."
                if uz
                else "📄 Состав расходов и все магазины — в подробном PDF."
            ),
            (
                "🕒 10 daqiqalik tayyor natija"
                if uz
                else "🕒 Готовый результат из кеша (до 10 минут)"
            )
            if cache_hit
            else ("🕒 Uzum’dan yangi hisob" if uz else "🕒 Свежий расчёт из Uzum"),
        ]
    )
    return "\n".join(line for line in lines if line is not None)


async def _send_business_dynamics_pdf(
    runtime: Mapping[str, Any],
    message: Message | InaccessibleMessage,
    payload: Mapping[str, Any],
    *,
    viewer_id: int,
    target_id: int,
) -> None:
    lang = runtime["normalize_lang"](runtime["get_user_language"](int(viewer_id)))
    uz = lang == "uz"
    period = str(payload.get("period") or "30d")
    stamp = datetime.fromtimestamp(
        float(payload.get("generated_at") or time.time()),
        tz=UZT,
    ).strftime("%Y%m%d_%H%M")
    public_name = f"ZUMIQ_business_dynamics_{period}_{stamp}.pdf"
    with runtime["private_artifact_workspace"](
        telegram_id=int(viewer_id),
        shop_id=int(target_id),
        purpose="business_dynamics",
    ) as workspace:
        output = runtime["artifact_path"](workspace, public_name)
        regular_font, bold_font = runtime["_fbo_pdf_font_paths"]()
        await asyncio.to_thread(
            build_business_dynamics_pdf,
            payload,
            output,
            lang=lang,
            regular_font_path=regular_font,
            bold_font_path=bold_font,
        )
        runtime["validate_pdf_file"](output)
        runtime["enforce_private_file"](output)
        await message.answer_document(
            FSInputFile(str(output), filename=public_name),
            caption=(
                "📄 <b>Biznes dinamikasi batafsil</b>\n"
                "Taqqoslash, xarajatlar tarkibi va barcha do‘konlar."
                if uz
                else "📄 <b>Подробная динамика бизнеса</b>\n"
                "Сравнение, состав расходов и все магазины."
            ),
        )


def _report_markup(
    period: str,
    *,
    lang: str,
    target_id: int | None = None,
) -> InlineKeyboardMarkup:
    uz = lang == "uz"
    callbacks = (
        {
            "today": f"bdc:{target_id}:today",
            "7d": f"bdc:{target_id}:7d",
            "30d": f"bdc:{target_id}:30d",
            "refresh": f"bdcr:{target_id}:{period}",
        }
        if target_id is not None
        else {
            "today": "bdyn:today",
            "7d": "bdyn:7d",
            "30d": "bdyn:30d",
            "refresh": f"bdynr:{period}",
        }
    )
    labels = {
        "today": "Bugun" if uz else "Сегодня",
        "7d": "7 kun" if uz else "7 дней",
        "30d": "30 kun" if uz else "30 дней",
    }
    rows = [
        [
            InlineKeyboardButton(
                text=("✓ " if period == code else "") + labels[code],
                callback_data=callbacks[code],
            )
            for code in ("today", "7d", "30d")
        ],
        [
            InlineKeyboardButton(
                text="🔄 Yangilash" if uz else "🔄 Обновить",
                callback_data=callbacks["refresh"],
            )
        ],
    ]
    if target_id is not None:
        rows.append(
            [
                InlineKeyboardButton(
                    text="⬅️ Mijozlar" if uz else "⬅️ Клиенты",
                    callback_data="bdcl:0",
                )
            ]
        )
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _connected_clients(runtime: Mapping[str, Any]) -> list[dict[str, Any]]:
    with runtime["db"].connect() as connection:
        rows = connection.execute(
            """
            SELECT u.telegram_id, u.username, u.first_name,
                   COUNT(s.shop_id) AS shops_count
            FROM users u
            LEFT JOIN shops s ON s.telegram_id = u.telegram_id
            WHERE TRIM(COALESCE(u.uzum_token_encrypted, '')) <> ''
            GROUP BY u.telegram_id, u.username, u.first_name
            ORDER BY LOWER(COALESCE(NULLIF(u.username, ''), NULLIF(u.first_name, ''), 'zzzz')),
                     u.telegram_id
            """
        ).fetchall()
    return [dict(row) for row in rows]


def _clients_markup(
    rows: list[dict[str, Any]],
    page: int,
    *,
    lang: str,
) -> InlineKeyboardMarkup:
    total_pages = max(1, (len(rows) + CLIENT_PAGE_SIZE - 1) // CLIENT_PAGE_SIZE)
    page = max(0, min(int(page), total_pages - 1))
    start = page * CLIENT_PAGE_SIZE
    buttons: list[list[InlineKeyboardButton]] = []
    for row in rows[start : start + CLIENT_PAGE_SIZE]:
        telegram_id = int(row.get("telegram_id") or 0)
        label = _short(_client_label(row, telegram_id), 24)
        shops = int(row.get("shops_count") or 0)
        suffix = f"{shops} do‘kon" if lang == "uz" else f"{shops} маг."
        buttons.append(
            [
                InlineKeyboardButton(
                    text=f"{label} · {telegram_id} · {suffix}",
                    callback_data=f"bdc:{telegram_id}:30d",
                )
            ]
        )
    navigation: list[InlineKeyboardButton] = []
    if page > 0:
        navigation.append(
            InlineKeyboardButton(
                text="⬅️",
                callback_data=f"bdcl:{page - 1}",
            )
        )
    navigation.append(
        InlineKeyboardButton(text=f"{page + 1}/{total_pages}", callback_data="bdnoop")
    )
    if page + 1 < total_pages:
        navigation.append(
            InlineKeyboardButton(
                text="➡️",
                callback_data=f"bdcl:{page + 1}",
            )
        )
    buttons.append(navigation)
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def _clients_text(rows: list[dict[str, Any]], *, lang: str) -> str:
    if not rows:
        return (
            "📈 <b>Mijozlar tahlili</b>\n\nUzum ulangan Telegram mijozlari topilmadi."
            if lang == "uz"
            else "📈 <b>Аналитика клиентов</b>\n\nНет Telegram-клиентов с подключённым Uzum."
        )
    return (
        "📈 <b>Mijozlar tahlili</b>\n\n"
        f"Uzum ulangan mijozlar: <b>{len(rows)}</b>. Telegram mijozini tanlang.\n"
        "Hisobot faqat tanlangan mijoz uchun yuklanadi."
        if lang == "uz"
        else "📈 <b>Аналитика клиентов</b>\n\n"
        f"Клиентов с Uzum: <b>{len(rows)}</b>. Выберите Telegram-клиента.\n"
        "Данные загрузятся только для выбранного клиента."
    )


async def _render_message_report(
    runtime: Mapping[str, Any],
    message: Message,
    *,
    viewer_id: int,
    target_id: int,
    period: str,
    admin_view: bool,
    force: bool,
) -> None:
    lang = runtime["normalize_lang"](runtime["get_user_language"](viewer_id))
    if runtime["get_uzum_for_user"](target_id) is None:
        await runtime["answer_message"](
            message,
            "Avval Uzum’ni ulang." if lang == "uz" else "Сначала подключите Uzum.",
            reply_markup=(
                runtime["admin_menu_for_user"](viewer_id)
                if admin_view
                else runtime["report_menu_for_user"](viewer_id)
            ),
        )
        return
    wait_message = await runtime["answer_message"](
        message,
        (
            "⌛ Ikki davr bo‘yicha savdo va xarajatlar hisoblanmoqda. Birinchi hisob biroz vaqt olishi mumkin..."
            if lang == "uz"
            else "⌛ Считаю продажи и расходы за два периода. Первый расчёт может занять некоторое время..."
        ),
    )
    try:
        payload, cache_hit = await _load_report(
            runtime,
            target_id,
            period,
            force=force,
        )
        pdf_sent = True
        try:
            await _send_business_dynamics_pdf(
                runtime,
                message,
                payload,
                viewer_id=viewer_id,
                target_id=target_id,
            )
        except Exception:
            pdf_sent = False
            LOGGER.exception(
                "Business dynamics PDF failed viewer=%s target=%s period=%s",
                viewer_id,
                target_id,
                period,
            )
        text = (
            _format_chat_summary(
                runtime,
                payload,
                viewer_id=viewer_id,
                target_id=target_id,
                admin_view=admin_view,
                cache_hit=cache_hit,
            )
            if pdf_sent
            else _format_report(
                runtime,
                payload,
                viewer_id=viewer_id,
                target_id=target_id,
                admin_view=admin_view,
                cache_hit=cache_hit,
            )
        )
        await _safe_edit(
            wait_message,
            text,
            reply_markup=_report_markup(
                str(payload.get("period") or period),
                lang=lang,
                target_id=target_id if admin_view else None,
            ),
        )
        runtime["track_product_event"](
            viewer_id,
            "business_dynamics.opened",
            properties={
                "period": str(payload.get("period") or period),
                "admin_view": bool(admin_view),
                "cache_hit": bool(cache_hit),
                "pdf_sent": bool(pdf_sent),
            },
            first_value=True,
        )
        if admin_view:
            _audit_admin_view(
                runtime,
                viewer_id=viewer_id,
                target_id=target_id,
                period=str(payload.get("period") or period),
            )
    except BusinessDynamicsUnavailable:
        await _safe_edit(
            wait_message,
            "Ulangan do‘konlar topilmadi." if lang == "uz" else "Подключённые магазины не найдены."
        )
    except Exception:
        LOGGER.exception(
            "Business dynamics failed viewer=%s target=%s period=%s",
            viewer_id,
            target_id,
            period,
        )
        await _safe_edit(
            wait_message,
            "⚠️ Ma’lumotlarni yuklab bo‘lmadi. Keyinroq yangilang."
            if lang == "uz"
            else "⚠️ Не удалось загрузить данные. Обновите отчёт позже."
        )


async def _render_callback_report(
    runtime: Mapping[str, Any],
    callback: CallbackQuery,
    *,
    target_id: int,
    period: str,
    admin_view: bool,
    force: bool,
) -> None:
    if not callback.from_user or not callback.message:
        return
    viewer_id = int(callback.from_user.id)
    lang = runtime["normalize_lang"](runtime["get_user_language"](viewer_id))
    await callback.answer("Yangilanmoqda..." if lang == "uz" else "Обновляю...")
    await _safe_edit(
        callback.message,
        "⌛ Ikki davr hisoblanmoqda..." if lang == "uz" else "⌛ Считаю два периода..."
    )
    try:
        payload, cache_hit = await _load_report(
            runtime,
            target_id,
            period,
            force=force,
        )
        pdf_sent = True
        try:
            await _send_business_dynamics_pdf(
                runtime,
                callback.message,
                payload,
                viewer_id=viewer_id,
                target_id=target_id,
            )
        except Exception:
            pdf_sent = False
            LOGGER.exception(
                "Business dynamics PDF callback failed viewer=%s target=%s period=%s",
                viewer_id,
                target_id,
                period,
            )
        await _safe_edit(
            callback.message,
            (
                _format_chat_summary(
                    runtime,
                    payload,
                    viewer_id=viewer_id,
                    target_id=target_id,
                    admin_view=admin_view,
                    cache_hit=cache_hit,
                )
                if pdf_sent
                else _format_report(
                    runtime,
                    payload,
                    viewer_id=viewer_id,
                    target_id=target_id,
                    admin_view=admin_view,
                    cache_hit=cache_hit,
                )
            ),
            reply_markup=_report_markup(
                str(payload.get("period") or period),
                lang=lang,
                target_id=target_id if admin_view else None,
            ),
        )
        if admin_view:
            _audit_admin_view(
                runtime,
                viewer_id=viewer_id,
                target_id=target_id,
                period=str(payload.get("period") or period),
            )
    except BusinessDynamicsUnavailable:
        await _safe_edit(
            callback.message,
            "Ulangan do‘konlar topilmadi." if lang == "uz" else "Подключённые магазины не найдены."
        )
    except Exception:
        LOGGER.exception(
            "Business dynamics callback failed viewer=%s target=%s period=%s",
            viewer_id,
            target_id,
            period,
        )
        await _safe_edit(
            callback.message,
            "⚠️ Ma’lumotlarni yuklab bo‘lmadi. Keyinroq yangilang."
            if lang == "uz"
            else "⚠️ Не удалось загрузить данные. Обновите отчёт позже."
        )


def register_business_dynamics_runtime(runtime: MutableMapping[str, Any]) -> None:
    """Register the client-facing business dynamics handlers."""

    dispatcher = runtime["dp"]
    identity = id(dispatcher)
    if identity in _REGISTERED_DISPATCHERS:
        return
    _REGISTERED_DISPATCHERS.add(identity)

    @dispatcher.message(Command("business_dynamics", "dynamics"))
    @dispatcher.message(F.text.in_({"📈 Динамика бизнеса", "📈 Biznes dinamikasi"}))
    async def business_dynamics_message(message: Message) -> None:
        viewer_id = runtime["upsert_from_message"](message)
        if not await runtime["require_active_subscription"](message, viewer_id):
            return
        await _render_message_report(
            runtime,
            message,
            viewer_id=viewer_id,
            target_id=viewer_id,
            period="30d",
            admin_view=False,
            force=False,
        )

    @dispatcher.callback_query(F.data.startswith("bdyn:"))
    async def business_dynamics_period(callback: CallbackQuery) -> None:
        if not callback.from_user:
            return
        viewer_id = int(callback.from_user.id)
        runtime["ensure_subscription"](viewer_id)
        if not runtime["has_active_subscription"](viewer_id):
            lang = runtime["normalize_lang"](runtime["get_user_language"](viewer_id))
            await callback.answer(
                "Obuna tugagan" if lang == "uz" else "Подписка закончилась",
                show_alert=True,
            )
            return
        period = _period_code(str(callback.data or "").split(":", 1)[-1])
        if period is None:
            await callback.answer()
            return
        await _render_callback_report(
            runtime,
            callback,
            target_id=viewer_id,
            period=period,
            admin_view=False,
            force=False,
        )

    @dispatcher.callback_query(F.data.startswith("bdynr:"))
    async def business_dynamics_refresh(callback: CallbackQuery) -> None:
        if not callback.from_user:
            return
        viewer_id = int(callback.from_user.id)
        runtime["ensure_subscription"](viewer_id)
        if not runtime["has_active_subscription"](viewer_id):
            lang = runtime["normalize_lang"](runtime["get_user_language"](viewer_id))
            await callback.answer(
                "Obuna tugagan" if lang == "uz" else "Подписка закончилась",
                show_alert=True,
            )
            return
        period = _period_code(str(callback.data or "").split(":", 1)[-1])
        if period is None:
            await callback.answer()
            return
        await _render_callback_report(
            runtime,
            callback,
            target_id=viewer_id,
            period=period,
            admin_view=False,
            force=True,
        )

    @dispatcher.callback_query(F.data == "bdnoop")
    async def business_dynamics_noop(callback: CallbackQuery) -> None:
        await callback.answer()


__all__ = [
    "BusinessDynamicsUnavailable",
    "register_business_dynamics_runtime",
]
