from __future__ import annotations

"""Simple, localized PDF for period-over-period business dynamics."""

import math
from collections.abc import Mapping
from datetime import datetime, timedelta, timezone
from html import escape
from pathlib import Path
from threading import Lock
from typing import Any

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from app.business_dynamics import build_business_dynamics, compare_values

FONT_REGULAR = "BusinessDynamicsRegular"
FONT_BOLD = "BusinessDynamicsBold"
DARK = colors.HexColor("#33373D")
MID = colors.HexColor("#747A81")
LIGHT = colors.HexColor("#ECEEF1")
VERY_LIGHT = colors.HexColor("#F7F8F9")
TEXT = colors.HexColor("#24272B")
UZT = timezone(timedelta(hours=5))
_FONT_LOCK = Lock()
PAGE_MARGIN = 12 * mm
# SimpleDocTemplate's frame has six-point padding on both horizontal sides.
CONTENT_WIDTH = landscape(A4)[0] - 2 * PAGE_MARGIN - 12


def _t(lang: str, ru: str, uz: str) -> str:
    return uz if str(lang).lower().startswith("uz") else ru


def _finite(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if math.isfinite(number) else None


def _clean(value: Any, *, fallback: str = "—") -> str:
    return " ".join(str(value or "").split()) or fallback


def _money(value: Any, lang: str, *, signed: bool = False) -> str:
    number = _finite(value)
    if number is None:
        return "—"
    prefix = "+" if signed and number > 0.000001 else ""
    suffix = " so‘m" if str(lang).lower().startswith("uz") else " сум"
    return prefix + f"{round(number):,}".replace(",", " ") + suffix


def _percent(value: Any, *, signed: bool = False) -> str:
    number = _finite(value)
    if number is None:
        return "—"
    return f"{number:+.1f}%" if signed else f"{number:.1f}%"


def _share(value: Any, revenue: Any) -> float | None:
    amount = _finite(value)
    base = _finite(revenue)
    if amount is None or base is None:
        return None
    if abs(base) <= 0.000001:
        return 0.0 if abs(amount) <= 0.000001 else None
    return amount / base * 100.0


def _change(comparison: Mapping[str, Any], lang: str) -> str:
    state = str(comparison.get("state") or "unavailable")
    if state == "unavailable":
        return _t(lang, "Недоступно", "Mavjud emas")
    delta = _money(comparison.get("delta"), lang, signed=True)
    if state == "new":
        return _t(lang, f"Новое ({delta})", f"Yangi ({delta})")
    rate = _finite(comparison.get("rate"))
    rate_text = "—" if rate is None else _percent(rate * 100.0, signed=True)
    arrow = "↑" if state == "up" else "↓" if state == "down" else "→"
    return f"{arrow} {delta} ({rate_text})"


def _period_labels(period: str, lang: str) -> tuple[str, str]:
    if period == "today":
        return (
            _t(lang, "Сегодня", "Bugun"),
            _t(lang, "Вчера к этому времени", "Kecha shu vaqtgacha"),
        )
    if period == "7d":
        return (
            _t(lang, "Последние 7 дней", "Oxirgi 7 kun"),
            _t(lang, "Предыдущие 7 дней", "Oldingi 7 kun"),
        )
    return (
        _t(lang, "Последние 30 дней", "Oxirgi 30 kun"),
        _t(lang, "Предыдущие 30 дней", "Oldingi 30 kun"),
    )


def _register_fonts(regular_path: str | Path, bold_path: str | Path) -> None:
    with _FONT_LOCK:
        if FONT_REGULAR not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(FONT_REGULAR, str(regular_path)))
        if FONT_BOLD not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(FONT_BOLD, str(bold_path)))


def _paragraph(
    value: Any,
    style: ParagraphStyle,
    *,
    bold: bool = False,
) -> Paragraph:
    text = escape(_clean(value))
    return Paragraph(f"<b>{text}</b>" if bold else text, style)


def _table(
    rows: list[list[Any]],
    widths: list[float],
    *,
    total_row: bool = False,
) -> Table:
    for column_index, cell in enumerate(rows[0] if rows else []):
        if isinstance(cell, Paragraph):
            header_style = ParagraphStyle(
                f"DynamicsHeader{column_index}",
                parent=cell.style,
                textColor=colors.white,
            )
            rows[0][column_index] = Paragraph(cell.text, header_style)
    # Preserve column proportions while fitting the actual frame. In R128 the
    # shop table was 283 mm wide inside a ~269 mm frame and clipped on the right.
    scale = min(1.0, CONTENT_WIDTH / sum(widths))
    table = Table(rows, colWidths=[width * scale for width in widths], repeatRows=1, hAlign="LEFT")
    commands: list[tuple[Any, ...]] = [
        ("BACKGROUND", (0, 0), (-1, 0), DARK),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), FONT_BOLD),
        ("GRID", (0, 0), (-1, -1), 0.4, MID),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, VERY_LIGHT]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]
    if total_row and len(rows) > 1:
        commands.extend(
            [
                ("BACKGROUND", (0, -1), (-1, -1), LIGHT),
                ("FONTNAME", (0, -1), (-1, -1), FONT_BOLD),
            ]
        )
    table.setStyle(TableStyle(commands))
    return table


def _shop_snapshot(row: Mapping[str, Any] | None) -> dict[str, Any]:
    if not row:
        return {"shop_scope_complete": False}
    business = dict(row.get("business") or {})
    business["shop_scope_complete"] = not bool(row.get("error"))
    return business


def _alert_texts(dynamics: Mapping[str, Any], lang: str) -> list[str]:
    messages: list[str] = []
    for alert in dynamics.get("alerts") or []:
        kind = str(alert.get("kind") or "")
        value = _finite(alert.get("value"))
        if kind == "expenses_outpace_revenue" and value is not None:
            messages.append(
                _t(
                    lang,
                    f"Все затраты выросли на {value:.1f} п.п. быстрее оборота.",
                    f"Barcha xarajatlar aylanmadan {value:.1f} foiz punktga tezroq o‘sdi.",
                )
            )
        elif kind == "expense_share_up" and value is not None and not messages:
            messages.append(
                _t(
                    lang,
                    f"Доля всех затрат в GMV выросла на {value:.1f} п.п.",
                    f"Barcha xarajatlarning GMVdagi ulushi {value:.1f} foiz punktga oshdi.",
                )
            )
        elif kind == "negative_profit" and value is not None:
            messages.append(
                _t(
                    lang,
                    f"Чистый результат текущего периода отрицательный: {_money(value, lang)}.",
                    f"Joriy davr sof natijasi manfiy: {_money(value, lang)}.",
                )
            )
    return messages[:2]


def _incomplete_text(
    current: Mapping[str, Any],
    previous: Mapping[str, Any],
    lang: str,
) -> str:
    failed = int(current.get("failed_shops") or 0) + int(previous.get("failed_shops") or 0)
    missing = int(current.get("missing_count") or 0) + int(previous.get("missing_count") or 0)
    reasons: list[str] = []
    if failed:
        reasons.append(
            _t(lang, f"ошибка API: {failed} магазин/период", f"API xatosi: {failed} do‘kon/davr")
        )
    if missing:
        reasons.append(
            _t(lang, f"нет purchasePrice: {missing} SKU/период", f"purchasePrice yo‘q: {missing} SKU/davr")
        )
    if not reasons:
        reasons.append(
            _t(
                lang,
                "расходы Uzum или финансовые строки загружены не полностью",
                "Uzum xarajatlari yoki moliya qatori to‘liq emas",
            )
        )
    return "; ".join(reasons)


def build_business_dynamics_pdf(
    payload: Mapping[str, Any],
    output: str | Path,
    *,
    lang: str,
    regular_font_path: str | Path,
    bold_font_path: str | Path,
) -> Path:
    """Build a detailed PDF without changing any business calculations."""

    normalized_lang = "uz" if str(lang).lower().startswith("uz") else "ru"
    _register_fonts(regular_font_path, bold_font_path)
    target = Path(output)
    target.parent.mkdir(parents=True, exist_ok=True)

    doc = SimpleDocTemplate(
        str(target),
        pagesize=landscape(A4),
        leftMargin=PAGE_MARGIN,
        rightMargin=PAGE_MARGIN,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title=_t(normalized_lang, "Динамика бизнеса", "Biznes dinamikasi"),
        author="Seller.pro.uz",
    )
    title = ParagraphStyle(
        "DynamicsTitle",
        fontName=FONT_BOLD,
        fontSize=17,
        leading=21,
        textColor=TEXT,
        spaceAfter=2 * mm,
    )
    section = ParagraphStyle(
        "DynamicsSection",
        fontName=FONT_BOLD,
        fontSize=11.5,
        leading=14,
        textColor=TEXT,
        spaceBefore=3 * mm,
        spaceAfter=2 * mm,
    )
    body = ParagraphStyle(
        "DynamicsBody",
        fontName=FONT_REGULAR,
        fontSize=8.5,
        leading=11,
        textColor=TEXT,
        alignment=TA_LEFT,
    )
    small = ParagraphStyle(
        "DynamicsSmall",
        parent=body,
        fontSize=7.5,
        leading=9.5,
    )
    small_center = ParagraphStyle("DynamicsSmallCenter", parent=small, alignment=TA_CENTER)
    small_right = ParagraphStyle("DynamicsSmallRight", parent=small, alignment=TA_RIGHT)
    note = ParagraphStyle(
        "DynamicsNote",
        parent=body,
        fontSize=8,
        leading=10.5,
        backColor=LIGHT,
        borderColor=MID,
        borderWidth=0.4,
        borderPadding=6,
        spaceBefore=2 * mm,
        spaceAfter=2 * mm,
    )

    period = str(payload.get("period") or "30d")
    current_label, previous_label = _period_labels(period, normalized_lang)
    generated_at = datetime.fromtimestamp(
        float(payload.get("generated_at") or datetime.now(tz=UZT).timestamp()),
        tz=UZT,
    ).strftime("%d.%m.%Y %H:%M")
    current_raw = dict(payload.get("current_totals") or {})
    previous_raw = dict(payload.get("previous_totals") or {})
    dynamics = build_business_dynamics(current_raw, previous_raw)
    current_snapshot = dict(dynamics.get("current") or {})
    previous_snapshot = dict(dynamics.get("previous") or {})
    comparisons = dict(dynamics.get("comparisons") or {})

    story: list[Any] = [
        Paragraph(_t(normalized_lang, "Динамика бизнеса", "Biznes dinamikasi"), title),
        Paragraph(escape(f"{current_label} ↔ {previous_label}"), body),
        Paragraph(
            escape(
                _t(
                    normalized_lang,
                    f"Магазинов: {int(payload.get('shops_count') or 0)} · Сформировано: {generated_at}",
                    f"Do‘konlar: {int(payload.get('shops_count') or 0)} · Tayyorlandi: {generated_at}",
                )
            ),
            small,
        ),
        Paragraph(_t(normalized_lang, "Ключевые показатели", "Asosiy ko‘rsatkichlar"), section),
    ]

    summary_definitions = [
        ("revenue", _t(normalized_lang, "GMV (оборот)", "GMV (aylanma)"), None),
        ("marketplace_expenses", _t(normalized_lang, "Расходы Uzum", "Uzum xarajatlari"), "marketplace_expense_share"),
        ("total_expenses", _t(normalized_lang, "Все затраты", "Barcha xarajatlar"), "total_expense_share"),
        ("net_profit", _t(normalized_lang, "Чистая прибыль", "Sof foyda"), "net_margin"),
    ]
    summary_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Показатель", "Ko‘rsatkich"), small_center, bold=True),
            _paragraph(current_label, small_center, bold=True),
            _paragraph(previous_label, small_center, bold=True),
            _paragraph(_t(normalized_lang, "Изменение", "O‘zgarish"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Доля GMV", "GMV ulushi"), small_center, bold=True),
        ]
    ]
    for key, label, share_key in summary_definitions:
        comparison = dict(comparisons.get(key) or {})
        share_value = current_snapshot.get(share_key) if share_key else None
        summary_rows.append(
            [
                _paragraph(label, small, bold=True),
                _paragraph(_money(comparison.get("current"), normalized_lang), small_right),
                _paragraph(_money(comparison.get("previous"), normalized_lang), small_right),
                _paragraph(_change(comparison, normalized_lang), small_right),
                _paragraph(_percent(share_value), small_right),
            ]
        )
    story.append(_table(summary_rows, [71 * mm, 49 * mm, 49 * mm, 61 * mm, 43 * mm]))

    for alert_text in _alert_texts(dynamics, normalized_lang):
        story.append(Paragraph("<b>" + _t(normalized_lang, "Важно:", "Muhim:") + "</b> " + escape(alert_text), note))
    if not dynamics.get("comparison_complete"):
        warning = _t(
            normalized_lang,
            "Неполные данные не показаны как общий расход или прибыль: ",
            "To‘liq bo‘lmagan ma’lumot umumiy xarajat yoki foyda sifatida ko‘rsatilmagan: ",
        ) + _incomplete_text(current_raw, previous_raw, normalized_lang)
        story.append(Paragraph("<b>" + _t(normalized_lang, "Ограничение:", "Cheklov:") + "</b> " + escape(warning), note))

    story.append(Paragraph(_t(normalized_lang, "Детализация расходов", "Xarajatlar tarkibi"), section))
    expense_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Вид расхода", "Xarajat turi"), small_center, bold=True),
            _paragraph(current_label, small_center, bold=True),
            _paragraph(previous_label, small_center, bold=True),
            _paragraph(_t(normalized_lang, "Изменение", "O‘zgarish"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Доля GMV", "GMV ulushi"), small_center, bold=True),
        ]
    ]
    definitions = [
        ("calculation_commission", _t(normalized_lang, "Комиссия Uzum", "Uzum komissiyasi"), 1.0),
        ("calculation_logistics", _t(normalized_lang, "Логистика", "Logistika"), 1.0),
        ("other_payout_deductions", _t(normalized_lang, "Прочие удержания из выплаты", "To‘lovdan boshqa ushlanmalar"), 1.0),
        ("payout_adjustment", _t(normalized_lang, "Корректировка выплаты", "To‘lov tuzatishi"), -1.0),
        ("uzum_storage_expense", _t(normalized_lang, "Хранение Uzum", "Uzum saqlash"), 1.0),
        ("uzum_advertising_expense", _t(normalized_lang, "Продвижение Uzum", "Uzum targ‘iboti"), 1.0),
        ("uzum_penalty_expense", _t(normalized_lang, "Штрафы Uzum", "Uzum jarimalari"), 1.0),
        ("uzum_other_expense", _t(normalized_lang, "Прочие операции Uzum", "Uzum boshqa operatsiyalari"), 1.0),
        ("uzum_expense_refunds", _t(normalized_lang, "Возвраты расходов Uzum", "Uzum xarajat qaytarishlari"), -1.0),
        ("cost_total", _t(normalized_lang, "Себестоимость", "Tannarx"), 1.0),
        ("tax_expense", _t(normalized_lang, "Налог", "Soliq"), 1.0),
        ("advertising_expense", _t(normalized_lang, "Внешняя реклама", "Tashqi reklama"), 1.0),
        ("other_expense", _t(normalized_lang, "Прочие внешние расходы", "Boshqa tashqi xarajatlar"), 1.0),
    ]
    if current_snapshot.get("result_complete") and previous_snapshot.get("result_complete"):
        current_revenue = current_raw.get("revenue")
        for field, label, multiplier in definitions:
            current_value = _finite(current_raw.get(field))
            previous_value = _finite(previous_raw.get(field))
            if current_value is None or previous_value is None:
                continue
            current_value *= multiplier
            previous_value *= multiplier
            if abs(current_value) < 0.5 and abs(previous_value) < 0.5:
                continue
            expense_rows.append(
                [
                    _paragraph(label, small),
                    _paragraph(_money(current_value, normalized_lang), small_right),
                    _paragraph(_money(previous_value, normalized_lang), small_right),
                    _paragraph(_change(compare_values(current_value, previous_value), normalized_lang), small_right),
                    _paragraph(_percent(_share(current_value, current_revenue)), small_right),
                ]
            )
    if len(expense_rows) == 1:
        expense_rows.append(
            [
                _paragraph(_t(normalized_lang, "Детализация временно недоступна", "Tafsilotlar vaqtincha mavjud emas"), small),
                *[_paragraph("—", small_center) for _ in range(4)],
            ]
        )
    story.append(_table(expense_rows, [78 * mm, 46 * mm, 46 * mm, 60 * mm, 43 * mm]))
    story.extend(
        [
            Spacer(1, 2 * mm),
            Paragraph(
                _t(
                    normalized_lang,
                    "Комиссия и логистика не считаются повторно; отсутствующие данные не принимаются за 0.",
                    "Komissiya va logistika qayta hisoblanmaydi; yetishmagan ma’lumot 0 deb olinmaydi.",
                ),
                small,
            ),
            PageBreak(),
            Paragraph(_t(normalized_lang, "По магазинам", "Do‘konlar bo‘yicha"), title),
        ]
    )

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
    shop_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Магазин", "Do‘kon"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "GMV сейчас", "Hozirgi GMV"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "GMV ранее", "Oldingi GMV"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Изменение GMV", "GMV o‘zgarishi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Все затраты / GMV", "Barcha xarajat / GMV"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Чистая прибыль", "Sof foyda"), small_center, bold=True),
        ]
    ]
    for shop_id in sorted(set(current_rows) | set(previous_rows)):
        current_row = current_rows.get(shop_id)
        previous_row = previous_rows.get(shop_id)
        shop_dynamics = build_business_dynamics(
            _shop_snapshot(current_row),
            _shop_snapshot(previous_row),
        )
        shop_current = dict(shop_dynamics.get("current") or {})
        shop_revenue = dict((shop_dynamics.get("comparisons") or {}).get("revenue") or {})
        name = _clean(
            (current_row or {}).get("name") or (previous_row or {}).get("name"),
            fallback="",
        )
        shop_label = f"{name} · {shop_id}" if name else str(shop_id)
        expense = shop_current.get("total_expenses")
        expense_text = _money(expense, normalized_lang)
        expense_share = _percent(shop_current.get("total_expense_share"))
        if expense is not None:
            expense_text = f"{expense_text} / {expense_share}"
        shop_rows.append(
            [
                _paragraph(shop_label, small),
                _paragraph(_money(shop_revenue.get("current"), normalized_lang), small_right),
                _paragraph(_money(shop_revenue.get("previous"), normalized_lang), small_right),
                _paragraph(_change(shop_revenue, normalized_lang), small_right),
                _paragraph(expense_text, small_right),
                _paragraph(_money(shop_current.get("net_profit"), normalized_lang), small_right),
            ]
        )
    if len(shop_rows) == 1:
        shop_rows.append(
            [
                _paragraph(_t(normalized_lang, "Нет данных по магазинам", "Do‘konlar bo‘yicha ma’lumot yo‘q"), small),
                *[_paragraph("—", small_center) for _ in range(5)],
            ]
        )
    story.append(_table(shop_rows, [61 * mm, 42 * mm, 42 * mm, 54 * mm, 45 * mm, 39 * mm]))
    story.extend(
        [
            Spacer(1, 3 * mm),
            Paragraph(
                _t(
                    normalized_lang,
                    "Названия магазинов используются только для ориентира. Расчёт каждого магазина изолирован: ошибка одного магазина не подменяется нулём.",
                    "Do‘kon nomlari faqat yo‘nalish uchun. Har bir do‘kon alohida hisoblanadi: bitta do‘kon xatosi 0 bilan almashtirilmaydi.",
                ),
                small,
            ),
        ]
    )

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setStrokeColor(LIGHT)
        canvas.line(12 * mm, 10 * mm, landscape(A4)[0] - 12 * mm, 10 * mm)
        canvas.setFont(FONT_REGULAR, 7)
        canvas.setFillColor(MID)
        canvas.drawString(12 * mm, 6 * mm, "Seller.pro.uz")
        page_label = _t(normalized_lang, "Страница", "Sahifa")
        canvas.drawRightString(
            landscape(A4)[0] - 12 * mm,
            6 * mm,
            f"{page_label} {document.page}",
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return target


__all__ = ["build_business_dynamics_pdf"]
