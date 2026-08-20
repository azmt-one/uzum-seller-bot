from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path
from threading import Lock
from typing import Any, Iterable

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


FONT_REGULAR = "SellerPDFRegular"
FONT_BOLD = "SellerPDFBold"
DARK_GRAY = colors.HexColor("#5B6065")
LIGHT_GRAY = colors.HexColor("#E7E7E7")
MID_GRAY = colors.HexColor("#808080")
TEXT_GRAY = colors.HexColor("#4F4F4F")
_FONT_REGISTRATION_LOCK = Lock()


def _t(lang: str, ru: str, uz: str) -> str:
    return uz if str(lang).lower().startswith("uz") else ru


def _num(value: Any) -> float:
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _money(value: Any, lang: str) -> str:
    if value is None:
        return "—"
    suffix = " so‘m" if str(lang).lower().startswith("uz") else " сум"
    return f"{int(round(_num(value))):,}".replace(",", " ") + suffix


def _qty(value: Any) -> str:
    if value is None:
        return "—"
    number = _num(value)
    return (
        f"{number:.0f}"
        if abs(number - round(number)) < 0.001
        else f"{number:.1f}"
    )


def _clean(value: Any) -> str:
    return " ".join(str(value or "").split()) or "—"


def _register_fonts(regular_path: str | Path, bold_path: str | Path) -> None:
    with _FONT_REGISTRATION_LOCK:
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
    header_rows: int = 1,
    total_row: bool = False,
) -> Table:
    for row_index in range(min(header_rows, len(rows))):
        for column_index, cell in enumerate(rows[row_index]):
            if isinstance(cell, Paragraph):
                header_style = ParagraphStyle(
                    f"Header_{row_index}_{column_index}",
                    parent=cell.style,
                    textColor=colors.white,
                )
                rows[row_index][column_index] = Paragraph(cell.text, header_style)
    table = Table(rows, colWidths=widths, repeatRows=header_rows)
    commands: list[tuple[Any, ...]] = [
        ("BACKGROUND", (0, 0), (-1, header_rows - 1), DARK_GRAY),
        ("TEXTCOLOR", (0, 0), (-1, header_rows - 1), colors.white),
        ("FONTNAME", (0, 0), (-1, header_rows - 1), FONT_BOLD),
        ("GRID", (0, 0), (-1, -1), 0.45, MID_GRAY),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]
    if total_row:
        commands.extend(
            [
                ("BACKGROUND", (0, -1), (-1, -1), LIGHT_GRAY),
                ("FONTNAME", (0, -1), (-1, -1), FONT_BOLD),
            ]
        )
    table.setStyle(TableStyle(commands))
    return table


def _group_products(products: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[str, dict[str, Any]] = {}
    for item in products:
        title = _clean(item.get("title"))
        key = title.casefold()
        row = grouped.setdefault(
            key,
            {
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
                "revenue_complete": True,
                "payout": 0.0,
                "payout_complete": True,
                "profit": 0.0,
                "known_profit": False,
            },
        )
        row["qty"] += _num(item.get("qty"))
        if item.get("revenue") is None or not bool(
            item.get("revenue_complete", item.get("revenue") is not None)
        ):
            row["revenue_complete"] = False
        else:
            row["revenue"] += _num(item.get("revenue"))
        if item.get("payout") is None or not bool(
            item.get("payout_complete", True)
        ):
            row["payout_complete"] = False
        else:
            row["payout"] += _num(item.get("payout"))
        profit_value = (
            item.get("net_profit")
            if item.get("net_profit") is not None
            else item.get("profit")
        )
        if profit_value is not None:
            row["profit"] += _num(profit_value)
            row["known_profit"] = True
    values = list(grouped.values())
    for row in values:
        if not row.get("payout_complete"):
            row["payout"] = None
        if not row.get("revenue_complete"):
            row["revenue"] = None
    return sorted(
        values,
        key=lambda item: _num(item.get("revenue")),
        reverse=True,
    )


def _group_stock(stock: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[str, dict[str, Any]] = {}
    for item in stock:
        if item.get("loss_only"):
            continue
        title = _clean(item.get("title"))
        key = title.casefold()
        row = grouped.setdefault(
            key,
            {
                "title": title,
                "fbo": 0.0,
                "fbs": 0.0,
                "physical_total": 0.0,
                "total": 0.0,
                "unavailable_total": 0.0,
                "sold_7": 0.0,
                "_sold_7_complete": True,
                "days_left": None,
                "action_ru": "",
                "action_uz": "",
                "_availability_ru": set(),
                "_availability_uz": set(),
            },
        )
        row["fbo"] += _num(item.get("fbo"))
        row["fbs"] += _num(item.get("fbs"))
        row["physical_total"] += _num(
            item.get("physical_total")
            if item.get("physical_total") is not None
            else _num(item.get("fbo")) + _num(item.get("fbs"))
        )
        row["total"] += _num(item.get("total"))
        row["unavailable_total"] += _num(item.get("unavailable_total"))
        if item.get("sold_7") is None:
            row["_sold_7_complete"] = False
        else:
            row["sold_7"] += _num(item.get("sold_7"))
        days_left = item.get("days_left")
        if days_left is not None:
            current = row.get("days_left")
            row["days_left"] = (
                float(days_left)
                if current is None
                else min(float(current), float(days_left))
            )
        if not row["action_ru"]:
            row["action_ru"] = _clean(item.get("action_ru"))
            row["action_uz"] = _clean(item.get("action_uz"))
        availability_ru = _clean(item.get("availability_ru"))
        availability_uz = _clean(item.get("availability_uz"))
        if availability_ru:
            row["_availability_ru"].add(availability_ru)
        if availability_uz:
            row["_availability_uz"].add(availability_uz)

    result: list[dict[str, Any]] = []
    for row in grouped.values():
        if not row.pop("_sold_7_complete", True):
            row["sold_7"] = None
        ru_labels = row.pop("_availability_ru")
        uz_labels = row.pop("_availability_uz")
        row["availability_ru"] = (
            "Частично доступен"
            if len(ru_labels) > 1
            else next(iter(ru_labels), "Доступность не подтверждена")
        )
        row["availability_uz"] = (
            "Qisman sotuvda"
            if len(uz_labels) > 1
            else next(iter(uz_labels), "Sotuvga mavjudligi tasdiqlanmagan")
        )
        result.append(row)
    return sorted(
        result,
        key=lambda item: (_num(item.get("total")), str(item.get("title"))),
    )


def build_seller_pdf_report(
    payload: dict[str, Any],
    output: str | Path,
    *,
    lang: str = "ru",
    regular_font_path: str | Path,
    bold_font_path: str | Path,
) -> Path:
    """Render a plain, readable management report from normalized Uzum data."""

    _register_fonts(regular_font_path, bold_font_path)
    output_path = Path(output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    normalized_lang = "uz" if str(lang).lower().startswith("uz") else "ru"
    page_width, _ = landscape(A4)
    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title=_t(
            normalized_lang,
            "Seller.pro.uz — управленческий отчёт",
            "Seller.pro.uz — boshqaruv hisoboti",
        ),
        author="Seller.pro.uz",
    )

    body = ParagraphStyle(
        "Body",
        fontName=FONT_REGULAR,
        fontSize=8,
        leading=10,
        textColor=colors.black,
        alignment=TA_LEFT,
    )
    small = ParagraphStyle(
        "Small",
        parent=body,
        fontSize=7,
        leading=8.5,
    )
    small_center = ParagraphStyle(
        "SmallCenter",
        parent=small,
        alignment=TA_CENTER,
    )
    small_right = ParagraphStyle(
        "SmallRight",
        parent=small,
        alignment=TA_RIGHT,
    )
    title_style = ParagraphStyle(
        "Title",
        parent=body,
        fontName=FONT_BOLD,
        fontSize=16,
        leading=20,
        spaceAfter=2 * mm,
    )
    section_style = ParagraphStyle(
        "Section",
        parent=body,
        fontName=FONT_BOLD,
        fontSize=11,
        leading=14,
        spaceBefore=2 * mm,
        spaceAfter=2 * mm,
    )
    note_style = ParagraphStyle(
        "Note",
        parent=body,
        fontSize=7.5,
        leading=9.5,
        textColor=TEXT_GRAY,
    )

    stats = dict(payload.get("stats") or {})
    business = dict(payload.get("business_profit") or {})
    profit = dict(payload.get("profit") or {})
    generated_at = payload.get("generated_at")
    period_label = _clean(payload.get("period_label"))
    shop_id = payload.get("shop_id") or "—"
    complete = bool(business.get("complete"))
    result_label = _t(
        normalized_lang,
        "Чистая прибыль" if complete else "Результат по известным данным",
        "Sof foyda" if complete else "Ma’lum ma’lumotlar bo‘yicha natija",
    )
    coverage_text = (
        f"{_num(profit.get('coverage')) * 100:.1f}%"
        if bool(
            profit.get(
                "coverage_complete",
                profit.get("coverage") is not None,
            )
        )
        else "—"
    )

    story: list[Any] = [
        Paragraph(
            _t(
                normalized_lang,
                "Seller.pro.uz · Управленческий отчёт",
                "Seller.pro.uz · Boshqaruv hisoboti",
            ),
            title_style,
        ),
        Paragraph(
            _t(
                normalized_lang,
                f"Магазин: {escape(str(shop_id))} · Период: {escape(period_label)} · "
                f"Сформирован: {generated_at:%d.%m.%Y %H:%M}"
                if isinstance(generated_at, datetime)
                else f"Магазин: {escape(str(shop_id))} · Период: {escape(period_label)}",
                f"Do‘kon: {escape(str(shop_id))} · Davr: {escape(period_label)} · "
                f"Tuzilgan: {generated_at:%d.%m.%Y %H:%M}"
                if isinstance(generated_at, datetime)
                else f"Do‘kon: {escape(str(shop_id))} · Davr: {escape(period_label)}",
            ),
            note_style,
        ),
        Spacer(1, 4 * mm),
        Paragraph(
            _t(normalized_lang, "1. Главное", "1. Asosiy ko‘rsatkichlar"),
            section_style,
        ),
    ]

    summary_rows = [
        [
            _paragraph(_t(normalized_lang, "Показатель", "Ko‘rsatkich"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Значение", "Qiymat"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Что означает", "Nimani anglatadi"), small_center, bold=True),
        ],
        [
            _paragraph(_t(normalized_lang, "Заказы", "Buyurtmalar"), small),
            _paragraph(
                int(stats.get("orders") or 0)
                if bool(
                    stats.get(
                        "orders_complete",
                        stats.get("orders") is not None,
                    )
                )
                else "—",
                small_right,
            ),
            _paragraph(_t(normalized_lang, "За выбранный период", "Tanlangan davr uchun"), small),
        ],
        [
            _paragraph(_t(normalized_lang, "Продано", "Sotildi"), small),
            _paragraph(_qty(stats.get("units")), small_right),
            _paragraph(_t(normalized_lang, "Без отмен и возвратов", "Bekor va qaytarishsiz"), small),
        ],
        [
            _paragraph(_t(normalized_lang, "Выручка", "Tushum"), small),
            _paragraph(
                _money(stats.get("revenue"), normalized_lang)
                if bool(
                    stats.get(
                        "revenue_complete",
                        stats.get("revenue") is not None,
                    )
                )
                else "—",
                small_right,
            ),
            _paragraph(_t(normalized_lang, "До вычета расходов", "Xarajatlarni ayrishdan oldin"), small),
        ],
        [
            _paragraph(_t(normalized_lang, "К выплате", "To‘lovga"), small),
            _paragraph(
                _money(
                    stats.get("payout_total")
                    if stats.get("payout_complete", True)
                    else None,
                    normalized_lang,
                ),
                small_right,
            ),
            _paragraph(_t(normalized_lang, "После удержаний Uzum", "Uzum ushlanmalaridan keyin"), small),
        ],
        [
            _paragraph(result_label, small, bold=True),
            _paragraph(_money(business.get("net_profit"), normalized_lang), small_right, bold=True),
            _paragraph(
                _t(
                    normalized_lang,
                    f"Покрытие себестоимостью: {coverage_text}",
                    f"Tannarx qamrovi: {coverage_text}",
                ),
                small,
            ),
        ],
        [
            _paragraph(_t(normalized_lang, "Отмены / возвраты", "Bekor / qaytarish"), small),
            _paragraph(
                f"{int(stats.get('cancelled') or 0)} / {_qty(stats.get('returns'))}",
                small_right,
            ),
            _paragraph(
                _t(
                    normalized_lang,
                    "Кнопка «Отмены и возвраты» только открывает отчёт",
                    "«Bekor va qaytarish» tugmasi faqat hisobotni ochadi",
                ),
                small,
            ),
        ],
    ]
    story.append(_table(summary_rows, [52 * mm, 43 * mm, 166 * mm]))
    data_notes = set(payload.get("data_notes") or [])
    note_messages = {
        "finance_rows_truncated": _t(
            normalized_lang,
            "Finance достиг технического лимита строк; выбранный период может быть неполным.",
            "Finance texnik qatorlar limitiga yetdi; tanlangan davr to‘liq bo‘lmasligi mumkin.",
        ),
        "comparison_unavailable": _t(
            normalized_lang,
            "Не удалось загрузить предыдущий период для сравнения.",
            "Taqqoslash uchun oldingi davrni yuklab bo‘lmadi.",
        ),
        "sales_velocity_unavailable": _t(
            normalized_lang,
            "Не удалось проверить скорость продаж за 7 дней; прогноз остатка не рассчитан.",
            "7 kunlik savdo tezligini tekshirib bo‘lmadi; qoldiq prognozi hisoblanmadi.",
        ),
        "stock_unavailable": _t(
            normalized_lang,
            "Раздел остатков не загрузился из Uzum.",
            "Qoldiq bo‘limi Uzum’dan yuklanmadi.",
        ),
        "loss_data_unavailable": _t(
            normalized_lang,
            "Накопительные потери и брак не удалось проверить.",
            "Jamlangan yo‘qotish va brakni tekshirib bo‘lmadi.",
        ),
        "loss_filters_unavailable": _t(
            normalized_lang,
            "Часть фильтров потерь Uzum была недоступна; раздел может быть неполным.",
            "Uzum yo‘qotish filtrlarining bir qismi ishlamadi; bo‘lim to‘liq bo‘lmasligi mumkin.",
        ),
        "cost_data_stale": _t(
            normalized_lang,
            "Себестоимость не удалось обновить; результат не считается полной прибылью.",
            "Tannarxni yangilab bo‘lmadi; natija to‘liq foyda hisoblanmaydi.",
        ),
        "expenses_unavailable": _t(
            normalized_lang,
            "Расходы Uzum не загрузились; итоговая прибыль неполная.",
            "Uzum xarajatlari yuklanmadi; yakuniy foyda to‘liq emas.",
        ),
    }
    visible_notes = [
        note_messages[key]
        for key in (
            "finance_rows_truncated",
            "comparison_unavailable",
            "sales_velocity_unavailable",
            "stock_unavailable",
            "loss_data_unavailable",
            "loss_filters_unavailable",
            "cost_data_stale",
            "expenses_unavailable",
        )
        if key in data_notes
    ]
    if visible_notes:
        story.extend(
            [
                Spacer(1, 2 * mm),
                Paragraph(
                    "<b>"
                    + _t(
                        normalized_lang,
                        "Ограничения данных:",
                        "Ma’lumot cheklovlari:",
                    )
                    + "</b> "
                    + " ".join(visible_notes),
                    note_style,
                ),
            ]
        )
    story.extend(
        [
            Spacer(1, 3 * mm),
            Paragraph(
                _t(
                    normalized_lang,
                    "<b>Продажи</b> показывают оборот и выплату. "
                    "<b>Прибыль</b> показывает остаток после себестоимости, "
                    "налога и расходов. Поэтому эти ответы не должны совпадать.",
                    "<b>Savdo</b> aylanma va to‘lovni ko‘rsatadi. "
                    "<b>Foyda</b> tannarx, soliq va xarajatlardan keyingi "
                    "qoldiqni ko‘rsatadi. Shu sababli bu javoblar bir xil emas.",
                ),
                body,
            ),
            Spacer(1, 3 * mm),
            Paragraph(
                _t(
                    normalized_lang,
                    "2. Как рассчитана прибыль",
                    "2. Foyda qanday hisoblandi",
                ),
                section_style,
            ),
        ]
    )

    def negative_or_none(value: Any) -> float | None:
        return None if value is None else -_num(value)

    bridge_values = [
        (_t(normalized_lang, "Выручка расчёта", "Hisob tushumi"), business.get("calculation_revenue")),
        (_t(normalized_lang, "− Комиссия Uzum", "− Uzum komissiyasi"), negative_or_none(business.get("calculation_commission"))),
        (_t(normalized_lang, "− Логистика", "− Logistika"), negative_or_none(business.get("calculation_logistics"))),
        (_t(normalized_lang, "− Другие удержания", "− Boshqa ushlanmalar"), negative_or_none(business.get("other_payout_deductions"))),
        (_t(normalized_lang, "+ Корректировка выплаты", "+ To‘lov tuzatishi"), business.get("payout_adjustment")),
        (_t(normalized_lang, "= К выплате", "= To‘lovga"), business.get("calculation_payout")),
        (_t(normalized_lang, "− Себестоимость", "− Tannarx"), negative_or_none(business.get("cost_total"))),
        (_t(normalized_lang, "− Налог", "− Soliq"), negative_or_none(business.get("tax_expense"))),
        (_t(normalized_lang, "− Расходы Uzum", "− Uzum xarajatlari"), negative_or_none(business.get("uzum_expense_deductions"))),
        (_t(normalized_lang, "+ Возвраты расходов", "+ Xarajat qaytarishlari"), business.get("uzum_expense_refunds")),
        (_t(normalized_lang, "− Внешние расходы", "− Tashqi xarajatlar"), negative_or_none(business.get("external_expense_total"))),
        (f"= {result_label}", business.get("net_profit")),
    ]
    bridge_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Шаг", "Qadam"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Сумма", "Summa"), small_center, bold=True),
        ]
    ]
    for label, value in bridge_values:
        bridge_rows.append(
            [
                _paragraph(label, small),
                _paragraph(_money(value, normalized_lang), small_right),
            ]
        )
    story.append(_table(bridge_rows, [175 * mm, 86 * mm], total_row=True))
    if not complete:
        story.extend(
            [
                Spacer(1, 2 * mm),
                Paragraph(
                    _t(
                        normalized_lang,
                        "Итог не назван полной чистой прибылью: Uzum не передал "
                        "себестоимость всех товаров или временно не вернул расходы.",
                        "Natija to‘liq sof foyda deb nomlanmagan: Uzum barcha "
                        "tovarlar tannarxini yoki xarajatlarni qaytarmagan.",
                    ),
                    note_style,
                ),
            ]
        )

    story.append(PageBreak())
    story.append(
        Paragraph(
            _t(normalized_lang, "3. Товары и склад", "3. Tovarlar va ombor"),
            title_style,
        )
    )
    products = _group_products(payload.get("products") or [])
    product_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Название товара", "Tovar nomi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Продано", "Sotildi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Выручка", "Tushum"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "К выплате", "To‘lovga"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Прибыль товара", "Tovar foydasi"), small_center, bold=True),
        ]
    ]
    for item in products[:20]:
        product_rows.append(
            [
                _paragraph(item.get("title"), small),
                _paragraph(_qty(item.get("qty")), small_right),
                _paragraph(_money(item.get("revenue"), normalized_lang), small_right),
                _paragraph(_money(item.get("payout"), normalized_lang), small_right),
                _paragraph(
                    _money(item.get("profit"), normalized_lang)
                    if item.get("known_profit")
                    else "—",
                    small_right,
                ),
            ]
        )
    if len(product_rows) == 1:
        product_rows.append(
            [
                _paragraph(_t(normalized_lang, "Продаж нет", "Savdo yo‘q"), small),
                _paragraph("0", small_right),
                _paragraph(_money(0, normalized_lang), small_right),
                _paragraph(_money(0, normalized_lang), small_right),
                _paragraph("—", small_right),
            ]
        )
    story.extend(
        [
            Paragraph(
                _t(
                    normalized_lang,
                    "Топ товаров по выручке",
                    "Tushum bo‘yicha top tovarlar",
                ),
                section_style,
            ),
            _table(product_rows, [125 * mm, 28 * mm, 38 * mm, 38 * mm, 38 * mm]),
            Spacer(1, 4 * mm),
            Paragraph(_t(normalized_lang, "Остатки", "Qoldiq"), section_style),
        ]
    )
    stock = _group_stock(payload.get("stock") or [])
    stock_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Название товара", "Tovar nomi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "На складе FBO/FBS", "Omborda FBO/FBS"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Физически", "Jami omborda"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Доступно", "Sotuvga"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Недоступно", "Mavjud emas"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Продано за 7 дней", "7 kunda sotildi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Хватит на дней", "Kun qoldi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Статус", "Holat"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Что сделать", "Nima qilish"), small_center, bold=True),
        ]
    ]
    for item in stock[:25]:
        days = item.get("days_left")
        stock_rows.append(
            [
                _paragraph(item.get("title"), small),
                _paragraph(
                    f"{_qty(item.get('fbo'))} / {_qty(item.get('fbs'))}",
                    small_center,
                ),
                _paragraph(_qty(item.get("physical_total")), small_right),
                _paragraph(_qty(item.get("total")), small_right),
                _paragraph(_qty(item.get("unavailable_total")), small_right),
                _paragraph(_qty(item.get("sold_7")), small_right),
                _paragraph("—" if days is None else f"{float(days):.1f}", small_right),
                _paragraph(
                    item.get("availability_uz")
                    if normalized_lang == "uz"
                    else item.get("availability_ru"),
                    small,
                ),
                _paragraph(item.get("action_uz") if normalized_lang == "uz" else item.get("action_ru"), small),
            ]
        )
    if len(stock_rows) == 1:
        stock_data_available = bool(payload.get("stock_data_available", True))
        stock_rows.append(
            [
                _paragraph(
                    _t(
                        normalized_lang,
                        "Остатков на складе нет"
                        if stock_data_available
                        else "Не удалось загрузить остатки",
                        "Omborda qoldiq yo‘q"
                        if stock_data_available
                        else "Qoldiqni yuklab bo‘lmadi",
                    ),
                    small,
                ),
                *[_paragraph("—", small_center) for _ in range(8)],
            ]
        )
    story.append(
        _table(
            stock_rows,
            [
                65 * mm,
                34 * mm,
                19 * mm,
                19 * mm,
                19 * mm,
                22 * mm,
                18 * mm,
                34 * mm,
                40 * mm,
            ],
        )
    )

    story.append(PageBreak())
    story.append(
        Paragraph(
            _t(
                normalized_lang,
                "4. Что требует проверки",
                "4. Nimani tekshirish kerak",
            ),
            title_style,
        )
    )
    actions = list(payload.get("actions") or [])
    action_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Важность", "Muhimlik"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Задача", "Vazifa"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Что сделать", "Nima qilish"), small_center, bold=True),
        ]
    ]
    priority_labels = {
        "critical": _t(normalized_lang, "Критично", "Jiddiy"),
        "warning": _t(normalized_lang, "Внимание", "Diqqat"),
        "info": _t(normalized_lang, "Рекомендация", "Tavsiya"),
    }
    for item in actions[:10]:
        action_title = (
            item.get("title_uz")
            or item.get("title")
            or item.get("title_ru")
            or item.get("problem_uz")
            or item.get("problem_ru")
        ) if normalized_lang == "uz" else (
            item.get("title_ru")
            or item.get("title")
            or item.get("title_uz")
            or item.get("problem_ru")
            or item.get("problem_uz")
        )
        action_body = (
            item.get("body_uz")
            or item.get("recommendation_uz")
            or item.get("problem_uz")
            or item.get("body_ru")
            or item.get("recommendation_ru")
            or item.get("problem_ru")
        ) if normalized_lang == "uz" else (
            item.get("body_ru")
            or item.get("recommendation_ru")
            or item.get("problem_ru")
            or item.get("body_uz")
            or item.get("recommendation_uz")
            or item.get("problem_uz")
        )
        action_rows.append(
            [
                _paragraph(priority_labels.get(str(item.get("priority")), "—"), small_center),
                _paragraph(action_title, small, bold=True),
                _paragraph(action_body, small),
            ]
        )
    if len(action_rows) == 1:
        action_rows.append(
            [
                _paragraph("—", small_center),
                _paragraph(_t(normalized_lang, "Активных проблем не найдено", "Faol muammo topilmadi"), small),
                _paragraph(_t(normalized_lang, "Повторите проверку позже", "Keyinroq qayta tekshiring"), small),
            ]
        )
    story.append(_table(action_rows, [32 * mm, 82 * mm, 153 * mm]))
    story.extend(
        [
            Spacer(1, 4 * mm),
            Paragraph(
                _t(
                    normalized_lang,
                    "Отмены и возвраты",
                    "Bekor va qaytarish",
                ),
                section_style,
            ),
        ]
    )
    problems = list(payload.get("problems") or [])
    problem_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Дата", "Sana"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Заказ", "Buyurtma"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Название товара", "Tovar nomi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Тип", "Turi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Причина", "Sabab"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Сумма", "Summa"), small_center, bold=True),
        ]
    ]
    for item in problems[:15]:
        date_value = item.get("date")
        date_text = (
            date_value.strftime("%d.%m.%Y")
            if isinstance(date_value, datetime)
            else _clean(date_value)
        )
        kind = _t(
            normalized_lang,
            "Отмена" if item.get("kind") == "cancel" else "Возврат",
            "Bekor" if item.get("kind") == "cancel" else "Qaytarish",
        )
        problem_rows.append(
            [
                _paragraph(date_text, small_center),
                _paragraph(item.get("order_id"), small_center),
                _paragraph(item.get("title"), small),
                _paragraph(kind, small_center),
                _paragraph(
                    item.get("reason")
                    or _t(
                        normalized_lang,
                        "Причина не передана Uzum",
                        "Sabab Uzum tomonidan berilmagan",
                    ),
                    small,
                ),
                _paragraph(_money(item.get("revenue"), normalized_lang), small_right),
            ]
        )
    if len(problem_rows) == 1:
        problem_rows.append(
            [
                _paragraph("—", small_center),
                _paragraph("—", small_center),
                _paragraph(_t(normalized_lang, "Не найдено", "Topilmadi"), small),
                _paragraph("—", small_center),
                _paragraph("—", small),
                _paragraph(_money(0, normalized_lang), small_right),
            ]
        )
    story.append(
        _table(
            problem_rows,
            [23 * mm, 35 * mm, 86 * mm, 29 * mm, 61 * mm, 33 * mm],
        )
    )
    story.extend(
        [
            Spacer(1, 4 * mm),
            Paragraph(
                _t(
                    normalized_lang,
                    "Накопительный брак",
                    "Jamlangan brak",
                ),
                section_style,
            ),
        ]
    )
    defects = list(payload.get("cumulative_defects") or [])
    defect_rows: list[list[Any]] = [
        [
            _paragraph(_t(normalized_lang, "Название товара", "Tovar nomi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Количество", "Soni"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Оценка", "Baho"), small_center, bold=True),
        ]
    ]
    for item in defects[:20]:
        defect_rows.append(
            [
                _paragraph(item.get("title"), small),
                _paragraph(_qty(item.get("defected")), small_right),
                _paragraph(_money(item.get("estimated_loss"), normalized_lang), small_right),
            ]
        )
    if len(defect_rows) == 1:
        loss_data_available = bool(payload.get("loss_data_available", True))
        defect_rows.append(
            [
                _paragraph(
                    _t(
                        normalized_lang,
                        "Брак не найден"
                        if loss_data_available
                        else "Не удалось проверить накопительный брак",
                        "Brak topilmadi"
                        if loss_data_available
                        else "Jamlangan brakni tekshirib bo‘lmadi",
                    ),
                    small,
                ),
                _paragraph("0" if loss_data_available else "—", small_right),
                _paragraph(
                    _money(0, normalized_lang)
                    if loss_data_available
                    else "—",
                    small_right,
                ),
            ]
        )
    story.append(_table(defect_rows, [177 * mm, 42 * mm, 48 * mm]))

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont(FONT_REGULAR, 7)
        canvas.setFillColor(TEXT_GRAY)
        canvas.drawString(
            12 * mm,
            7 * mm,
            _t(
                normalized_lang,
                "Seller.pro.uz · данные Uzum API",
                "Seller.pro.uz · Uzum API ma’lumotlari",
            ),
        )
        canvas.drawRightString(
            page_width - 12 * mm,
            7 * mm,
            _t(
                normalized_lang,
                f"Страница {document.page}",
                f"Sahifa {document.page}",
            ),
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return output_path


def _detail_date(value: Any, *, with_time: bool = True) -> str:
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y %H:%M" if with_time else "%d.%m.%Y")
    return _detail_clean(value)


def _detail_clean(value: Any) -> str:
    return " ".join(str(value or "").split()) or "-"


def _detail_trim(value: Any, limit: int) -> str:
    text = _detail_clean(value)
    if len(text) <= limit:
        return text
    return text[: max(1, limit - 3)].rstrip() + "..."


def _detail_signed_expense(value: Any, lang: str) -> str:
    amount = _num(value)
    sign = "+" if amount < 0 else "-"
    return f"{sign} {_money(abs(amount), lang)}"


def _detail_product_cell(
    item: dict[str, Any],
    style: ParagraphStyle,
    *,
    lang: str,
) -> Paragraph:
    title = escape(_detail_trim(item.get("title"), 220))
    sku = _detail_trim(item.get("sku"), 100)
    variant_count = max(1, int(_num(item.get("variant_count")) or 1))
    if sku != "-":
        detail = _t(lang, f"Вариант: {sku}", f"Variant: {sku}")
    elif variant_count > 1:
        detail = _t(
            lang,
            f"Вариантов: {variant_count}",
            f"Variantlar: {variant_count}",
        )
    else:
        detail = ""
    detail_html = (
        f"<br/><font color='#666666' size='6'>{escape(detail)}</font>"
        if detail
        else ""
    )
    return Paragraph(f"<b>{title}</b>{detail_html}", style)


def _detail_metric_table(
    metrics: list[tuple[str, str]],
    *,
    label_style: ParagraphStyle,
    value_style: ParagraphStyle,
) -> Table:
    rows: list[list[Any]] = []
    for index in range(0, len(metrics), 2):
        left_label, left_value = metrics[index]
        row: list[Any] = [
            _paragraph(left_label, label_style),
            _paragraph(left_value, value_style, bold=True),
        ]
        if index + 1 < len(metrics):
            right_label, right_value = metrics[index + 1]
            row.extend(
                [
                    _paragraph(right_label, label_style),
                    _paragraph(right_value, value_style, bold=True),
                ]
            )
        else:
            row.extend(["", ""])
        rows.append(row)
    table = Table(rows, colWidths=[58 * mm, 78 * mm, 58 * mm, 78 * mm])
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F4F5F6")),
                ("GRID", (0, 0), (-1, -1), 0.35, LIGHT_GRAY),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    return table


def build_seller_detail_pdf(
    payload: dict[str, Any],
    output: str | Path,
    *,
    kind: str,
    lang: str = "ru",
    regular_font_path: str | Path,
    bold_font_path: str | Path,
) -> Path:
    """Render one detailed button report without flooding the Telegram chat."""

    normalized_kind = str(kind or "").strip().lower()
    if normalized_kind not in {"expenses", "cancellations", "unit", "profit"}:
        raise ValueError(
            "kind must be expenses, cancellations, unit or profit"
        )

    _register_fonts(regular_font_path, bold_font_path)
    output_path = Path(output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    normalized_lang = "uz" if str(lang).lower().startswith("uz") else "ru"
    page_width, _ = landscape(A4)
    titles = {
        "expenses": _t(
            normalized_lang,
            "Расходы Uzum",
            "Uzum xarajatlari",
        ),
        "cancellations": _t(
            normalized_lang,
            "Отмены и возвраты",
            "Bekor qilish va qaytarishlar",
        ),
        "unit": _t(
            normalized_lang,
            "Юнит-экономика",
            "Unit iqtisodiyot",
        ),
        "profit": _t(
            normalized_lang,
            "Прибыль за 30 дней",
            "30 kunlik foyda",
        ),
    }
    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=13 * mm,
        title=f"Seller.pro.uz - {titles[normalized_kind]}",
        author="Seller.pro.uz",
    )
    body = ParagraphStyle(
        f"DetailBody_{normalized_kind}",
        fontName=FONT_REGULAR,
        fontSize=7.2,
        leading=9,
        textColor=colors.black,
        alignment=TA_LEFT,
    )
    small = ParagraphStyle(
        f"DetailSmall_{normalized_kind}",
        parent=body,
        fontSize=6.3,
        leading=7.8,
    )
    small_center = ParagraphStyle(
        f"DetailSmallCenter_{normalized_kind}",
        parent=small,
        alignment=TA_CENTER,
    )
    small_right = ParagraphStyle(
        f"DetailSmallRight_{normalized_kind}",
        parent=small,
        alignment=TA_RIGHT,
    )
    title_style = ParagraphStyle(
        f"DetailTitle_{normalized_kind}",
        parent=body,
        fontName=FONT_BOLD,
        fontSize=16,
        leading=20,
        spaceAfter=2 * mm,
    )
    section_style = ParagraphStyle(
        f"DetailSection_{normalized_kind}",
        parent=body,
        fontName=FONT_BOLD,
        fontSize=10,
        leading=13,
        spaceBefore=3 * mm,
        spaceAfter=2 * mm,
    )
    note_style = ParagraphStyle(
        f"DetailNote_{normalized_kind}",
        parent=body,
        fontSize=7,
        leading=9,
        textColor=TEXT_GRAY,
    )
    metric_label = ParagraphStyle(
        f"DetailMetricLabel_{normalized_kind}",
        parent=body,
        fontSize=7,
        leading=9,
        textColor=TEXT_GRAY,
    )
    metric_value = ParagraphStyle(
        f"DetailMetricValue_{normalized_kind}",
        parent=body,
        fontSize=8,
        leading=10,
        alignment=TA_RIGHT,
    )

    summary = dict(payload.get("summary") or {})
    rows = list(payload.get("rows") or [])
    period_label = _detail_clean(payload.get("period_label"))
    shop_id = payload.get("shop_id") or "-"
    generated_at = payload.get("generated_at")
    meta = _t(
        normalized_lang,
        f"Магазин: {shop_id} · Период: {period_label}",
        f"Do‘kon: {shop_id} · Davr: {period_label}",
    )
    if isinstance(generated_at, datetime):
        meta += _t(
            normalized_lang,
            f" · Сформирован: {generated_at:%d.%m.%Y %H:%M}",
            f" · Tuzilgan: {generated_at:%d.%m.%Y %H:%M}",
        )
    story: list[Any] = [
        Paragraph(f"Seller.pro.uz · {escape(titles[normalized_kind])}", title_style),
        Paragraph(escape(meta), note_style),
        Spacer(1, 4 * mm),
        Paragraph(
            _t(normalized_lang, "Краткая сводка", "Qisqa xulosa"),
            section_style,
        ),
    ]

    if normalized_kind == "expenses":
        metrics = [
            (
                _t(normalized_lang, "Доп. расходы для прибыли", "Foyda uchun qo‘shimcha xarajat"),
                _money(summary.get("total"), normalized_lang),
            ),
            (
                _t(normalized_lang, "Подтверждено операций", "Tasdiqlangan operatsiyalar"),
                str(int(_num(summary.get("booked_count")))),
            ),
            (
                _t(normalized_lang, "Списания", "Yechimlar"),
                _money(summary.get("deductions"), normalized_lang),
            ),
            (
                _t(normalized_lang, "Возвраты от Uzum", "Uzum qaytargan mablag‘"),
                _money(summary.get("refunds"), normalized_lang),
            ),
            (
                _t(normalized_lang, "Хранение", "Saqlash"),
                _money(summary.get("storage"), normalized_lang),
            ),
            (
                _t(normalized_lang, "Продвижение", "Reklama"),
                _money(summary.get("advertising"), normalized_lang),
            ),
            (
                _t(normalized_lang, "Штрафы", "Jarimalar"),
                _money(summary.get("penalty"), normalized_lang),
            ),
            (
                _t(normalized_lang, "Прочее", "Boshqa"),
                _money(summary.get("other"), normalized_lang),
            ),
        ]
        story.append(
            _detail_metric_table(
                metrics,
                label_style=metric_label,
                value_style=metric_value,
            )
        )
        story.extend(
            [
                Paragraph(
                    _t(
                        normalized_lang,
                        "Расшифровка операций",
                        "Operatsiyalar tafsiloti",
                    ),
                    section_style,
                )
            ]
        )
        table_rows: list[list[Any]] = [
            [
                _paragraph("#", small_center, bold=True),
                _paragraph(_t(normalized_lang, "Дата", "Sana"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Операция", "Operatsiya"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Категория", "Toifa"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Сумма", "Summa"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Учёт в прибыли", "Foydada hisob"), small_center, bold=True),
            ]
        ]
        for index, item in enumerate(rows, start=1):
            amount = _num(item.get("signed_amount"))
            included = bool(item.get("included_in_profit", True))
            accounting = (
                _t(normalized_lang, "Уже учтено в выплате", "To‘lovda hisobga olingan")
                if not included
                else _t(normalized_lang, "Возврат от Uzum", "Uzum qaytargan mablag‘")
                if amount < 0
                else _t(normalized_lang, "Вычитается из прибыли", "Foydadan ayriladi")
            )
            table_rows.append(
                [
                    _paragraph(index, small_center),
                    _paragraph(_detail_date(item.get("date")), small_center),
                    _paragraph(
                        _detail_trim(
                            item.get("display_name") or item.get("name"),
                            220,
                        ),
                        small,
                    ),
                    _paragraph(
                        _detail_trim(
                            item.get("display_source") or item.get("source"),
                            80,
                        ),
                        small_center,
                    ),
                    _paragraph(_detail_signed_expense(amount, normalized_lang), small_right),
                    _paragraph(accounting, small),
                ]
            )
        if not rows:
            table_rows.append(
                [
                    _paragraph("-", small_center),
                    _paragraph("-", small_center),
                    _paragraph(
                        _t(normalized_lang, "Операции не найдены", "Operatsiyalar topilmadi"),
                        small,
                    ),
                    _paragraph("-", small_center),
                    _paragraph(_money(0, normalized_lang), small_right),
                    _paragraph("-", small),
                ]
            )
        detail_table = _table(
            table_rows,
            [8 * mm, 27 * mm, 82 * mm, 35 * mm, 32 * mm, 86 * mm],
        )
        if len(table_rows) > 2:
            detail_table.setStyle(
                TableStyle(
                    [
                        (
                            "ROWBACKGROUNDS",
                            (0, 1),
                            (-1, -1),
                            [colors.white, colors.HexColor("#F7F7F7")],
                        )
                    ]
                )
            )
        story.extend(
            [
                detail_table,
                Spacer(1, 2 * mm),
                Paragraph(
                    _t(
                        normalized_lang,
                        "Комиссия и логистика по заказам уже находятся внутри суммы "
                        "«к выплате» и не вычитаются второй раз.",
                        "Buyurtma komissiyasi va logistikasi «to‘lovga» summasida "
                        "allaqachon hisobga olingan va ikkinchi marta ayrilmaydi.",
                    ),
                    note_style,
                ),
            ]
        )

    elif normalized_kind == "cancellations":
        metrics = [
            (
                _t(normalized_lang, "Отмены", "Bekor qilishlar"),
                str(int(_num(summary.get("cancelled")))),
            ),
            (
                _t(normalized_lang, "Возвраты", "Qaytarishlar"),
                str(int(_num(summary.get("returned")))),
            ),
            (
                _t(normalized_lang, "Проблемных позиций", "Muammoli pozitsiyalar"),
                str(int(_num(summary.get("row_count")))),
            ),
            (
                _t(normalized_lang, "Количество товаров", "Tovarlar soni"),
                _qty(summary.get("qty")),
            ),
            (
                _t(normalized_lang, "Сумма позиций", "Pozitsiyalar summasi"),
                _money(summary.get("amount"), normalized_lang),
            ),
        ]
        story.append(
            _detail_metric_table(
                metrics,
                label_style=metric_label,
                value_style=metric_value,
            )
        )
        story.append(
            Paragraph(
                _t(
                    normalized_lang,
                    "Подробный список",
                    "Batafsil ro‘yxat",
                ),
                section_style,
            )
        )
        table_rows = [
            [
                _paragraph("#", small_center, bold=True),
                _paragraph(_t(normalized_lang, "Дата", "Sana"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Тип", "Turi"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Заказ", "Buyurtma"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Товар / вариант", "Tovar / variant"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Кол-во", "Soni"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Сумма", "Summa"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Статус / причина", "Status / sabab"), small_center, bold=True),
            ]
        ]
        for index, item in enumerate(rows, start=1):
            is_return = item.get("kind") == "return"
            kind_label = _t(
                normalized_lang,
                "Возврат" if is_return else "Отмена",
                "Qaytarish" if is_return else "Bekor qilish",
            )
            status = _detail_trim(item.get("status"), 80)
            reason = _detail_trim(item.get("reason"), 280)
            status_reason = status
            if reason != "-" and reason.casefold() != status.casefold():
                status_reason = f"{status} / {reason}" if status != "-" else reason
            table_rows.append(
                [
                    _paragraph(index, small_center),
                    _paragraph(_detail_date(item.get("date"), with_time=False), small_center),
                    _paragraph(kind_label, small_center),
                    _paragraph(item.get("order_id"), small_center),
                    _detail_product_cell(item, small, lang=normalized_lang),
                    _paragraph(_qty(item.get("qty")), small_center),
                    _paragraph(_money(item.get("revenue"), normalized_lang), small_right),
                    _paragraph(status_reason, small),
                ]
            )
        if not rows:
            table_rows.append(
                [
                    _paragraph("-", small_center),
                    _paragraph("-", small_center),
                    _paragraph("-", small_center),
                    _paragraph("-", small_center),
                    _paragraph(
                        _t(normalized_lang, "Не найдено", "Topilmadi"),
                        small,
                    ),
                    _paragraph("0", small_center),
                    _paragraph(_money(0, normalized_lang), small_right),
                    _paragraph("-", small),
                ]
            )
        detail_table = _table(
            table_rows,
            [8 * mm, 25 * mm, 22 * mm, 30 * mm, 83 * mm, 14 * mm, 29 * mm, 59 * mm],
        )
        if len(table_rows) > 2:
            detail_table.setStyle(
                TableStyle(
                    [
                        (
                            "ROWBACKGROUNDS",
                            (0, 1),
                            (-1, -1),
                            [colors.white, colors.HexColor("#F7F7F7")],
                        )
                    ]
                )
            )
        story.extend(
            [
                detail_table,
                Spacer(1, 2 * mm),
                Paragraph(
                    _t(
                        normalized_lang,
                        "Отчёт ничего не отменяет и не меняет в Uzum - он только "
                        "показывает данные, полученные через Finance API.",
                        "Hisobot Uzumda hech narsani bekor qilmaydi yoki o‘zgartirmaydi - "
                        "u faqat Finance API orqali olingan ma’lumotlarni ko‘rsatadi.",
                    ),
                    note_style,
                ),
            ]
        )

    else:
        is_profit = normalized_kind == "profit"
        coverage_known = bool(
            summary.get(
                "coverage_complete",
                summary.get("coverage") is not None,
            )
        )
        coverage = (
            max(0.0, min(1.0, _num(summary.get("coverage"))))
            if coverage_known
            else None
        )
        coverage_text = (
            f"{float(coverage) * 100:.1f}%"
            if coverage is not None
            else "-"
        )
        has_known_profit = (
            int(_num(summary.get("known_count"))) > 0
            or _num(summary.get("known_revenue")) > 0
        )
        business = dict(payload.get("business_profit") or {})
        complete_profit = bool(business.get("complete"))
        result_available = bool(
            business.get(
                "result_available",
                business.get("net_profit") is not None,
            )
        )
        result_label = _t(
            normalized_lang,
            "Чистая прибыль"
            if complete_profit
            else "Подтверждённый результат"
            if result_available
            else "Данные временно недоступны",
            "Sof foyda"
            if complete_profit
            else "Tasdiqlangan natija"
            if result_available
            else "Ma’lumot vaqtincha mavjud emas",
        )
        if is_profit:
            metrics = [
                (
                    _t(normalized_lang, "Продано", "Sotilgan"),
                    _qty(summary.get("units")),
                ),
                (
                    _t(normalized_lang, "Выручка", "Tushum"),
                    _money(summary.get("revenue"), normalized_lang),
                ),
                (
                    _t(normalized_lang, "К выплате", "To‘lovga"),
                    _money(summary.get("payout"), normalized_lang),
                ),
                (
                    result_label,
                    _money(
                        business.get("net_profit") if result_available else None,
                        normalized_lang,
                    ),
                ),
                (
                    _t(
                        normalized_lang,
                        "Покрытие себестоимостью",
                        "Tannarx qamrovi",
                    ),
                    coverage_text,
                ),
                (
                    _t(
                        normalized_lang,
                        "SKU без себестоимости",
                        "Tannarxsiz SKU",
                    ),
                    str(int(_num(summary.get("missing_count")))),
                ),
                (
                    _t(
                        normalized_lang,
                        "Товаров в отчёте",
                        "Hisobotdagi tovarlar",
                    ),
                    str(len(rows)),
                ),
            ]
        else:
            metrics = [
                (
                    _t(
                        normalized_lang,
                        "Товаров в отчёте",
                        "Hisobotdagi tovarlar",
                    ),
                    str(len(rows)),
                ),
                (
                    _t(normalized_lang, "Продано", "Sotilgan"),
                    _qty(summary.get("units")),
                ),
                (
                    _t(normalized_lang, "Выручка", "Tushum"),
                    _money(summary.get("revenue"), normalized_lang),
                ),
                (
                    _t(normalized_lang, "К выплате", "To‘lovga"),
                    _money(summary.get("payout"), normalized_lang),
                ),
                (
                    _t(
                        normalized_lang,
                        "Прибыль товаров после налога",
                        "Soliqdan keyingi tovar foydasi",
                    ),
                    _money(summary.get("net_profit"), normalized_lang)
                    if has_known_profit
                    else "-",
                ),
                (
                    _t(
                        normalized_lang,
                        "Покрытие себестоимостью",
                        "Tannarx qamrovi",
                    ),
                    coverage_text,
                ),
                (
                    _t(
                        normalized_lang,
                        "SKU без себестоимости",
                        "Tannarxsiz SKU",
                    ),
                    str(int(_num(summary.get("missing_count")))),
                ),
            ]
        story.append(
            _detail_metric_table(
                metrics,
                label_style=metric_label,
                value_style=metric_value,
            )
        )
        if is_profit and result_available:
            bridge_rows: list[list[Any]] = [
                [
                    _paragraph(
                        _t(normalized_lang, "Этап расчёта", "Hisob bosqichi"),
                        small_center,
                        bold=True,
                    ),
                    _paragraph(
                        _t(normalized_lang, "Сумма", "Summa"),
                        small_center,
                        bold=True,
                    ),
                ]
            ]
            bridge_values = [
                (
                    _t(normalized_lang, "Выручка", "Tushum"),
                    business.get("calculation_revenue"),
                ),
                (
                    _t(
                        normalized_lang,
                        "- Комиссия Uzum",
                        "- Uzum komissiyasi",
                    ),
                    business.get("calculation_commission"),
                ),
                (
                    _t(normalized_lang, "- Логистика", "- Logistika"),
                    business.get("calculation_logistics"),
                ),
                (
                    _t(
                        normalized_lang,
                        "- Другие удержания внутри выплаты",
                        "- To‘lov ichidagi boshqa ushlanmalar",
                    ),
                    business.get("other_payout_deductions"),
                ),
                (
                    _t(normalized_lang, "= К выплате", "= To‘lovga"),
                    business.get("calculation_payout"),
                ),
                (
                    _t(normalized_lang, "- Себестоимость", "- Tannarx"),
                    business.get("cost_total"),
                ),
                (
                    _t(
                        normalized_lang,
                        "= Прибыль до налога",
                        "= Soliqdan oldingi foyda",
                    ),
                    business.get("known_profit"),
                ),
                (
                    _t(normalized_lang, "- Налог", "- Soliq"),
                    business.get("tax_expense"),
                ),
                (
                    _t(
                        normalized_lang,
                        "- Доп. расходы Uzum",
                        "- Uzum qo‘shimcha xarajatlari",
                    ),
                    business.get("uzum_expense_deductions"),
                ),
                (
                    _t(
                        normalized_lang,
                        "+ Возвраты от Uzum",
                        "+ Uzum qaytargan mablag‘",
                    ),
                    business.get("uzum_expense_refunds"),
                ),
                (
                    _t(
                        normalized_lang,
                        "- Внешние расходы",
                        "- Tashqi xarajatlar",
                    ),
                    business.get("external_expense_total"),
                ),
                (f"= {result_label}", business.get("net_profit")),
            ]
            if _num(business.get("payout_adjustment")) > 0.005:
                bridge_values.insert(
                    4,
                    (
                        _t(
                            normalized_lang,
                            "+ Корректировка выплаты Uzum",
                            "+ Uzum to‘lov tuzatishi",
                        ),
                        business.get("payout_adjustment"),
                    ),
                )
            for label, value in bridge_values:
                bridge_rows.append(
                    [
                        _paragraph(label, small),
                        _paragraph(
                            _money(value, normalized_lang),
                            small_right,
                        ),
                    ]
                )
            story.extend(
                [
                    Paragraph(
                        _t(
                            normalized_lang,
                            "Как получился результат",
                            "Natija qanday hisoblandi",
                        ),
                        section_style,
                    ),
                    _table(
                        bridge_rows,
                        [190 * mm, 80 * mm],
                        total_row=True,
                    ),
                ]
            )
        elif is_profit:
            story.extend(
                [
                    Paragraph(
                        _t(
                            normalized_lang,
                            "Финансовый результат временно недоступен: не подтверждён "
                            "полный набор себестоимости, выплаты или расходов Uzum.",
                            "Moliyaviy natija vaqtincha mavjud emas: tannarx, to‘lov "
                            "yoki Uzum xarajatlarining to‘liq to‘plami tasdiqlanmagan.",
                        ),
                        note_style,
                    )
                ]
            )
        story.append(
            Paragraph(
                _t(
                    normalized_lang,
                    "Расчёт по товарам",
                    "Tovarlar bo‘yicha hisob",
                ),
                section_style,
            )
        )
        table_rows = [
            [
                _paragraph(_t(normalized_lang, "Товар / вариант", "Tovar / variant"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Кол-во", "Soni"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Выручка", "Tushum"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Комиссия", "Komissiya"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Логистика", "Logistika"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "К выплате", "To‘lovga"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Себестоимость", "Tannarx"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Налог", "Soliq"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Прибыль", "Foyda"), small_center, bold=True),
                _paragraph(_t(normalized_lang, "Маржа / ROI", "Marja / ROI"), small_center, bold=True),
            ]
        ]
        partial_cost = False
        for item in rows:
            has_any_cost = (
                item.get("cost_per_unit") is not None
                and _num(item.get("known_cost_qty") or item.get("qty")) > 0
            )
            complete = bool(item.get("cost_complete", has_any_cost))
            has_cost = bool(has_any_cost and complete)
            partial_cost = partial_cost or (has_any_cost and not complete)
            net_profit = item.get("net_profit") if has_cost else None
            net_margin = item.get("net_margin") if has_cost else None
            roi = item.get("roi") if has_cost else None
            profit_text = (
                f"{_money(net_profit, normalized_lang)}{' *' if not complete else ''}"
                if net_profit is not None
                else "-"
            )
            ratio_text = (
                f"{_num(net_margin):.1f}% / {_num(roi):.1f}%"
                if net_margin is not None and roi is not None
                else "-"
            )
            known_tax = (
                item.get("known_tax_expense")
                if item.get("known_tax_expense") is not None
                else item.get("tax_expense")
            )
            table_rows.append(
                [
                    _detail_product_cell(item, small, lang=normalized_lang),
                    _paragraph(_qty(item.get("qty")), small_center),
                    _paragraph(_money(item.get("revenue"), normalized_lang), small_right),
                    _paragraph(_money(item.get("commission"), normalized_lang), small_right),
                    _paragraph(_money(item.get("logistics"), normalized_lang), small_right),
                    _paragraph(_money(item.get("payout"), normalized_lang), small_right),
                    _paragraph(
                        _money(item.get("cost_total"), normalized_lang)
                        if has_cost
                        else "-",
                        small_right,
                    ),
                    _paragraph(
                        _money(known_tax, normalized_lang) if has_cost else "-",
                        small_right,
                    ),
                    _paragraph(profit_text, small_right),
                    _paragraph(ratio_text, small_center),
                ]
            )
        known_rows = [
            item
            for item in rows
            if item.get("cost_per_unit") is not None
            and _num(item.get("known_cost_qty") or item.get("qty")) > 0
        ]
        totals = {
            key: sum(_num(item.get(key)) for item in rows)
            for key in ("qty", "revenue", "commission", "logistics", "payout")
        }
        total_cost = sum(_num(item.get("cost_total")) for item in known_rows)
        total_tax = sum(
            _num(
                item.get("known_tax_expense")
                if item.get("known_tax_expense") is not None
                else item.get("tax_expense")
            )
            for item in known_rows
        )
        total_profit = sum(_num(item.get("net_profit")) for item in known_rows)
        total_margin = (
            total_profit / _num(summary.get("known_revenue")) * 100
            if _num(summary.get("known_revenue")) > 0
            else 0.0
        )
        total_roi = total_profit / total_cost * 100 if total_cost > 0 else None
        table_rows.append(
            [
                _paragraph(_t(normalized_lang, "Итого", "Jami"), small, bold=True),
                _paragraph(_qty(totals["qty"]), small_center, bold=True),
                _paragraph(_money(totals["revenue"], normalized_lang), small_right, bold=True),
                _paragraph(_money(totals["commission"], normalized_lang), small_right, bold=True),
                _paragraph(_money(totals["logistics"], normalized_lang), small_right, bold=True),
                _paragraph(_money(totals["payout"], normalized_lang), small_right, bold=True),
                _paragraph(
                    _money(total_cost, normalized_lang) if known_rows else "-",
                    small_right,
                    bold=True,
                ),
                _paragraph(
                    _money(total_tax, normalized_lang) if known_rows else "-",
                    small_right,
                    bold=True,
                ),
                _paragraph(
                    _money(total_profit, normalized_lang) if known_rows else "-",
                    small_right,
                    bold=True,
                ),
                _paragraph(
                    f"{total_margin:.1f}% / {total_roi:.1f}%"
                    if known_rows and total_roi is not None
                    else "-",
                    small_center,
                    bold=True,
                ),
            ]
        )
        detail_table = _table(
            table_rows,
            [
                75 * mm,
                13 * mm,
                24 * mm,
                21 * mm,
                20 * mm,
                24 * mm,
                24 * mm,
                20 * mm,
                25 * mm,
                24 * mm,
            ],
            total_row=True,
        )
        if len(table_rows) > 3:
            detail_table.setStyle(
                TableStyle(
                    [
                        (
                            "ROWBACKGROUNDS",
                            (0, 1),
                            (-1, -2),
                            [colors.white, colors.HexColor("#F7F7F7")],
                        )
                    ]
                )
            )
        note = _t(
            normalized_lang,
            "Себестоимость берётся только из Uzum purchasePrice. Прибыль, маржа "
            "и ROI показаны после налога, но без распределения общих расходов "
            "Uzum и внешних расходов.",
            "Tannarx faqat Uzum purchasePrice maydonidan olinadi. Foyda, marja "
            "va ROI soliqdan keyin, lekin umumiy Uzum va tashqi xarajatlarni "
            "taqsimlamasdan ko‘rsatiladi.",
        )
        if is_profit:
            note += _t(
                normalized_lang,
                " Общие расходы полностью учтены в итоговом расчёте выше, "
                "но не распределены между отдельными товарами.",
                " Umumiy xarajatlar yuqoridagi yakuniy hisobda to‘liq "
                "hisobga olingan, lekin alohida tovarlarga taqsimlanmagan.",
            )
            if not bool(business.get("uzum_expenses_available", True)):
                note += _t(
                    normalized_lang,
                    " Расходы Uzum временно недоступны, поэтому итог неполный.",
                    " Uzum xarajatlari vaqtincha olinmadi, shuning uchun "
                    "yakuniy natija to‘liq emas.",
                )
        if not known_rows:
            note += _t(
                normalized_lang,
                " Uzum не передал себестоимость этих товаров, поэтому прибыль, "
                "маржа и ROI не рассчитаны.",
                " Uzum bu tovarlarning tannarxini bermagan, shuning uchun foyda, "
                "marja va ROI hisoblanmagan.",
            )
        elif partial_cost:
            note += _t(
                normalized_lang,
                " Знаком * отмечен частичный расчёт: Uzum передал себестоимость "
                "не для всех вариантов товара.",
                " * belgisi qisman hisobni bildiradi: Uzum tovarning barcha "
                "variantlari uchun tannarx bermagan.",
            )
        story.extend(
            [
                detail_table,
                Spacer(1, 2 * mm),
                Paragraph(note, note_style),
            ]
        )

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont(FONT_REGULAR, 7)
        canvas.setFillColor(TEXT_GRAY)
        canvas.drawString(
            10 * mm,
            6 * mm,
            _t(
                normalized_lang,
                "Seller.pro.uz · данные Uzum API",
                "Seller.pro.uz · Uzum API ma’lumotlari",
            ),
        )
        canvas.drawRightString(
            page_width - 10 * mm,
            6 * mm,
            _t(
                normalized_lang,
                f"Страница {document.page}",
                f"Sahifa {document.page}",
            ),
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return output_path
