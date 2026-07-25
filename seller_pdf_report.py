from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path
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


def _t(lang: str, ru: str, uz: str) -> str:
    return uz if str(lang).lower().startswith("uz") else ru


def _num(value: Any) -> float:
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _money(value: Any, lang: str) -> str:
    suffix = " so‘m" if str(lang).lower().startswith("uz") else " сум"
    return f"{int(round(_num(value))):,}".replace(",", " ") + suffix


def _qty(value: Any) -> str:
    number = _num(value)
    return (
        f"{number:.0f}"
        if abs(number - round(number)) < 0.001
        else f"{number:.1f}"
    )


def _clean(value: Any) -> str:
    return " ".join(str(value or "").split()) or "—"


def _register_fonts(regular_path: str | Path, bold_path: str | Path) -> None:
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
                "payout": 0.0,
                "profit": 0.0,
                "known_profit": False,
            },
        )
        row["qty"] += _num(item.get("qty"))
        row["revenue"] += _num(item.get("revenue"))
        row["payout"] += _num(item.get("payout"))
        profit_value = (
            item.get("net_profit")
            if item.get("net_profit") is not None
            else item.get("profit")
        )
        if profit_value is not None:
            row["profit"] += _num(profit_value)
            row["known_profit"] = True
    return sorted(
        grouped.values(),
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
                "total": 0.0,
                "sold_7": 0.0,
                "days_left": None,
                "action_ru": "",
                "action_uz": "",
            },
        )
        row["fbo"] += _num(item.get("fbo"))
        row["fbs"] += _num(item.get("fbs"))
        row["total"] += _num(item.get("total"))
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
    return sorted(
        grouped.values(),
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
            _paragraph(int(stats.get("orders") or 0), small_right),
            _paragraph(_t(normalized_lang, "За выбранный период", "Tanlangan davr uchun"), small),
        ],
        [
            _paragraph(_t(normalized_lang, "Продано", "Sotildi"), small),
            _paragraph(_qty(stats.get("units")), small_right),
            _paragraph(_t(normalized_lang, "Без отмен и возвратов", "Bekor va qaytarishsiz"), small),
        ],
        [
            _paragraph(_t(normalized_lang, "Выручка", "Tushum"), small),
            _paragraph(_money(stats.get("revenue"), normalized_lang), small_right),
            _paragraph(_t(normalized_lang, "До вычета расходов", "Xarajatlarni ayrishdan oldin"), small),
        ],
        [
            _paragraph(_t(normalized_lang, "К выплате", "To‘lovga"), small),
            _paragraph(_money(stats.get("payout_total"), normalized_lang), small_right),
            _paragraph(_t(normalized_lang, "После удержаний Uzum", "Uzum ushlanmalaridan keyin"), small),
        ],
        [
            _paragraph(result_label, small, bold=True),
            _paragraph(_money(business.get("net_profit"), normalized_lang), small_right, bold=True),
            _paragraph(
                _t(
                    normalized_lang,
                    f"Покрытие себестоимостью: {_num(profit.get('coverage')) * 100:.1f}%",
                    f"Tannarx qamrovi: {_num(profit.get('coverage')) * 100:.1f}%",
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

    bridge_values = [
        (_t(normalized_lang, "Выручка расчёта", "Hisob tushumi"), business.get("calculation_revenue")),
        (_t(normalized_lang, "− Комиссия Uzum", "− Uzum komissiyasi"), -_num(business.get("calculation_commission"))),
        (_t(normalized_lang, "− Логистика", "− Logistika"), -_num(business.get("calculation_logistics"))),
        (_t(normalized_lang, "− Другие удержания", "− Boshqa ushlanmalar"), -_num(business.get("other_payout_deductions"))),
        (_t(normalized_lang, "+ Корректировка выплаты", "+ To‘lov tuzatishi"), business.get("payout_adjustment")),
        (_t(normalized_lang, "= К выплате", "= To‘lovga"), business.get("calculation_payout")),
        (_t(normalized_lang, "− Себестоимость", "− Tannarx"), -_num(business.get("cost_total"))),
        (_t(normalized_lang, "− Налог", "− Soliq"), -_num(business.get("tax_expense"))),
        (_t(normalized_lang, "− Расходы Uzum", "− Uzum xarajatlari"), -_num(business.get("uzum_expense_deductions"))),
        (_t(normalized_lang, "+ Возвраты расходов", "+ Xarajat qaytarishlari"), business.get("uzum_expense_refunds")),
        (_t(normalized_lang, "− Внешние расходы", "− Tashqi xarajatlar"), -_num(business.get("external_expense_total"))),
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
            _paragraph(_t(normalized_lang, "Склад Uzum", "Uzum ombori"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Ваш склад", "Sizning ombor"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Итого", "Jami"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Продано за 7 дней", "7 kunda sotildi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Хватит на дней", "Kun qoldi"), small_center, bold=True),
            _paragraph(_t(normalized_lang, "Что сделать", "Nima qilish"), small_center, bold=True),
        ]
    ]
    for item in stock[:25]:
        days = item.get("days_left")
        stock_rows.append(
            [
                _paragraph(item.get("title"), small),
                _paragraph(_qty(item.get("fbo")), small_right),
                _paragraph(_qty(item.get("fbs")), small_right),
                _paragraph(_qty(item.get("total")), small_right),
                _paragraph(_qty(item.get("sold_7")), small_right),
                _paragraph("—" if days is None else f"{float(days):.1f}", small_right),
                _paragraph(item.get("action_uz") if normalized_lang == "uz" else item.get("action_ru"), small),
            ]
        )
    if len(stock_rows) == 1:
        stock_rows.append(
            [
                _paragraph(_t(normalized_lang, "Остатки не загрузились", "Qoldiq yuklanmadi"), small),
                *[_paragraph("—", small_center) for _ in range(6)],
            ]
        )
    story.append(
        _table(
            stock_rows,
            [99 * mm, 24 * mm, 24 * mm, 22 * mm, 30 * mm, 26 * mm, 42 * mm],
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
        defect_rows.append(
            [
                _paragraph(
                    _t(
                        normalized_lang,
                        "Брак не найден или данные временно недоступны",
                        "Brak topilmadi yoki ma’lumot vaqtincha mavjud emas",
                    ),
                    small,
                ),
                _paragraph("0", small_right),
                _paragraph(_money(0, normalized_lang), small_right),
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
