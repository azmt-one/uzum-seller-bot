from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WHITE = "FFFFFF"


def normalize_lang(value: Any) -> str:
    return "uz" if str(value or "ru").strip().lower().startswith("uz") else "ru"


def _t(lang: str, ru: str, uz: str) -> str:
    return uz if normalize_lang(lang) == "uz" else ru


def _kind_label(kind: str, lang: str) -> str:
    labels = {
        "sale": ("Продажа", "Savdo"),
        "cancel": ("Отмена", "Bekor qilish"),
        "return": ("Возврат", "Qaytarish"),
    }
    ru, uz = labels.get(kind, (kind, kind))
    return _t(lang, ru, uz)

def _priority_label(priority: str, lang: str) -> str:
    labels = {
        "critical": ("Критично", "Jiddiy"),
        "warning": ("Внимание", "Diqqat"),
        "info": ("Рекомендация", "Tavsiya"),
    }
    ru, uz = labels.get(priority, (priority, priority))
    return _t(lang, ru, uz)

def build_premium_workbook(
    payload: dict[str, Any],
    output_path: str | Path,
    *,
    lang: str = "ru",
) -> Path:
    """Build a plain management workbook without decorative charts or cards."""

    # Keep the builder safe when it is reused as a standalone report function.
    from app.security import excel_safe_data

    payload = excel_safe_data(payload)
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    uz = normalize_lang(lang) == "uz"
    periods = list(payload.get("periods") or [])
    sales = list(payload.get("sales") or [])
    products = list(payload.get("products") or [])
    stock = list(payload.get("stock") or [])
    actions = list(payload.get("actions") or [])
    lost = list(payload.get("lost") or [])
    loss_data_available = bool(payload.get("loss_data_available", True))
    business = dict(payload.get("business_profit") or {})
    generated_at = payload.get("generated_at")
    shop_id = payload.get("shop_id") or "—"

    def confirmed_metric(
        source: dict[str, Any],
        field: str,
        completeness_field: str,
    ) -> float | None:
        if not bool(source.get(completeness_field, source.get(field) is not None)):
            return None
        value = source.get(field)
        return float(value) if value is not None else None

    header_fill = PatternFill("solid", fgColor="5B6065")
    total_fill = PatternFill("solid", fgColor="E7E7E7")
    border_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(
        left=border_side,
        right=border_side,
        top=border_side,
        bottom=border_side,
    )

    def plain_title(ws: Any, title: str, end_col: int) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
        cell = ws.cell(1, 1, title)
        cell.font = Font(name="Arial", size=15, bold=True, color="000000")
        cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 25
        ws.cell(2, 1, "Do‘kon ID" if uz else "ID магазина")
        ws.cell(2, 2, str(shop_id))
        ws.cell(2, 3, "Tuzilgan" if uz else "Сформирован")
        ws.cell(
            2,
            4,
            generated_at.strftime("%d.%m.%Y %H:%M")
            if isinstance(generated_at, datetime)
            else str(generated_at or "—"),
        )
        for cell_item in ws[2]:
            cell_item.font = Font(name="Arial", size=9)

    def plain_header(ws: Any, row_number: int, headers: list[str]) -> None:
        for column, value in enumerate(headers, start=1):
            cell = ws.cell(row_number, column, value)
            cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = thin_border
        ws.row_dimensions[row_number].height = 28

    def plain_rows(
        ws: Any,
        start_row: int,
        end_row: int,
        *,
        center_columns: set[int] | None = None,
    ) -> None:
        centers = center_columns or set()
        for row in ws.iter_rows(min_row=start_row, max_row=end_row):
            for cell in row:
                cell.font = Font(name="Arial", size=9)
                cell.alignment = Alignment(
                    horizontal="center" if cell.column in centers else "left",
                    vertical="top",
                    wrap_text=True,
                )
                cell.border = thin_border

    def finish_sheet(
        ws: Any,
        widths: list[float],
        *,
        freeze: str = "A4",
        landscape: bool = True,
    ) -> None:
        ws.freeze_panes = freeze
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = (
            f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
            if ws.max_row >= 3
            else None
        )
        for index, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(index)].width = width
        ws.page_setup.orientation = "landscape" if landscape else "portrait"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = "3:3"
        ws.oddFooter.center.text = (
            "Seller.pro.uz · Uzum API ma’lumotlari"
            if uz
            else "Seller.pro.uz · данные Uzum API"
        )
        ws.oddFooter.right.text = "Стр. &P / &N"

    wb = Workbook()

    # 1. One-page summary.
    ws = wb.active
    ws.title = "Xulosa" if uz else "Сводка"
    plain_title(
        ws,
        "Seller.pro.uz · 30 kunlik hisobot"
        if uz
        else "Seller.pro.uz · Отчёт за 30 дней",
        4,
    )
    plain_header(
        ws,
        3,
        ["Ko‘rsatkich", "Qiymat", "Nimani anglatadi", "Manba"]
        if uz
        else ["Показатель", "Значение", "Что означает", "Источник"],
    )
    period_30 = next(
        (item for item in periods if str(item.get("key")) == "30d"),
        {},
    )
    declared_result_available = bool(
        business.get(
            "result_available",
            business.get("net_profit") is not None,
        )
    )
    payout_value = confirmed_metric(
        period_30,
        "payout_total",
        "payout_complete",
    )
    cost_value = (
        float(business["cost_total"])
        if business.get("cost_total") is not None
        else None
    )
    tax_value = (
        float(business["tax_expense"])
        if business.get("tax_expense") is not None
        else None
    )
    uzum_expense_value = (
        float(business["uzum_expense_total"])
        if business.get("uzum_expense_total") is not None
        and business.get("uzum_expenses_available")
        else None
    )
    external_expense_value = (
        float(business["external_expense_total"])
        if business.get("external_expense_total") is not None
        else None
    )
    net_profit_value = (
        float(business["net_profit"])
        if business.get("net_profit") is not None
        else None
    )
    result_components = (
        payout_value,
        cost_value,
        tax_value,
        uzum_expense_value,
        external_expense_value,
    )
    calculated_result = (
        float(payout_value)
        - float(cost_value)
        - float(tax_value)
        - float(uzum_expense_value)
        - float(external_expense_value)
        if all(value is not None for value in result_components)
        else None
    )
    result_available = bool(
        declared_result_available
        and net_profit_value is not None
        and calculated_result is not None
        and abs(net_profit_value - calculated_result) <= 0.01
    )
    summary_rows = [
        (
            "Buyurtmalar" if uz else "Заказы",
            int(period_30.get("orders") or 0)
            if bool(
                period_30.get(
                    "orders_complete",
                    period_30.get("orders") is not None,
                )
            )
            else None,
            "Davrdagi buyurtmalar soni" if uz else "Количество заказов за период",
            "Finance API",
        ),
        (
            "Sotilgan birliklar" if uz else "Продано, шт.",
            float(period_30.get("units") or 0),
            "Bekor va qaytarishsiz" if uz else "Без отмен и возвратов",
            "Finance API",
        ),
        (
            "Tushum" if uz else "Выручка",
            confirmed_metric(
                period_30,
                "revenue",
                "revenue_complete",
            ),
            "Xarajatlarni ayrishdan oldin" if uz else "До вычета расходов",
            "Finance API",
        ),
        (
            "To‘lovga" if uz else "К выплате",
            payout_value,
            "Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum",
            "Finance API",
        ),
        (
            "Tannarx" if uz else "Себестоимость",
            cost_value if result_available else None,
            "Faqat Uzum purchasePrice" if uz else "Только Uzum purchasePrice",
            "Products API",
        ),
        (
            "Soliq" if uz else "Налог",
            tax_value if result_available else None,
            f"{float(business.get('tax_percent') or 0):.2f}% tushumdan"
            if uz
            else f"{float(business.get('tax_percent') or 0):.2f}% от выручки",
            "Sozlamalar" if uz else "Настройки",
        ),
        (
            "Uzum xarajatlari" if uz else "Доп. расходы Uzum",
            uzum_expense_value if result_available else None,
            "Qaytarishlar hisobga olingan" if uz else "С учётом возвратов расходов",
            "Expenses API",
        ),
        (
            "Tashqi xarajatlar" if uz else "Внешние расходы",
            external_expense_value if result_available else None,
            "Reklama va boshqa xarajatlar" if uz else "Реклама и прочие расходы",
            "Sozlamalar" if uz else "Настройки",
        ),
    ]
    for row in summary_rows:
        ws.append(row)
    result_row = ws.max_row + 1
    ws.cell(
        result_row,
        1,
        "Natija" if uz and result_available else
        "Ma’lumot vaqtincha mavjud emas" if uz else
        "Результат" if result_available else
        "Данные временно недоступны",
    )
    ws.cell(
        result_row,
        2,
        "=B7-B8-B9-B10-B11" if result_available else None,
    )
    ws.cell(
        result_row,
        3,
        "Tasdiqlangan manbalardan yagona hisob"
        if uz and result_available
        else "To‘liq tannarx, to‘lov yoki xarajat tasdiqlanmagan"
        if uz
        else "Единый расчёт из подтверждённых источников"
        if result_available
        else "Не подтверждён полный набор себестоимости, выплаты или расходов",
    )
    ws.cell(result_row, 4, "Hisob" if uz else "Расчёт")
    plain_rows(ws, 4, result_row, center_columns={2})
    for row_number in range(4, result_row + 1):
        ws.cell(row_number, 2).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[result_row]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [26, 20, 48, 20], freeze="A4", landscape=False)

    # 2. Sales ledger. Variant is shown only when it differs from product title.
    ws = wb.create_sheet("Savdo" if uz else "Продажи")
    plain_title(ws, "30 kunlik savdo" if uz else "Продажи за 30 дней", 10)
    plain_header(
        ws,
        3,
        [
            "Sana", "Holat", "Buyurtma", "Tovar nomi", "Variant",
            "Soni", "Tushum", "Komissiya", "Logistika", "To‘lov",
        ]
        if uz
        else [
            "Дата", "Статус", "Заказ", "Название товара", "Вариант",
            "Кол-во", "Выручка", "Комиссия", "Логистика", "К выплате",
        ],
    )
    for item in sales:
        title = str(item.get("title") or "—").strip()
        variant = str(item.get("sku") or "").strip()
        if variant.casefold() == title.casefold() or variant in {"", "-", "—"}:
            variant = ""
        ws.append([
            item.get("date").strftime("%d.%m.%Y %H:%M")
            if isinstance(item.get("date"), datetime)
            else str(item.get("date") or ""),
            _kind_label(str(item.get("kind") or ""), lang),
            str(item.get("order_id") or ""),
            title,
            variant,
            item.get("qty"),
            item.get("revenue"),
            item.get("commission"),
            item.get("logistics"),
            item.get("payout"),
        ])
    if not sales:
        ws.append([
            "—",
            "Savdo yo‘q" if uz else "Нет продаж",
            "",
            "—",
            "",
            0,
            0,
            0,
            0,
            0,
        ])
    sales_total = ws.max_row + 1
    ws.cell(sales_total, 1, "Umumiy" if uz else "Итого")
    quantity_values = [item.get("qty") for item in sales]
    ws.cell(
        sales_total,
        6,
        sum(float(value) for value in quantity_values)
        if quantity_values and all(value is not None for value in quantity_values)
        else 0.0
        if not sales
        else None,
    )
    revenue_values = [item.get("revenue") for item in sales]
    ws.cell(
        sales_total,
        7,
        sum(float(value) for value in revenue_values)
        if revenue_values and all(value is not None for value in revenue_values)
        else 0.0
        if not sales
        else None,
    )
    for column, field in ((8, "commission"), (9, "logistics"), (10, "payout")):
        values = [item.get(field) for item in sales]
        ws.cell(
            sales_total,
            column,
            sum(float(value) for value in values)
            if values and all(value is not None for value in values)
            else 0.0
            if not sales
            else None,
        )
    plain_rows(ws, 4, sales_total, center_columns={1, 2, 3, 6})
    for row_number in range(4, sales_total + 1):
        if isinstance(ws.cell(row_number, 1).value, datetime):
            ws.cell(row_number, 1).number_format = "dd.mm.yyyy hh:mm"
        for column in (7, 8, 9, 10):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[sales_total]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [18, 16, 20, 52, 26, 10, 16, 16, 16, 16])

    # 3. Product profitability.
    ws = wb.create_sheet("Tovarlar" if uz else "Товары")
    plain_title(ws, "Tovarlar bo‘yicha natija" if uz else "Результат по товарам", 8)
    plain_header(
        ws,
        3,
        [
            "Tovar nomi", "Variant", "Soni", "Tushum", "To‘lov",
            "Tannarx", "Soliq", "Foyda",
        ]
        if uz
        else [
            "Название товара", "Вариант", "Кол-во", "Выручка", "К выплате",
            "Себестоимость", "Налог", "Прибыль товара",
        ],
    )
    for item in products:
        title = str(item.get("title") or "—").strip()
        variant = str(item.get("sku") or "").strip()
        if variant.casefold() == title.casefold() or variant in {"", "-", "—"}:
            variant = ""
        ws.append([
            title,
            variant,
            float(item.get("qty") or 0),
            item.get("revenue"),
            item.get("payout"),
            (
                item.get("cost_total")
                if float(item.get("missing_cost_qty") or 0) <= 0
                else None
            ),
            item.get("tax_expense"),
            item.get("net_profit"),
        ])
    if not products:
        ws.append(["Savdo yo‘q" if uz else "Нет продаж", "", 0, 0, 0, None, 0, None])
    product_total = ws.max_row + 1
    ws.cell(product_total, 1, "Umumiy" if uz else "Итого")
    product_fields = {
        3: ("qty", lambda item: item.get("qty") is not None),
        4: ("revenue", lambda item: item.get("revenue") is not None),
        5: ("payout", lambda item: item.get("payout") is not None),
        6: (
            "cost_total",
            lambda item: (
                item.get("cost_total") is not None
                and float(item.get("missing_cost_qty") or 0) <= 0
            ),
        ),
        7: ("tax_expense", lambda item: item.get("tax_expense") is not None),
        8: ("net_profit", lambda item: item.get("net_profit") is not None),
    }
    for column, (field, is_known) in product_fields.items():
        values = [item.get(field) for item in products]
        ws.cell(
            product_total,
            column,
            sum(float(value or 0) for value in values)
            if products and all(is_known(item) for item in products)
            else 0.0
            if not products and column in {3, 4, 7}
            else None,
        )
    plain_rows(ws, 4, product_total, center_columns={3})
    for row_number in range(4, product_total + 1):
        for column in range(4, 9):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[product_total]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [58, 28, 10, 17, 17, 17, 17, 17])

    # 4. Stock, one clear row per Uzum product/variant.
    ws = wb.create_sheet("Ombor" if uz else "Склад")
    plain_title(
        ws,
        "Jismoniy va sotuvga mavjud qoldiq"
        if uz
        else "Физический и доступный остаток",
        11,
    )
    plain_header(
        ws,
        3,
        [
            "Tovar nomi", "Variant", "FBO omborda", "FBS omborda",
            "Jami omborda", "Sotuvga", "Mavjud emas", "7 kunda sotildi",
            "Kun qoldi", "Holat", "Nima qilish",
        ]
        if uz
        else [
            "Название товара", "Вариант", "FBO физически", "FBS физически",
            "Всего на складе", "Доступно к продаже", "Недоступно",
            "Продано за 7 дней", "Хватит на дней", "Статус", "Что сделать",
        ],
    )
    for item in stock:
        title = str(item.get("title") or "—").strip()
        variant = str(item.get("sku") or "").strip()
        if variant.casefold() == title.casefold() or variant in {"", "-", "—"}:
            variant = ""
        physical_total = item.get("physical_total")
        sellable_total = item.get("sellable_total")
        unavailable_total = item.get("unavailable_total")
        availability = (
            item.get("availability_uz")
            if uz
            else item.get("availability_ru")
        )
        if not availability:
            availability = (
                "Ma’lumot vaqtincha mavjud emas"
                if uz and unavailable_total is None
                else "Данные временно недоступны"
                if unavailable_total is None
                else
                "Sotuvga mavjud"
                if uz and float(unavailable_total or 0) <= 0
                else "Доступен к продаже"
                if float(unavailable_total or 0) <= 0
                else "Sotuvga qisman mavjud"
                if uz
                else "Частично доступен"
            )
        ws.append([
            title,
            variant,
            item.get("fbo"),
            item.get("fbs"),
            physical_total,
            sellable_total,
            unavailable_total,
            item.get("sold_7"),
            item.get("days_left"),
            availability,
            item.get("action_uz") if uz else item.get("action_ru"),
        ])
    if not stock:
        ws.append([
            "Omborda qoldiq yo‘q" if uz else "Остатков на складе нет",
            "",
            0,
            0,
            0,
            0,
            0,
            0,
            None,
            "—",
            "Keyinroq qayta tekshiring" if uz else "Повторите проверку позже",
        ])
    stock_total = ws.max_row + 1
    ws.cell(stock_total, 1, "Umumiy" if uz else "Итого")
    stock_fields = {
        3: "fbo",
        4: "fbs",
        5: "physical_total",
        6: "sellable_total",
        7: "unavailable_total",
        8: "sold_7",
    }
    for column, field in stock_fields.items():
        values = [item.get(field) for item in stock]
        ws.cell(
            stock_total,
            column,
            sum(float(value) for value in values)
            if values and all(value is not None for value in values)
            else 0.0
            if not stock
            else None,
        )
    plain_rows(ws, 4, stock_total, center_columns={3, 4, 5, 6, 7, 8, 9})
    for cell in ws[stock_total]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [52, 25, 14, 14, 16, 17, 15, 16, 14, 24, 44])

    # 5. Problems are kept separate so unlike sums are never added together.
    ws = wb.create_sheet("Muammolar" if uz else "Проблемы")
    plain_title(
        ws,
        "Tekshirish kerak" if uz else "Что требует проверки",
        6,
    )
    plain_header(
        ws,
        3,
        ["Muhimlik", "Bo‘lim", "Tovar nomi", "Muammo", "Nima qilish", "Manba"]
        if uz
        else ["Важность", "Раздел", "Название товара", "Проблема", "Что сделать", "Источник"],
    )
    for item in actions:
        ws.append([
            _priority_label(str(item.get("priority") or ""), lang),
            item.get("category_uz") if uz else item.get("category_ru"),
            item.get("title"),
            item.get("problem_uz") if uz else item.get("problem_ru"),
            item.get("recommendation_uz") if uz else item.get("recommendation_ru"),
            item.get("source"),
        ])
    if not actions:
        ws.append([
            "—",
            "—",
            "—",
            (
                "Tekshirilgan bo‘limlarda faol muammo topilmadi"
                if uz and loss_data_available
                else "Tekshirilgan bo‘limlarda muammo topilmadi; yo‘qotishlar tekshirilmadi"
                if uz
                else "В проверенных разделах активных проблем не найдено"
                if loss_data_available
                else "В проверенных разделах проблем не найдено; потери не проверены"
            ),
            "—",
            "Uzum API",
        ])
    plain_rows(ws, 4, ws.max_row, center_columns={1})
    finish_sheet(ws, [15, 22, 48, 48, 52, 22])

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(output)
    wb.close()
    return output
