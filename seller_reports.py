from __future__ import annotations

import math
import tempfile
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_FLOOR, ROUND_HALF_UP
from html import escape as xml_escape
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.pdf_support import resolve_pdf_font_paths
from app.security import excel_safe_data
from app.stock_availability import (
    stock_availability_label,
    stock_physical_quantity,
    stock_sellable_quantity,
)


NAVY = "4F4F4F"
PURPLE = "5B6065"
BLUE = "5B6065"
PALE_BLUE = "F2F2F2"
PALE_GRAY = "F2F2F2"
GREEN = "4F4F4F"
RED = "4F4F4F"
WHITE = "FFFFFF"
GRID = Side(style="thin", color="D9E2EA")


def _num(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def _money(value: Any) -> str:
    number = _num(value)
    return "—" if number is None else f"{number:,.0f}".replace(",", " ")


def _signed_money(value: Any, sign: str) -> str:
    number = max(0.0, float(_num(value) or 0))
    return _money(0) if number <= 0 else f"{sign} {_money(number)}"


def _qty(value: Any) -> int:
    number = _num(value)
    return max(0, int(number or 0))


def _clean(value: Any) -> str:
    return " ".join(str(value or "").split())


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        number = float(value)
        if math.isfinite(number) and number.is_integer():
            return str(int(number))
    text = _clean(value)
    if text.endswith(".0"):
        try:
            number = float(text)
            if number.is_integer():
                return str(int(number))
        except ValueError:
            pass
    return text


def _date_label(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return _clean(value) or "—"


def _resolve_output(output: str | Path | None, prefix: str, suffix: str) -> Path:
    if output is None:
        handle = tempfile.NamedTemporaryFile(prefix=prefix, suffix=suffix, delete=False)
        handle.close()
        return Path(handle.name)
    path = Path(output)
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def prepare_stock_product_rows(
    stock_rows: Iterable[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Aggregate SKU-level stock into seller-facing product rows.

    Uzum returns current stock per SKU (for example, one row per size or
    colour).  The stock screen is easier to understand when those variants are
    grouped under the product card name while the quantities remain exact.
    """

    products: dict[str, dict[str, Any]] = {}
    for index, source in enumerate(stock_rows):
        if not isinstance(source, dict):
            continue

        product_id = _identifier(source.get("product_id") or source.get("productId"))
        product_title = _clean(
            source.get("product_title")
            or source.get("productTitle")
        )
        if not product_title or product_title in {"-", "—"}:
            product_title = "—"

        group_key = (
            f"product:{product_id}"
            if product_id
            else f"title:{product_title.casefold()}"
            if product_title != "—"
            else f"row:{index}"
        )
        entry = products.setdefault(
            group_key,
            {
                "product_id": product_id,
                "title": product_title,
                "variant_count": 0,
                "fbo": 0.0,
                "fbs": 0.0,
                "total": 0.0,
                "sellable_fbo": 0.0,
                "sellable_fbs": 0.0,
                "sellable_total": 0.0,
                "unavailable_fbo": 0.0,
                "unavailable_fbs": 0.0,
                "unavailable_total": 0.0,
                "price_min": None,
                "price_max": None,
                "_variants": set(),
                "_availability_states": set(),
            },
        )

        variant_value = (
            source.get("sku_id")
            or source.get("barcode")
            or source.get("seller_item_code")
            or source.get("sku_full_title")
            or source.get("sku_title")
            or f"row:{index}"
        )
        variant_key = _clean(variant_value).casefold() or f"row:{index}"
        variants = entry["_variants"]
        if variant_key in variants:
            # ``load_sku_rows`` normally removes these duplicates already.
            # Keeping this guard here makes standalone report generation safe.
            continue
        variants.add(variant_key)

        fbo_value = _num(source.get("physical_fbo"))
        if fbo_value is None:
            fbo_value = _num(source.get("fbo"))
        fbs_value = _num(source.get("physical_fbs"))
        if fbs_value is None:
            fbs_value = _num(source.get("fbs"))
        fbo = stock_physical_quantity(source, "fbo")
        fbs = stock_physical_quantity(source, "fbs")
        if fbo_value is None and fbs_value is None:
            total = stock_physical_quantity(source, "total")
        else:
            total = fbo + fbs
        has_availability_contract = any(
            key in source
            for key in (
                "availability_state",
                "sale_eligible",
                "sellable_total",
            )
        )
        if has_availability_contract:
            sellable_fbo = stock_sellable_quantity(source, "fbo")
            sellable_fbs = stock_sellable_quantity(source, "fbs")
            sellable_total = stock_sellable_quantity(source, "total")
            availability_state = str(
                source.get("availability_state") or "unknown"
            )
        else:
            # Compatibility for standalone report callers that predate the
            # availability contract: their totals were already sellable.
            sellable_fbo = fbo
            sellable_fbs = fbs
            sellable_total = total
            availability_state = "sellable"

        entry["fbo"] = float(entry["fbo"]) + fbo
        entry["fbs"] = float(entry["fbs"]) + fbs
        entry["total"] = float(entry["total"]) + total
        entry["sellable_fbo"] = float(entry["sellable_fbo"]) + sellable_fbo
        entry["sellable_fbs"] = float(entry["sellable_fbs"]) + sellable_fbs
        entry["sellable_total"] = float(entry["sellable_total"]) + sellable_total
        entry["unavailable_fbo"] = float(entry["unavailable_fbo"]) + max(
            0.0,
            fbo - sellable_fbo,
        )
        entry["unavailable_fbs"] = float(entry["unavailable_fbs"]) + max(
            0.0,
            fbs - sellable_fbs,
        )
        entry["unavailable_total"] = float(entry["unavailable_total"]) + max(
            0.0,
            total - sellable_total,
        )
        entry["_availability_states"].add(availability_state)

        price = _num(source.get("price"))
        if price is not None and price > 0:
            current_min = _num(entry.get("price_min"))
            current_max = _num(entry.get("price_max"))
            entry["price_min"] = price if current_min is None else min(current_min, price)
            entry["price_max"] = price if current_max is None else max(current_max, price)

    result: list[dict[str, Any]] = []
    for entry in products.values():
        variants = entry.pop("_variants")
        states = entry.pop("_availability_states")
        entry["variant_count"] = len(variants)
        entry["availability_states"] = sorted(states)
        entry["availability_state"] = (
            "sellable"
            if states == {"sellable"}
            else "mixed"
            if "sellable" in states
            else next(
                (
                    state
                    for state in (
                        "blocked",
                        "archived",
                        "moderation",
                        "inactive",
                        "unknown",
                    )
                    if state in states
                ),
                "unknown",
            )
        )
        result.append(entry)
    result.sort(
        key=lambda item: (
            0 if float(item.get("unavailable_total") or 0.0) > 0 else 1,
            -float(item.get("unavailable_total") or 0.0),
            -float(item.get("sellable_total") or 0.0),
            str(item.get("title") or "").casefold(),
        )
    )
    return result


def prepare_compensation_rows(
    stock_rows: Iterable[dict[str, Any]],
    *,
    kind: str,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Build claim rows only from documented Uzum catalog values.

    Compensation is calculated as the current product value less the exact
    marketplace commission.  We calculate it only when both the sale price and
    exact SKU commission are present.  A commission range is never guessed.
    """

    normalized_kind = str(kind).strip().lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    quantity_field = "missing" if normalized_kind == "loss" else "defected"
    rows: list[dict[str, Any]] = []
    missing_compensation = 0
    total_qty = 0
    total_value = 0

    for source in stock_rows:
        qty = _qty(source.get(quantity_field))
        if qty <= 0:
            continue
        price = _num(source.get("price"))
        commission = _num(source.get("commission"))
        compensation: int | None = None
        compensation_exact: Decimal | None = None
        if (
            price is not None
            and price > 0
            and commission is not None
            and 0 <= commission <= 100
        ):
            try:
                price_decimal = Decimal(str(price))
                commission_decimal = Decimal(str(commission))
                compensation_exact = max(
                    Decimal("0"),
                    price_decimal
                    * (Decimal("100") - commission_decimal)
                    / Decimal("100"),
                )
                # Uzum claims are denominated in whole sums.  Keep the shown
                # per-unit value conservative (never round it above the exact
                # value), while rounding the exact line total once.  This also
                # preserves a half-sum across multiple units, as in the shop
                # 41000 control report: 143713 x 2 -> 287427.
                compensation = int(
                    compensation_exact.to_integral_value(rounding=ROUND_FLOOR)
                )
            except (InvalidOperation, TypeError, ValueError, ZeroDivisionError):
                compensation_exact = None
                compensation = None
                missing_compensation += 1
        else:
            missing_compensation += 1

        total = (
            int(
                (compensation_exact * qty).to_integral_value(
                    rounding=ROUND_HALF_UP
                )
            )
            if compensation_exact is not None
            else None
        )
        total_qty += qty
        if total is not None:
            total_value += total
        rows.append(
            {
                "product_id": _identifier(source.get("product_id")),
                "title": _clean(
                    source.get("product_title")
                    or source.get("productTitle")
                    or "—"
                ),
                "sku": _clean(
                    source.get("seller_item_code")
                    or source.get("sku_full_title")
                    or source.get("sku_title")
                    or source.get("sku_id")
                ),
                "sku_id": _identifier(source.get("sku_id")),
                "barcode": _identifier(source.get("barcode")),
                "price": price,
                "commission_percent": commission,
                "compensation": compensation,
                "compensation_exact": (
                    float(compensation_exact)
                    if compensation_exact is not None
                    else None
                ),
                "quantity": qty,
                "total": total,
            }
        )

    rows.sort(key=lambda item: (-int(item["quantity"]), str(item["title"]).lower()))
    return rows, {
        "kind": normalized_kind,
        "rows": len(rows),
        "quantity": total_qty,
        "known_total": total_value,
        "missing_compensation": missing_compensation,
        "complete": missing_compensation == 0,
    }


def _style_report_sheet(ws, *, widths: list[float], freeze: str = "A4") -> None:
    ws.freeze_panes = freeze
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.outlinePr.summaryBelow = True


def _daily_bridge_values(
    payload: dict[str, Any],
    products: list[dict[str, Any]],
) -> dict[str, float]:
    """Return one internally consistent basis for the daily profit bridge."""
    known_products = [
        item
        for item in products
        if item.get("cost_per_unit") is not None
        and float(item.get("known_cost_qty") or item.get("qty") or 0) > 0
    ]
    known_revenue = sum(
        float(
            item.get("known_revenue")
            if item.get("known_revenue") is not None
            else item.get("revenue") or 0
        )
        for item in known_products
    )
    known_payout = sum(
        float(
            item.get("known_payout")
            if item.get("known_payout") is not None
            else item.get("payout") or 0
        )
        for item in known_products
    )
    known_commission = sum(
        float(
            item.get("known_commission")
            if item.get("known_commission") is not None
            else item.get("commission") or 0
        )
        for item in known_products
    )
    known_logistics = sum(
        float(
            item.get("known_logistics")
            if item.get("known_logistics") is not None
            else item.get("logistics") or 0
        )
        for item in known_products
    )
    known_cost = sum(float(item.get("cost_total") or 0) for item in known_products)
    known_tax = sum(
        float(
            item.get("known_tax_expense")
            if item.get("known_tax_expense") is not None
            else item.get("tax_expense") or 0
        )
        for item in known_products
    )

    business = dict(payload.get("business") or {})
    revenue = float(business.get("calculation_revenue", known_revenue) or 0)
    payout = float(business.get("calculation_payout", known_payout) or 0)
    commission = float(
        business.get("calculation_commission", known_commission) or 0
    )
    logistics = float(business.get("calculation_logistics", known_logistics) or 0)
    residual = revenue - payout - commission - logistics
    other_payout = float(
        business.get("other_payout_deductions", max(0.0, residual)) or 0
    )
    payout_adjustment = float(
        business.get("payout_adjustment", max(0.0, -residual)) or 0
    )
    cost = float(business.get("cost_total", known_cost) or 0)
    tax = float(business.get("tax_expense", known_tax) or 0)
    deductions = max(0.0, float(payload.get("additional_expenses") or 0))
    refunds = max(0.0, float(payload.get("refunds") or 0))
    external = max(0.0, float(payload.get("external_expenses") or 0))
    profit_before_tax = payout - cost
    product_profit = profit_before_tax - tax
    final = product_profit - deductions + refunds - external
    return {
        "revenue": revenue,
        "commission": commission,
        "logistics": logistics,
        "other_payout": other_payout,
        "payout_adjustment": payout_adjustment,
        "payout": payout,
        "cost": cost,
        "profit_before_tax": profit_before_tax,
        "tax": tax,
        "product_profit": product_profit,
        "deductions": deductions,
        "refunds": refunds,
        "external": external,
        "final": final,
    }


def build_daily_finance_workbook(
    payload: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "uz",
) -> Path:
    payload = excel_safe_data(payload)
    path = _resolve_output(output, "sellerpro_daily_", ".xlsx")
    uz = str(lang).lower() == "uz"
    products = list(payload.get("products") or [])
    report_date = _date_label(payload.get("date"))
    shop_label = _clean(payload.get("shop_label") or payload.get("shop_id") or "—")
    bridge = _daily_bridge_values(payload, products)
    complete = bool(payload.get("complete"))
    coverage = float(payload.get("cost_coverage") or 0) * 100
    accepted = dict(payload.get("accepted") or {})
    issued = dict(payload.get("issued") or {})
    schemes = dict(payload.get("schemes") or {})
    expenses = sorted(
        (payload.get("expense_names") or {}).items(),
        key=lambda pair: abs(float(pair[1] or 0)),
        reverse=True,
    )
    result_label = (
        "Yakuniy sof foyda"
        if uz and complete
        else "Ma’lum ma’lumotlar bo‘yicha natija"
        if uz
        else "Итоговая чистая прибыль"
        if complete
        else "Результат по известным данным"
    )
    money_format = '#,##0;[Red]-#,##0;–'
    percent_format = '0.0%;[Red]-0.0%;–'

    wb = Workbook()
    ws = wb.active
    ws.title = "Xulosa" if uz else "Сводка"
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:D1")
    ws["A1"] = "Seller.pro.uz · Kunlik hisobot" if uz else "Seller.pro.uz · Дневной отчёт"
    ws["A1"].font = Font(name="Arial", size=17, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 34
    ws.merge_cells("A2:D2")
    ws["A2"] = (
        f"Sana: {report_date} · Do‘kon: {shop_label} · Valyuta: so‘m"
        if uz
        else f"Дата: {report_date} · Магазин: {shop_label} · Валюта: сум"
    )
    ws["A2"].font = Font(name="Arial", size=10, color="566573")
    ws["A2"].alignment = Alignment(vertical="center")

    def section_title(row: int, text: str) -> None:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        cell = ws.cell(row, 1, text)
        cell.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[row].height = 23

    section_title(4, "Kun yakuni" if uz else "Главное за день")
    kpis = [
        ("Qabul qilingan buyurtmalar" if uz else "Принято заказов", int(accepted.get("orders") or 0)),
        ("Sotilgan tovarlar" if uz else "Продано товаров", float(accepted.get("units") or 0)),
        ("Tushum" if uz else "Выручка", bridge["revenue"]),
        ("To‘lovga" if uz else "К выплате", bridge["payout"]),
        (result_label, "=B24"),
        ("ROI", '=IFERROR(B24/-B17,"")'),
    ]
    for index, (label, value) in enumerate(kpis):
        row = 5 + index // 2
        label_col = 1 if index % 2 == 0 else 3
        value_col = label_col + 1
        ws.cell(row, label_col, label)
        ws.cell(row, value_col, value)
        ws.cell(row, label_col).font = Font(name="Arial", size=9, bold=True, color="566573")
        ws.cell(row, value_col).font = Font(name="Arial", size=11, bold=True, color=NAVY)
        ws.cell(row, label_col).fill = PatternFill("solid", fgColor=PALE_GRAY)
        ws.cell(row, value_col).fill = PatternFill("solid", fgColor=PALE_BLUE)
        for column in (label_col, value_col):
            ws.cell(row, column).border = Border(bottom=GRID)
            ws.cell(row, column).alignment = Alignment(vertical="center", wrap_text=True)
        ws.cell(row, value_col).alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[row].height = 29
    for cell in (ws["B6"], ws["D6"], ws["B7"]):
        cell.number_format = money_format
    ws["D7"].number_format = percent_format
    final_fill = "E2F0D9" if bridge["final"] >= 0 else "FCE4D6"
    final_color = GREEN if bridge["final"] >= 0 else RED
    ws["B7"].fill = PatternFill("solid", fgColor=final_fill)
    ws["B7"].font = Font(name="Arial", size=12, bold=True, color=final_color)

    section_title(9, "Natija qanday hisoblandi" if uz else "Как получился итог")
    bridge_headers = (
        ["Qadam", "Summa", "Izoh", ""]
        if uz
        else ["Шаг", "Сумма", "Что означает", ""]
    )
    for column, value in enumerate(bridge_headers, start=1):
        ws.cell(10, column, value)
        ws.cell(10, column).font = Font(name="Arial", size=9, bold=True, color="333333")
        ws.cell(10, column).fill = PatternFill("solid", fgColor=PALE_GRAY)
        ws.cell(10, column).border = Border(bottom=GRID)
        ws.cell(10, column).alignment = Alignment(vertical="center")
    ws.merge_cells("C10:D10")

    bridge_rows = [
        ("1. Tushum" if uz else "1. Выручка", bridge["revenue"], "Sotilgan tovarlar narxi" if uz else "Цена проданных товаров", False),
        ("2. − Uzum komissiyasi" if uz else "2. − Комиссия Uzum", -bridge["commission"], "To‘lov summasida allaqachon hisobga olingan" if uz else "Уже учтена в сумме «К выплате»", False),
        ("3. − Logistika" if uz else "3. − Логистика", -bridge["logistics"], "To‘lov summasida allaqachon hisobga olingan" if uz else "Уже учтена в сумме «К выплате»", False),
        ("4. − Boshqa ushlanmalar" if uz else "4. − Другие удержания", -bridge["other_payout"], "To‘lov ichidagi boshqa ushlanmalar" if uz else "Другие удержания внутри выплаты", False),
        ("5. + To‘lov tuzatishi" if uz else "5. + Корректировка выплаты", bridge["payout_adjustment"], "Uzum bergan to‘lov bilan farq" if uz else "Разница с фактической выплатой Uzum", False),
        ("To‘lovga" if uz else "К выплате", "=SUM(B11:B15)", "Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum", True),
        ("6. − Tannarx" if uz else "6. − Себестоимость", -bridge["cost"], "Uzum purchasePrice qiymati" if uz else "Закупочная стоимость из Uzum purchasePrice", False),
        ("Soliqdan oldingi foyda" if uz else "Прибыль до налога", "=SUM(B16:B17)", "To‘lov minus tannarx" if uz else "К выплате минус себестоимость", True),
        ("7. − Soliq" if uz else "7. − Налог", -bridge["tax"], "Bot sozlamalaridagi stavka" if uz else "По ставке из настроек бота", False),
        ("Tovarlar foydasi" if uz else "Прибыль товаров", "=SUM(B18:B19)", "Qo‘shimcha xarajatlardan oldin" if uz else "До дополнительных расходов", True),
        ("8. − Uzum qo‘shimcha xarajatlari" if uz else "8. − Доп. расходы Uzum", -bridge["deductions"], "Saqlash, reklama va boshqa xizmatlar" if uz else "Хранение, продвижение и другие услуги", False),
        ("9. + Uzum qaytargan mablag‘" if uz else "9. + Возвраты Uzum", bridge["refunds"], "Uzum qaytargan summa" if uz else "Средства, возвращённые Uzum", False),
        ("10. − Tashqi xarajatlar" if uz else "10. − Внешние расходы", -bridge["external"], "Uzumdan tashqaridagi qo‘lda kiritilgan xarajatlar" if uz else "Расходы вне Uzum, добавленные вручную", False),
        (result_label, "=SUM(B20:B23)", "Barcha ma’lum xarajatlardan keyin" if uz else "После всех известных расходов", True),
    ]
    for row, (label, value, explanation, subtotal) in enumerate(bridge_rows, start=11):
        ws.cell(row, 1, label)
        ws.cell(row, 2, value)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        ws.cell(row, 3, explanation)
        ws.cell(row, 1).font = Font(name="Arial", size=9, bold=subtotal)
        ws.cell(row, 2).font = Font(name="Arial", size=9, bold=subtotal)
        ws.cell(row, 3).font = Font(name="Arial", size=8.5, color="566573")
        ws.cell(row, 2).number_format = money_format
        ws.cell(row, 2).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row, 3).alignment = Alignment(vertical="center", wrap_text=True)
        if subtotal:
            for column in range(1, 5):
                ws.cell(row, column).fill = PatternFill("solid", fgColor=PALE_BLUE)
                ws.cell(row, column).border = Border(top=GRID, bottom=GRID)
        else:
            for column in range(1, 5):
                ws.cell(row, column).border = Border(bottom=GRID)
        ws.row_dimensions[row].height = 25
    ws["B24"].fill = PatternFill("solid", fgColor=final_fill)
    ws["B24"].font = Font(name="Arial", size=11, bold=True, color=final_color)

    ws.merge_cells("A26:D26")
    ws["A26"] = (
        f"Tannarx qamrovi: {coverage:.1f}%. Manba: Uzum purchasePrice. Yetishmagan qiymatlar nol bilan almashtirilmaydi."
        if uz
        else f"Покрытие себестоимостью: {coverage:.1f}%. Источник: Uzum purchasePrice. Отсутствующие значения не заменяются нулём."
    )
    ws["A26"].font = Font(name="Arial", size=8.5, italic=True, color="6B7280")
    ws["A26"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[26].height = 31

    section_title(28, "Buyurtmalar va sxemalar" if uz else "Заказы и схемы")
    operational_rows = [
        ("Berilgan buyurtmalar" if uz else "Выдано заказов", int(issued.get("orders") or 0), "Bekor qilingan buyurtmalar" if uz else "Отменено заказов", int(payload.get("cancellations") or 0)),
        ("FBO", int(schemes.get("FBO") or 0), "FBS", int(schemes.get("FBS") or 0)),
        ("DBS", int(schemes.get("DBS") or 0), "Uzum sxemani bermadi" if uz else "Схема не передана", int(schemes.get("UNKNOWN") or 0)),
    ]
    for row, values in enumerate(operational_rows, start=29):
        for column, value in enumerate(values, start=1):
            ws.cell(row, column, value)
            ws.cell(row, column).border = Border(bottom=GRID)
            ws.cell(row, column).alignment = Alignment(vertical="center", wrap_text=True)
            ws.cell(row, column).font = Font(name="Arial", size=9, bold=column in (1, 3), color="566573" if column in (1, 3) else NAVY)
        ws.cell(row, 2).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row, 4).alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[row].height = 24

    ws.column_dimensions["A"].width = 37
    ws.column_dimensions["B"].width = 19
    ws.column_dimensions["C"].width = 29
    ws.column_dimensions["D"].width = 27
    ws.freeze_panes = "A4"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = "A1:D31"
    ws.sheet_view.zoomScale = 90

    ws = wb.create_sheet("Tovarlar" if uz else "По товарам")
    ws.sheet_view.showGridLines = False
    headers = (
        ["Tovar nomi", "Sxema", "Soni", "Daromad", "Chiqarishga", "Tannarx", "Soliq", "Tovar foydasi", "ROI %"]
        if uz
        else ["Товар", "Схема", "Кол-во", "Выручка", "К выплате", "Себестоимость", "Налог", "Прибыль товара", "ROI %"]
    )

    ws.merge_cells("A1:I1")
    ws["A1"] = "Tovarlar bo‘yicha natija" if uz else "Результат по товарам"
    ws["A1"].font = Font(name="Arial", size=16, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 32
    ws.merge_cells("A2:I2")
    ws["A2"] = (
        f"Sana: {report_date} · Do‘kon: {shop_label}"
        if uz
        else f"Дата: {report_date} · Магазин: {shop_label}"
    )
    ws["A2"].font = Font(name="Arial", size=10, color="566573")

    for column, header in enumerate(headers, start=1):
        cell = ws.cell(4, column, header)
        cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=GRID)
    ws.row_dimensions[4].height = 30

    first_data_row = 5
    for row_index, product in enumerate(products, start=first_data_row):
        has_cost = product.get("cost_per_unit") is not None and float(product.get("known_cost_qty") or product.get("qty") or 0) > 0
        values = [
            _clean(product.get("title") or "—"),
            _clean(product.get("scheme") or "—"),
            _num(product.get("qty")) or 0,
            _num(product.get("revenue")) or 0,
            _num(product.get("payout")) or 0,
            _num(product.get("cost_total")) if has_cost else None,
            _num(product.get("tax_expense")) or 0,
            None,
            None,
        ]
        for column, value in enumerate(values, start=1):
            cell = ws.cell(row_index, column, value)
            cell.font = Font(name="Arial", size=8.5)
            cell.fill = PatternFill("solid", fgColor=WHITE if row_index % 2 == 0 else PALE_BLUE)
            cell.alignment = Alignment(
                horizontal="left" if column == 1 else "center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = Border(bottom=GRID)
        if values[5] is not None:
            ws.cell(row_index, 8, f"=E{row_index}-F{row_index}-G{row_index}")
            ws.cell(row_index, 9, f'=IFERROR(H{row_index}/F{row_index},"")')
        ws.row_dimensions[row_index].height = 31

    if products:
        last_data_row = first_data_row + len(products) - 1
        total_row = last_data_row + 1
        ws.cell(total_row, 1, "Umumiy:" if uz else "Итого:")
        for column in range(3, 9):
            letter = get_column_letter(column)
            ws.cell(total_row, column, f"=SUM({letter}{first_data_row}:{letter}{last_data_row})")
        ws.cell(total_row, 9, f'=IFERROR(H{total_row}/F{total_row},"")')
        for cell in ws[total_row]:
            cell.font = Font(name="Arial", size=9, bold=True)
            cell.fill = PatternFill("solid", fgColor=PALE_GRAY)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(top=GRID, bottom=GRID)
        note_row = total_row + 2
        ws.auto_filter.ref = f"A4:I{last_data_row}"
        ws.conditional_formatting.add(
            f"H{first_data_row}:H{last_data_row}",
            CellIsRule(operator="lessThan", formula=["0"], font=Font(color=RED), fill=PatternFill("solid", fgColor="FCE4D6")),
        )
        ws.conditional_formatting.add(
            f"I{first_data_row}:I{last_data_row}",
            CellIsRule(operator="lessThan", formula=["0"], font=Font(color=RED), fill=PatternFill("solid", fgColor="FCE4D6")),
        )
    else:
        last_data_row = 4
        total_row = 4
        note_row = 8
        ws.merge_cells("A5:I7")
        ws["A5"] = (
            "Tanlangan sana uchun savdo topilmadi. Agar savdo Uzum kabinetida endi paydo bo‘lgan bo‘lsa, u hisobotda biroz keyin ko‘rinishi mumkin."
            if uz
            else "За выбранную дату продажи не найдены. Если продажа только появилась в кабинете Uzum, она может отобразиться в отчёте немного позже."
        )
        ws["A5"].font = Font(name="Arial", size=11, bold=True, color="566573")
        ws["A5"].fill = PatternFill("solid", fgColor=PALE_BLUE)
        ws["A5"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=9)
    ws.cell(note_row, 1, (
        "Tovar foydasi faqat to‘lov, tannarx va soliqni hisobga oladi. Uzum qo‘shimcha xarajatlari va qaytarishlar «Xulosa» varag‘idagi yakuniy natijada ko‘rsatilgan."
        if uz
        else "Прибыль товара учитывает выплату, себестоимость и налог. Дополнительные расходы и возвраты Uzum входят в итог на листе «Сводка»."
    ))
    ws.cell(note_row, 1).font = Font(name="Arial", size=8.5, italic=True, color="6B7280")
    ws.cell(note_row, 1).alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[note_row].height = 31
    for column in ("D", "E", "F", "G", "H"):
        for cell in ws[column][first_data_row - 1 : max(note_row, total_row)]:
            cell.number_format = money_format
    for cell in ws["I"][first_data_row - 1 : total_row]:
        cell.number_format = percent_format
    _style_report_sheet(ws, widths=[46, 11, 9, 16, 16, 16, 14, 18, 12], freeze="A5")
    ws.print_title_rows = "4:4"
    ws.sheet_view.zoomScale = 85

    ws = wb.create_sheet("Uzum xarajatlari" if uz else "Расходы Uzum")
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:C1")
    ws["A1"] = "Uzum xarajatlari tafsiloti" if uz else "Расшифровка расходов Uzum"
    ws["A1"].font = Font(name="Arial", size=16, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 32
    ws.merge_cells("A2:C2")
    ws["A2"] = f"Sana: {report_date}" if uz else f"Дата: {report_date}"
    ws["A2"].font = Font(name="Arial", size=10, color="566573")
    expense_headers = ["Operatsiya", "Yechim", "Qaytarish"] if uz else ["Операция", "Списание", "Возврат"]
    for column, value in enumerate(expense_headers, start=1):
        ws.cell(4, column, value)
        ws.cell(4, column).font = Font(name="Arial", size=9, bold=True, color=WHITE)
        ws.cell(4, column).fill = PatternFill("solid", fgColor=BLUE)
        ws.cell(4, column).alignment = Alignment(horizontal="center", vertical="center")
    if expenses:
        for row, (name, raw_amount) in enumerate(expenses, start=5):
            amount = float(raw_amount or 0)
            ws.cell(row, 1, _clean(name) or "—")
            ws.cell(row, 2, amount if amount > 0 else None)
            ws.cell(row, 3, abs(amount) if amount < 0 else None)
            for column in range(1, 4):
                ws.cell(row, column).border = Border(bottom=GRID)
                ws.cell(row, column).fill = PatternFill("solid", fgColor=WHITE if row % 2 == 0 else PALE_BLUE)
                ws.cell(row, column).alignment = Alignment(horizontal="left" if column == 1 else "right", vertical="center", wrap_text=True)
            ws.row_dimensions[row].height = 26
        expense_last_row = 4 + len(expenses)
        total_row = expense_last_row + 1
        ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
        ws.cell(total_row, 2, f"=SUM(B5:B{expense_last_row})")
        ws.cell(total_row, 3, f"=SUM(C5:C{expense_last_row})")
        for cell in ws[total_row]:
            cell.font = Font(name="Arial", size=9, bold=True)
            cell.fill = PatternFill("solid", fgColor=PALE_GRAY)
            cell.border = Border(top=GRID, bottom=GRID)
        ws.auto_filter.ref = f"A4:C{expense_last_row}"
        note_row = total_row + 2
    else:
        ws.merge_cells("A5:C7")
        ws["A5"] = (
            "Tanlangan sana uchun Uzum xarajatlari topilmadi."
            if uz
            else "За выбранную дату отдельные расходы Uzum не найдены."
        )
        ws["A5"].font = Font(name="Arial", size=11, bold=True, color="566573")
        ws["A5"].fill = PatternFill("solid", fgColor=PALE_BLUE)
        ws["A5"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        note_row = 8
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=3)
    ws.cell(note_row, 1, (
        "Komissiya va logistika bu ro‘yxatda takrorlanmaydi: ular «To‘lovga» summasida allaqachon hisobga olingan."
        if uz
        else "Комиссия и логистика здесь повторно не вычитаются: они уже учтены в сумме «К выплате»."
    ))
    ws.cell(note_row, 1).font = Font(name="Arial", size=8.5, italic=True, color="6B7280")
    ws.cell(note_row, 1).alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[note_row].height = 31
    for column in ("B", "C"):
        for cell in ws[column][4:note_row]:
            cell.number_format = money_format
    _style_report_sheet(ws, widths=[62, 20, 20], freeze="A5")
    ws.print_title_rows = "4:4"
    ws.sheet_view.zoomScale = 90

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def _pdf_fonts() -> tuple[str, str]:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    regular_path, bold_path = resolve_pdf_font_paths(
        app_dir=Path(__file__).resolve().parent,
    )
    if "SellerProDaily" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("SellerProDaily", str(regular_path)))
    if "SellerProDailyBold" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("SellerProDailyBold", str(bold_path)))
    return "SellerProDaily", "SellerProDailyBold"


def _product_availability_text(item: dict[str, Any], *, lang: str) -> str:
    states = {
        str(value)
        for value in (item.get("availability_states") or [])
        if str(value)
    }
    if not states:
        states = {str(item.get("availability_state") or "unknown")}
    uz = str(lang or "ru").lower().startswith("uz")
    if "sellable" in states and len(states) > 1:
        return "Qisman sotuvda" if uz else "Частично доступен"
    ordered = [
        state
        for state in (
            "blocked",
            "archived",
            "moderation",
            "inactive",
            "unknown",
            "sellable",
        )
        if state in states
    ]
    return ", ".join(stock_availability_label(state, lang) for state in ordered)


def build_stock_products_pdf(
    product_rows: Iterable[dict[str, Any]],
    output: str | Path | None = None,
    *,
    shop_id: int | str,
    sku_count: int,
    mode: str = "all",
    lang: str = "ru",
    generated_at: datetime | None = None,
) -> Path:
    """Create a readable stock PDF with one row per product, not per SKU."""

    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    normalized_mode = mode if mode in {"all", "fbo", "fbs"} else "all"
    rows = [dict(item) for item in product_rows if isinstance(item, dict)]
    for item in rows:
        has_availability_contract = any(
            key in item
            for key in (
                "availability_state",
                "availability_states",
                "sellable_total",
            )
        )
        if has_availability_contract:
            continue
        # Backward compatibility for direct report callers: before r39 these
        # product totals already meant sellable stock.
        item["sellable_fbo"] = max(0.0, float(_num(item.get("fbo")) or 0.0))
        item["sellable_fbs"] = max(0.0, float(_num(item.get("fbs")) or 0.0))
        item["sellable_total"] = max(
            0.0,
            float(_num(item.get("total")) or 0.0),
        )
        item["unavailable_fbo"] = 0.0
        item["unavailable_fbs"] = 0.0
        item["unavailable_total"] = 0.0
        item["availability_state"] = "sellable"
    path = _resolve_output(output, "sellerpro_stock_products_", ".pdf")
    regular, bold = _pdf_fonts()
    uz = str(lang or "ru").lower() == "uz"
    created = generated_at if isinstance(generated_at, datetime) else datetime.now()
    created_label = created.strftime("%d.%m.%Y %H:%M")

    titles = {
        "all": ("Ombordagi qoldiq - tovarlar bo'yicha", "Остатки по товарам"),
        "fbo": ("FBO qoldig'i - tovarlar bo'yicha", "Остатки FBO по товарам"),
        "fbs": ("FBS/DBS qoldig'i - tovarlar bo'yicha", "Остатки FBS/DBS по товарам"),
    }
    uz_title, ru_title = titles[normalized_mode]
    report_title = uz_title if uz else ru_title

    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=12 * mm,
        title=f"Seller.pro.uz - {report_title}",
        author="Seller.pro.uz",
    )
    title_style = ParagraphStyle(
        "StockTitle",
        fontName=bold,
        fontSize=16,
        leading=19,
        textColor=colors.HexColor("#" + NAVY),
        alignment=TA_LEFT,
    )
    meta_style = ParagraphStyle(
        "StockMeta",
        fontName=regular,
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#566573"),
    )
    note_style = ParagraphStyle(
        "StockNote",
        parent=meta_style,
        fontSize=7.5,
        leading=9,
    )
    cell_style = ParagraphStyle(
        "StockCell",
        fontName=regular,
        fontSize=7.2,
        leading=9,
        alignment=TA_LEFT,
    )
    cell_center = ParagraphStyle(
        "StockCellCenter",
        parent=cell_style,
        alignment=TA_CENTER,
    )
    cell_right = ParagraphStyle(
        "StockCellRight",
        parent=cell_style,
        alignment=TA_RIGHT,
    )
    header_style = ParagraphStyle(
        "StockHeader",
        parent=cell_center,
        fontName=bold,
        fontSize=7,
        leading=8.5,
        textColor=colors.white,
    )
    total_style = ParagraphStyle(
        "StockTotal",
        parent=cell_right,
        fontName=bold,
        fontSize=7.2,
    )
    kpi_label = ParagraphStyle(
        "StockKpiLabel",
        parent=cell_center,
        fontSize=7.2,
        textColor=colors.HexColor("#566573"),
    )
    kpi_value = ParagraphStyle(
        "StockKpiValue",
        parent=cell_center,
        fontName=bold,
        fontSize=11,
        leading=13,
        textColor=colors.HexColor("#" + NAVY),
    )

    product_count = len(rows)
    variant_count = sum(max(0, int(item.get("variant_count") or 0)) for item in rows)
    total_fbo = sum(max(0.0, float(_num(item.get("fbo")) or 0.0)) for item in rows)
    total_fbs = sum(max(0.0, float(_num(item.get("fbs")) or 0.0)) for item in rows)
    total_units = sum(
        max(
            0.0,
            float(
                _num(
                    item.get("physical_total")
                    if item.get("physical_total") is not None
                    else item.get("total")
                )
                or 0.0
            ),
        )
        for item in rows
    )
    sellable_fbo = sum(
        max(0.0, float(_num(item.get("sellable_fbo")) or 0.0))
        for item in rows
    )
    sellable_fbs = sum(
        max(0.0, float(_num(item.get("sellable_fbs")) or 0.0))
        for item in rows
    )
    sellable_units = sum(
        max(0.0, float(_num(item.get("sellable_total")) or 0.0))
        for item in rows
    )
    if normalized_mode == "fbo":
        physical_mode_total = total_fbo
        sellable_mode_total = sellable_fbo
    elif normalized_mode == "fbs":
        physical_mode_total = total_fbs
        sellable_mode_total = sellable_fbs
    else:
        physical_mode_total = total_units
        sellable_mode_total = sellable_units
    unavailable_mode_total = max(
        0.0,
        physical_mode_total - sellable_mode_total,
    )

    story: list[Any] = [
        Paragraph(f"Seller.pro.uz - {report_title}", title_style),
        Paragraph(
            (
                f"Do'kon: {xml_escape(str(shop_id))} - Yaratildi: {created_label}"
                if uz
                else f"Магазин: {xml_escape(str(shop_id))} - Сформирован: {created_label}"
            ),
            meta_style,
        ),
        Spacer(1, 4 * mm),
    ]

    kpi_labels = (
        ["Tovarlar", "Variantlar", "Omborda", "Sotuvga", "Mavjud emas"]
        if uz
        else ["Товаров", "Вариантов", "На складе", "Доступно", "Недоступно"]
    )
    kpi_values = [
        str(product_count),
        str(variant_count if variant_count else max(0, int(sku_count))),
        f"{physical_mode_total:g}",
        f"{sellable_mode_total:g}",
        f"{unavailable_mode_total:g}",
    ]
    kpi_table = Table(
        [
            [Paragraph(label, kpi_label) for label in kpi_labels],
            [Paragraph(value, kpi_value) for value in kpi_values],
        ],
        colWidths=[54 * mm] * 5,
        hAlign="LEFT",
    )
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + PALE_BLUE)),
                ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E2EA")),
                ("INNERGRID", (0, 0), (-1, -1), 0.2, colors.HexColor("#D9E2EA")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.extend([kpi_table, Spacer(1, 3 * mm)])

    note = (
        "Bir xil tovar kartasidagi o'lcham va ranglar birlashtirildi. "
        "«Omborda» — jismoniy qoldiq; «Sotuvga» — xaridor buyurtma bera "
        "oladigan qoldiq. Bloklangan va moderatsiyadagi birliklar sotuvga "
        "qo‘shilmaydi."
        if uz
        else "Размеры и цвета одной карточки объединены в один товар. "
        "«На складе» — физический остаток; «Доступно» — остаток, который "
        "может купить клиент. Заблокированные и находящиеся на модерации "
        "единицы в доступный остаток не входят."
    )
    story.extend([Paragraph(note, note_style), Spacer(1, 3 * mm)])

    if not rows:
        empty = Table(
            [[Paragraph(
                "Qoldiq topilmadi." if uz else "Остатки не найдены.",
                kpi_value,
            )]],
            colWidths=[270 * mm],
        )
        empty.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + PALE_BLUE)),
                    ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E2EA")),
                    ("TOPPADDING", (0, 0), (-1, -1), 12),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
                ]
            )
        )
        story.append(empty)
    else:
        if normalized_mode == "all":
            headers = (
                [
                    "#",
                    "Tovar nomi",
                    "Variant",
                    "FBO omborda",
                    "FBS omborda",
                    "Sotuvga",
                    "Mavjud emas",
                    "Holat",
                    "Narx",
                ]
                if uz
                else [
                    "#",
                    "Название товара",
                    "Варианты",
                    "FBO на складе",
                    "FBS на складе",
                    "Доступно",
                    "Недоступно",
                    "Статус",
                    "Цена",
                ]
            )
            widths = [
                7 * mm,
                92 * mm,
                17 * mm,
                20 * mm,
                20 * mm,
                22 * mm,
                25 * mm,
                42 * mm,
                30 * mm,
            ]
        elif normalized_mode == "fbo":
            headers = (
                [
                    "#",
                    "Tovar nomi",
                    "Variant",
                    "FBO omborda",
                    "Sotuvga",
                    "Mavjud emas",
                    "Holat",
                    "Narx",
                ]
                if uz
                else [
                    "#",
                    "Название товара",
                    "Варианты",
                    "FBO на складе",
                    "Доступно",
                    "Недоступно",
                    "Статус",
                    "Цена",
                ]
            )
            widths = [
                7 * mm,
                100 * mm,
                20 * mm,
                25 * mm,
                25 * mm,
                28 * mm,
                36 * mm,
                30 * mm,
            ]
        else:
            headers = (
                [
                    "#",
                    "Tovar nomi",
                    "Variant",
                    "FBS omborda",
                    "Sotuvga",
                    "Mavjud emas",
                    "Holat",
                    "Narx",
                ]
                if uz
                else [
                    "#",
                    "Название товара",
                    "Варианты",
                    "FBS/DBS на складе",
                    "Доступно",
                    "Недоступно",
                    "Статус",
                    "Цена",
                ]
            )
            widths = [
                7 * mm,
                96 * mm,
                20 * mm,
                29 * mm,
                25 * mm,
                28 * mm,
                36 * mm,
                30 * mm,
            ]

        data: list[list[Any]] = [[Paragraph(value, header_style) for value in headers]]
        for index, item in enumerate(rows, start=1):
            price_min = _num(item.get("price_min"))
            price_max = _num(item.get("price_max"))
            if price_min is None:
                price_text = "-"
            elif price_max is None or abs(price_max - price_min) < 0.005:
                price_text = _money(price_min)
            else:
                price_text = f"{_money(price_min)} - {_money(price_max)}"
            base = [
                Paragraph(str(index), cell_center),
                Paragraph(xml_escape(_clean(item.get("title") or "Без названия")), cell_style),
                Paragraph(str(max(0, int(item.get("variant_count") or 0))), cell_center),
            ]
            availability_text = _product_availability_text(item, lang=lang)
            if normalized_mode == "all":
                base.extend(
                    [
                        Paragraph(f"{float(item.get('fbo') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('fbs') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('sellable_total') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('unavailable_total') or 0):g}", cell_center),
                        Paragraph(xml_escape(availability_text), cell_style),
                    ]
                )
            elif normalized_mode == "fbo":
                base.extend(
                    [
                        Paragraph(f"{float(item.get('fbo') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('sellable_fbo') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('unavailable_fbo') or 0):g}", cell_center),
                        Paragraph(xml_escape(availability_text), cell_style),
                    ]
                )
            else:
                base.extend(
                    [
                        Paragraph(f"{float(item.get('fbs') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('sellable_fbs') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('unavailable_fbs') or 0):g}", cell_center),
                        Paragraph(xml_escape(availability_text), cell_style),
                    ]
                )
            base.append(Paragraph(price_text, cell_right))
            data.append(base)

        if normalized_mode == "all":
            total_row = [
                "",
                Paragraph("Umumiy" if uz else "Итого", total_style),
                Paragraph(str(variant_count), total_style),
                Paragraph(f"{total_fbo:g}", total_style),
                Paragraph(f"{total_fbs:g}", total_style),
                Paragraph(f"{sellable_units:g}", total_style),
                Paragraph(f"{max(0.0, total_units - sellable_units):g}", total_style),
                "",
                "",
            ]
        elif normalized_mode == "fbo":
            total_row = [
                "",
                Paragraph("Umumiy" if uz else "Итого", total_style),
                Paragraph(str(variant_count), total_style),
                Paragraph(f"{total_fbo:g}", total_style),
                Paragraph(f"{sellable_fbo:g}", total_style),
                Paragraph(f"{max(0.0, total_fbo - sellable_fbo):g}", total_style),
                "",
                "",
            ]
        else:
            total_row = [
                "",
                Paragraph("Umumiy" if uz else "Итого", total_style),
                Paragraph(str(variant_count), total_style),
                Paragraph(f"{total_fbs:g}", total_style),
                Paragraph(f"{sellable_fbs:g}", total_style),
                Paragraph(f"{max(0.0, total_fbs - sellable_fbs):g}", total_style),
                "",
                "",
            ]
        data.append(total_row)

        table = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT")
        table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + BLUE)),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#" + PALE_BLUE)]),
                    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#" + PALE_GRAY)),
                    ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E2EA")),
                    ("LINEABOVE", (0, -1), (-1, -1), 0.6, colors.HexColor("#" + BLUE)),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(table)

    def footer(canvas, document) -> None:
        canvas.saveState()
        canvas.setFont(regular, 7)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        footer_text = (
            f"Seller.pro.uz - {document.page} sahifa"
            if uz
            else f"Seller.pro.uz - страница {document.page}"
        )
        canvas.drawRightString(287 * mm, 6 * mm, footer_text)
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path


def build_daily_finance_pdf(
    payload: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "uz",
) -> Path:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    path = _resolve_output(output, "sellerpro_daily_", ".pdf")
    regular, bold = _pdf_fonts()
    uz = str(lang).lower() == "uz"
    products = list(payload.get("products") or [])
    report_date = _date_label(payload.get("date"))
    shop_label = _clean(payload.get("shop_label") or payload.get("shop_id") or "—")
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=10 * mm,
        title=f"SellerPro daily report {report_date}",
    )
    title_style = ParagraphStyle("DailyTitle", fontName=bold, fontSize=16, leading=19, textColor=colors.HexColor("#" + NAVY), alignment=TA_LEFT)
    section_style = ParagraphStyle("DailySection", fontName=bold, fontSize=10, leading=13, textColor=colors.HexColor("#" + NAVY), spaceAfter=4)
    meta_style = ParagraphStyle("DailyMeta", fontName=regular, fontSize=8, leading=10, textColor=colors.HexColor("#566573"))
    note_style = ParagraphStyle("DailyNote", parent=meta_style, fontSize=7.5, leading=9)
    cell_style = ParagraphStyle("DailyCell", fontName=regular, fontSize=6.4, leading=8)
    cell_center = ParagraphStyle("DailyCellCenter", parent=cell_style, alignment=1)
    summary_label = ParagraphStyle("DailySummaryLabel", fontName=regular, fontSize=7.5, leading=9)
    summary_bold = ParagraphStyle("DailySummaryBold", parent=summary_label, fontName=bold)
    summary_value = ParagraphStyle("DailySummaryValue", parent=summary_label, alignment=2)
    summary_value_bold = ParagraphStyle("DailySummaryValueBold", parent=summary_value, fontName=bold)
    header_style = ParagraphStyle("DailyHeader", parent=cell_center, fontName=bold, fontSize=6.4, textColor=colors.white)
    total_style = ParagraphStyle("DailyTotal", parent=cell_center, fontName=bold, fontSize=6.4, textColor=colors.HexColor("#333333"))
    bridge = _daily_bridge_values(payload, products)
    final = bridge["final"]
    complete = bool(payload.get("complete"))
    coverage = float(payload.get("cost_coverage") or 0) * 100
    accepted = dict(payload.get("accepted") or {})
    issued = dict(payload.get("issued") or {})
    schemes = dict(payload.get("schemes") or {})
    result_label = (
        "Yakuniy sof foyda"
        if uz and complete
        else "Ma’lum ma’lumotlar bo‘yicha natija"
        if uz
        else "Итоговая чистая прибыль"
        if complete
        else "Результат по известным данным"
    )
    story: list[Any] = [
        Paragraph(("Seller.pro.uz · Kunlik hisobot" if uz else "Seller.pro.uz · Дневной отчёт"), title_style),
        Paragraph(
            (
                f"Sana: {report_date} · Do‘kon: {xml_escape(shop_label)} · Valyuta: so‘m"
                if uz
                else f"Дата: {report_date} · Магазин: {xml_escape(shop_label)} · Валюта: сум"
            ),
            meta_style,
        ),
        Spacer(1, 4 * mm),
        Paragraph("Kun yakuni" if uz else "Главное за день", section_style),
    ]

    roi_text = "—" if bridge["cost"] <= 0 else f"{final / bridge['cost'] * 100:.1f}%"
    kpi_data = [
        [
            Paragraph("Qabul qilingan buyurtmalar" if uz else "Принято заказов", summary_label),
            Paragraph(str(int(accepted.get("orders") or 0)), summary_value_bold),
            Paragraph("Sotilgan tovarlar" if uz else "Продано товаров", summary_label),
            Paragraph(f"{float(accepted.get('units') or 0):g}", summary_value_bold),
        ],
        [
            Paragraph("Tushum" if uz else "Выручка", summary_label),
            Paragraph(_money(bridge["revenue"]), summary_value_bold),
            Paragraph("To‘lovga" if uz else "К выплате", summary_label),
            Paragraph(_money(bridge["payout"]), summary_value_bold),
        ],
        [
            Paragraph(result_label, summary_bold),
            Paragraph(_money(final), summary_value_bold),
            Paragraph("ROI", summary_bold),
            Paragraph(roi_text, summary_value_bold),
        ],
    ]
    kpi_table = Table(kpi_data, colWidths=[80 * mm, 55 * mm, 80 * mm, 55 * mm], hAlign="LEFT")
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 1), colors.HexColor("#" + PALE_BLUE)),
                ("BACKGROUND", (0, 2), (-1, 2), colors.HexColor("#E2F0D9" if final >= 0 else "#FCE4D6")),
                ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E2EA")),
                ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E2EA")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.extend([kpi_table, Spacer(1, 4 * mm), Paragraph("Natija qanday hisoblandi" if uz else "Как получился итог", section_style)])

    bridge_rows = [
        ("1. Tushum" if uz else "1. Выручка", _money(bridge["revenue"]), "Sotilgan tovarlar narxi" if uz else "Цена проданных товаров", False, "normal"),
        ("2. − Uzum komissiyasi" if uz else "2. − Комиссия Uzum", _signed_money(bridge["commission"], "-"), "To‘lovda hisobga olingan" if uz else "Уже учтена в сумме «К выплате»", False, "negative"),
        ("3. − Logistika" if uz else "3. − Логистика", _signed_money(bridge["logistics"], "-"), "To‘lovda hisobga olingan" if uz else "Уже учтена в сумме «К выплате»", False, "negative"),
        ("4. − Boshqa ushlanmalar" if uz else "4. − Другие удержания", _signed_money(bridge["other_payout"], "-"), "To‘lov ichidagi boshqa ushlanmalar" if uz else "Другие удержания внутри выплаты", False, "negative"),
        ("5. + To‘lov tuzatishi" if uz else "5. + Корректировка выплаты", _signed_money(bridge["payout_adjustment"], "+"), "Uzum bergan to‘lov bilan farq" if uz else "Разница с фактической выплатой Uzum", False, "positive"),
        ("= To‘lovga" if uz else "= К выплате", _money(bridge["payout"]), "Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum", True, "normal"),
        ("6. − Tannarx" if uz else "6. − Себестоимость", _signed_money(bridge["cost"], "-"), "Uzum purchasePrice qiymati" if uz else "Закупочная стоимость из Uzum purchasePrice", False, "negative"),
        ("= Soliqdan oldingi foyda" if uz else "= Прибыль до налога", _money(bridge["profit_before_tax"]), "To‘lov minus tannarx" if uz else "К выплате минус себестоимость", True, "normal"),
        ("7. − Soliq" if uz else "7. − Налог", _signed_money(bridge["tax"], "-"), "Bot sozlamalaridagi stavka" if uz else "По ставке из настроек бота", False, "negative"),
        ("= Tovarlar foydasi" if uz else "= Прибыль товаров", _money(bridge["product_profit"]), "Qo‘shimcha xarajatlardan oldin" if uz else "До дополнительных расходов", True, "normal"),
        ("8. − Uzum qo‘shimcha xarajatlari" if uz else "8. − Доп. расходы Uzum", _signed_money(bridge["deductions"], "-"), "Saqlash, reklama va boshqa xizmatlar" if uz else "Хранение, продвижение и другие услуги", False, "negative"),
        ("9. + Uzum qaytargan mablag‘" if uz else "9. + Возвраты Uzum", _signed_money(bridge["refunds"], "+"), "Uzum qaytargan summa" if uz else "Средства, возвращённые Uzum", False, "positive"),
        ("10. − Tashqi xarajatlar" if uz else "10. − Внешние расходы", _signed_money(bridge["external"], "-"), "Uzumdan tashqaridagi xarajatlar" if uz else "Расходы вне Uzum, добавленные вручную", False, "negative"),
        (f"= {result_label}", _money(final), "Barcha ma’lum xarajatlardan keyin" if uz else "После всех известных расходов", True, "final"),
    ]
    summary_data: list[list[Any]] = [
        [
            Paragraph("Qadam" if uz else "Шаг", summary_bold),
            Paragraph("Summa" if uz else "Сумма", summary_value_bold),
            Paragraph("Izoh" if uz else "Что означает", summary_bold),
        ]
    ]
    for label, amount, explanation, subtotal, _ in bridge_rows:
        summary_data.append(
            [
                Paragraph(label, summary_bold if subtotal else summary_label),
                Paragraph(amount, summary_value_bold if subtotal else summary_value),
                Paragraph(explanation, summary_label),
            ]
        )
    summary_table = Table(summary_data, colWidths=[90 * mm, 40 * mm, 140 * mm], repeatRows=1, hAlign="LEFT")
    summary_styles: list[tuple[Any, ...]] = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + BLUE)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E2EA")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    for index, (_, _, _, subtotal, kind) in enumerate(bridge_rows, start=1):
        if subtotal:
            summary_styles.append(("BACKGROUND", (0, index), (-1, index), colors.HexColor("#" + PALE_BLUE)))
            summary_styles.append(("LINEABOVE", (0, index), (-1, index), 0.5, colors.HexColor("#" + BLUE)))
        if kind == "negative":
            summary_styles.append(("TEXTCOLOR", (1, index), (1, index), colors.HexColor("#" + RED)))
        elif kind == "positive":
            summary_styles.append(("TEXTCOLOR", (1, index), (1, index), colors.HexColor("#" + GREEN)))
        elif kind == "final":
            summary_styles.append(("BACKGROUND", (0, index), (-1, index), colors.HexColor("#E2F0D9" if final >= 0 else "#FCE4D6")))
            summary_styles.append(("LINEABOVE", (0, index), (-1, index), 1, colors.HexColor("#" + BLUE)))
            summary_styles.append(("TEXTCOLOR", (1, index), (1, index), colors.HexColor("#" + (GREEN if final >= 0 else RED))))
    summary_table.setStyle(TableStyle(summary_styles))
    note = (
        f"Tannarx qamrovi: {coverage:.1f}%. Manba: Uzum purchasePrice. Yetishmagan qiymatlar nol bilan almashtirilmaydi."
        if uz
        else f"Покрытие себестоимостью: {coverage:.1f}%. Источник: Uzum purchasePrice. Отсутствующие значения не заменяются нулём."
    )
    story.extend([summary_table, Spacer(1, 2 * mm), Paragraph(note, note_style)])

    operational_data = [
        [
            Paragraph("Berilgan buyurtmalar" if uz else "Выдано заказов", summary_label),
            Paragraph(str(int(issued.get("orders") or 0)), summary_value_bold),
            Paragraph("Bekor qilingan" if uz else "Отменено заказов", summary_label),
            Paragraph(str(int(payload.get("cancellations") or 0)), summary_value_bold),
        ],
        [
            Paragraph("Sxemalar" if uz else "Схемы", summary_label),
            Paragraph(f"FBO {int(schemes.get('FBO') or 0)} · FBS {int(schemes.get('FBS') or 0)}", summary_value),
            Paragraph("DBS / noma’lum" if uz else "DBS / не передано", summary_label),
            Paragraph(f"DBS {int(schemes.get('DBS') or 0)} · {int(schemes.get('UNKNOWN') or 0)}", summary_value),
        ],
    ]
    operational_table = Table(operational_data, colWidths=[70 * mm, 65 * mm, 70 * mm, 65 * mm], hAlign="LEFT")
    operational_table.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.3, colors.HexColor("#D9E2EA")), ("INNERGRID", (0, 0), (-1, -1), 0.2, colors.HexColor("#D9E2EA")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
    story.extend([Spacer(1, 3 * mm), operational_table])

    if not products:
        no_data = Table(
            [[Paragraph(
                "Tanlangan sana uchun savdo topilmadi. Agar savdo Uzum kabinetida endi paydo bo‘lgan bo‘lsa, u hisobotda biroz keyin ko‘rinishi mumkin."
                if uz
                else "За выбранную дату продажи не найдены. Если продажа только появилась в кабинете Uzum, она может отобразиться в отчёте немного позже.",
                summary_bold,
            )]],
            colWidths=[270 * mm],
            hAlign="LEFT",
        )
        no_data.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + PALE_BLUE)), ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E2EA")), ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 8), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
        story.extend([Spacer(1, 4 * mm), no_data])
        doc.build(story)
        return path

    story.extend([PageBreak(), Paragraph("Tovarlar bo‘yicha natija" if uz else "Результат по товарам", section_style)])
    headers = (
        ["Tovar nomi", "Sxema", "Soni", "Daromad", "Chiqarishga", "Tannarx", "Soliq", "Tovar foydasi", "ROI %"]
        if uz
        else ["Товар", "Схема", "Кол-во", "Выручка", "К выплате", "Себестоимость", "Налог", "Прибыль товара", "ROI %"]
    )
    header_row: list[Any] = [Paragraph(value, header_style) for value in headers]
    product_rows: list[list[Any]] = []
    for product in products:
        title = _clean(product.get("title") or "—")
        has_cost = product.get("cost_per_unit") is not None and float(product.get("known_cost_qty") or product.get("qty") or 0) > 0
        cost = _num(product.get("cost_total")) if has_cost else None
        tax = _num(product.get("tax_expense")) or 0.0
        payout = _num(product.get("payout")) or 0.0
        net = payout - cost - tax if cost is not None else None
        roi = net / cost * 100.0 if net is not None and cost and cost > 0 else None
        product_rows.append(
            [
                Paragraph(xml_escape(title), cell_style),
                Paragraph(xml_escape(_clean(product.get("scheme") or "—")), cell_center),
                Paragraph(f"{float(product.get('qty') or 0):g}", cell_center),
                Paragraph(_money(product.get("revenue")), cell_center),
                Paragraph(_money(payout), cell_center),
                Paragraph(_money(cost), cell_center),
                Paragraph(_money(tax), cell_center),
                Paragraph(_money(net), cell_center),
                Paragraph("—" if roi is None else f"{roi:.2f}%", cell_center),
            ]
        )
    totals = {
        key: sum(float(item.get(key) or 0) for item in products)
        for key in ("qty", "revenue", "payout", "cost_total", "tax_expense")
    }
    known_products = [
        item
        for item in products
        if item.get("cost_per_unit") is not None
        and float(item.get("known_cost_qty") or item.get("qty") or 0) > 0
    ]
    known_revenue = sum(
        float(item.get("known_revenue") if item.get("known_revenue") is not None else item.get("revenue") or 0)
        for item in known_products
    )
    known_payout = sum(
        float(item.get("known_payout") if item.get("known_payout") is not None else item.get("payout") or 0)
        for item in known_products
    )
    known_tax = sum(
        float(item.get("known_tax_expense") if item.get("known_tax_expense") is not None else item.get("tax_expense") or 0)
        for item in known_products
    )
    known_net = sum(
        float(item.get("known_payout") if item.get("known_payout") is not None else item.get("payout") or 0)
        - float(item.get("cost_total") or 0)
        - float(item.get("known_tax_expense") if item.get("known_tax_expense") is not None else item.get("tax_expense") or 0)
        for item in known_products
    )
    roi_total = known_net / totals["cost_total"] * 100.0 if totals["cost_total"] > 0 else None
    total_pdf_row = [
        Paragraph("Umumiy:" if uz else "Итого:", total_style),
        "",
        Paragraph(f"{totals['qty']:g}", total_style),
        Paragraph(_money(totals["revenue"]), total_style),
        Paragraph(_money(totals["payout"]), total_style),
        Paragraph(_money(totals["cost_total"]), total_style),
        Paragraph(_money(totals["tax_expense"]), total_style),
        Paragraph(_money(known_net), total_style),
        Paragraph("—" if roi_total is None else f"{roi_total:.2f}%", total_style),
    ]
    # Fixed-size chunks avoid leaving one orphan product row next to the final
    # summary.  Each chunk is a separate table, so its header is guaranteed.
    page_size = 21
    chunks = [product_rows[index : index + page_size] for index in range(0, len(product_rows), page_size)] or [[]]
    widths = [103 * mm, 15 * mm, 12 * mm, 25 * mm, 25 * mm, 25 * mm, 21 * mm, 26 * mm, 18 * mm]
    for chunk_index, chunk in enumerate(chunks):
        last_chunk = chunk_index == len(chunks) - 1
        data = [header_row, *chunk]
        if last_chunk:
            data.append(total_pdf_row)
        table = Table(data, colWidths=widths, repeatRows=1)
        body_end = -2 if last_chunk else -1
        styles = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + BLUE)),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E2EA")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]
        if chunk:
            styles.append(("ROWBACKGROUNDS", (0, 1), (-1, body_end), [colors.white, colors.HexColor("#" + PALE_BLUE)]))
        if last_chunk:
            styles.append(("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#" + PALE_GRAY)))
        table.setStyle(TableStyle(styles))
        story.append(table)
        if not last_chunk:
            story.append(PageBreak())
    footer_note = (
        "Tovar foydasi to‘lov, tannarx va soliqni hisobga oladi. Qo‘shimcha xarajatlar va qaytarishlar 1-sahifadagi yakunda."
        if uz
        else "Прибыль товара учитывает выплату, себестоимость и налог. Доп. расходы и возвраты Uzum — в итоге на странице 1."
    )

    def draw_product_footer(canvas: Any, _: Any) -> None:
        canvas.saveState()
        canvas.setFont(regular, 6.5)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        canvas.drawString(10 * mm, 4 * mm, footer_note)
        canvas.restoreState()

    doc.build(story, onLaterPages=draw_product_footer)
    return path


def _build_legacy_compensation_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    lang: str = "ru",
) -> Path:
    rows = excel_safe_data(rows)
    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    path = _resolve_output(output, f"sellerpro_{normalized_kind}_", ".xlsx")
    uz = str(lang).lower() == "uz"
    wb = Workbook()
    ws = wb.active
    ws.title = (
        "Yo‘qolgan tovarlar" if uz and normalized_kind == "loss" else
        "Brak hisoboti" if uz else
        "Потерянные товары" if normalized_kind == "loss" else
        "Отчет браков"
    )
    if normalized_kind == "loss":
        headers = (
            ["Tovar nomi", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else ["Название товара", "Штрих-код", "Размер возмещения", "Количество", "Итого"]
        )
        widths = [82, 22, 22, 14, 22]
    else:
        headers = (
            ["Tovar ID", "Tovar nomi", "SKU", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else ["ИД товара", "Название товара", "SKU", "ШК", "Размер возмещения", "Кол-во", "Итого"]
        )
        widths = [16, 65, 24, 22, 22, 12, 22]
    total_col = len(headers)
    total_qty = sum(_qty(item.get("quantity")) for item in rows)
    known_total = sum(float(_num(item.get("total")) or 0) for item in rows)
    incomplete = sum(
        1
        for item in rows
        if _num(item.get("compensation")) is None or _num(item.get("total")) is None
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    ws.cell(1, 1, "Yo‘qolgan tovarlar reestri" if uz and normalized_kind == "loss" else "Brak tovarlar reestri" if uz else "Реестр потерянных товаров" if normalized_kind == "loss" else "Реестр повреждённых товаров")
    ws.cell(1, 1).font = Font(name="Arial", size=16, bold=True, color=NAVY)
    ws.cell(1, 1).alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_col)
    ws.cell(2, 1, (
        f"Pozitsiyalar: {len(rows)} · Jami birlik: {total_qty} · Hisoblangan summa: {_money(known_total)}"
        if uz
        else f"Позиций: {len(rows)} · Единиц: {total_qty} · Рассчитанная сумма: {_money(known_total)}"
    ))
    ws.cell(2, 1).font = Font(name="Arial", size=10, bold=True, color="34495E")
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=total_col)
    ws.cell(3, 1, (
        f"Diqqat: {incomplete} qator bo‘yicha aniq narx yoki komissiya yo‘q; summa bo‘sh qoldirildi."
        if uz and incomplete
        else "Ma’lumotlar Uzum API asosida. Summalar taxmin qilinmaydi."
        if uz
        else f"Внимание: по {incomplete} строкам нет точной цены или комиссии; сумма оставлена пустой."
        if incomplete
        else "Данные получены из Uzum API. Отсутствующие суммы не подставляются приблизительно."
    ))
    ws.cell(3, 1).font = Font(name="Arial", size=9, italic=True, color=RED if incomplete else "6B7280")
    header_row = 4
    for column, header in enumerate(headers, start=1):
        ws.cell(header_row, column, header)
    for cell in ws[header_row]:
        cell.font = Font(name="Arial", bold=True, color="333333")
        cell.fill = PatternFill("solid", fgColor="E7E7E7")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=GRID)
    ws.row_dimensions[header_row].height = 28

    for index, item in enumerate(rows, start=header_row + 1):
        compensation = _num(item.get("compensation"))
        if normalized_kind == "loss":
            values = [item.get("title"), item.get("barcode"), compensation, item.get("quantity"), item.get("total")]
        else:
            values = [item.get("product_id"), item.get("title"), item.get("sku_id") or item.get("sku"), item.get("barcode"), compensation, item.get("quantity"), item.get("total")]
        ws.append(values)
        for cell in ws[index]:
            cell.fill = PatternFill("solid", fgColor=WHITE if index % 2 == 0 else PALE_BLUE)
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = Border(bottom=GRID)
        ws.row_dimensions[index].height = 34

    total_row = header_row + len(rows) + 1
    qty_col = total_col - 1
    ws.cell(total_row, 1, "Umumiy:" if uz else "Итого:")
    ws.cell(total_row, qty_col, f"=SUM({get_column_letter(qty_col)}{header_row + 1}:{get_column_letter(qty_col)}{total_row - 1})")
    ws.cell(total_row, total_col, f"=SUM({get_column_letter(total_col)}{header_row + 1}:{get_column_letter(total_col)}{total_row - 1})")
    for cell in ws[total_row]:
        cell.font = Font(name="Arial", bold=True)
        cell.fill = PatternFill("solid", fgColor=PALE_GRAY)
        cell.border = Border(top=GRID, bottom=GRID)
    for column in (total_col - 2, total_col):
        for cell in ws[get_column_letter(column)][header_row:]:
            cell.number_format = '#,##0'
    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(total_col)}{max(header_row, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{header_row}:{header_row}"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_compensation_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    lang: str = "ru",
) -> Path:
    """Create the plain loss/defect register used as a claim attachment."""

    rows = excel_safe_data(rows)
    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    path = _resolve_output(output, f"sellerpro_{normalized_kind}_", ".xlsx")
    uz = str(lang).lower() == "uz"
    wb = Workbook()
    ws = wb.active
    ws.title = (
        "Yo‘qolgan tovarlar"
        if uz and normalized_kind == "loss"
        else "Brak hisoboti"
        if uz
        else "Потерянные товары"
        if normalized_kind == "loss"
        else "Отчет браков"
    )
    if normalized_kind == "loss":
        headers = (
            ["Tovar nomi", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else [
                "Название товара",
                "Штрих-код",
                "Размер возмещения",
                "Количество",
                "Итого",
            ]
        )
        widths = [82, 22, 22, 14, 22]
    else:
        headers = (
            ["Tovar ID", "Tovar nomi", "SKU", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else [
                "ИД товара",
                "Название товара",
                "SKU",
                "ШК",
                "Размер возмещения",
                "Кол-во",
                "Итого",
            ]
        )
        widths = [16, 65, 24, 22, 22, 12, 22]

    header_fill = PatternFill("solid", fgColor="5B6065")
    total_fill = PatternFill("solid", fgColor="E7E7E7")
    edge = Side(style="thin", color="808080")
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    for column, header in enumerate(headers, start=1):
        cell = ws.cell(1, column, header)
        cell.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = border
    ws.row_dimensions[1].height = 28

    for item in rows:
        compensation = _num(item.get("compensation"))
        if normalized_kind == "loss":
            values = [
                item.get("title"),
                _identifier(item.get("barcode")),
                compensation,
                _qty(item.get("quantity")),
                _num(item.get("total")),
            ]
        else:
            values = [
                _identifier(item.get("product_id")),
                item.get("title"),
                item.get("sku") or _identifier(item.get("sku_id")),
                _identifier(item.get("barcode")),
                compensation,
                _qty(item.get("quantity")),
                _num(item.get("total")),
            ]
        ws.append(values)
        row_number = ws.max_row
        for cell in ws[row_number]:
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
        ws.row_dimensions[row_number].height = 32
    if not rows:
        empty_values = ["Ma’lumot yo‘q" if uz else "Нет данных"] + [
            None
            for _ in range(len(headers) - 1)
        ]
        ws.append(empty_values)
        for cell in ws[2]:
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border

    total_row = ws.max_row + 1
    total_col = len(headers)
    qty_col = total_col - 1
    ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
    ws.cell(
        total_row,
        qty_col,
        f"=SUM({get_column_letter(qty_col)}2:{get_column_letter(qty_col)}{total_row - 1})",
    )
    ws.cell(
        total_row,
        total_col,
        f"=SUM({get_column_letter(total_col)}2:{get_column_letter(total_col)}{total_row - 1})",
    )
    for cell in ws[total_row]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
        cell.border = border
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    for column in (total_col - 2, total_col):
        for cell in ws[get_column_letter(column)][1:]:
            cell.number_format = '#,##0;[Red]-#,##0;–'
    identifier_columns = (2,) if normalized_kind == "loss" else (1, 3, 4)
    for column in identifier_columns:
        for cell in ws[get_column_letter(column)][1:total_row - 1]:
            identifier = str(cell.value or "")
            cell.number_format = (
                "0" * len(identifier)
                if identifier.isdigit()
                else "@"
            )
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(total_col)}{max(1, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    ws.oddFooter.center.text = (
        "Seller.pro.uz · Uzum API ma’lumotlari"
        if uz
        else "Seller.pro.uz · данные Uzum API"
    )
    ws.oddFooter.right.text = "Стр. &P / &N"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_claim_pdf(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    shop_id: int | str | None = None,
    seller_details: dict[str, Any] | None = None,
    lang: str = "ru",
) -> Path:
    """Create a ready-to-send formal claim with prefilled seller details."""

    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        KeepTogether,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table,
        TableStyle,
    )

    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    path = _resolve_output(output, f"sellerpro_claim_{normalized_kind}_", ".pdf")
    uz = str(lang).lower() == "uz"
    details = dict(seller_details or {})
    details["shop_id"] = details.get("shop_id") or shop_id or ""
    required = ("full_name", "company", "tax_id", "bank_account", "mfo")
    missing_fields = [field for field in required if not _clean(details.get(field))]
    if missing_fields:
        raise ValueError(
            "seller_details are incomplete: " + ", ".join(missing_fields)
        )

    regular, bold = _pdf_fonts()
    doc = SimpleDocTemplate(
        str(path),
        pagesize=A4,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title="Pretenziya" if uz else "Претензия",
        author="Seller.pro.uz",
    )
    body = ParagraphStyle(
        "ClaimBody",
        fontName=regular,
        fontSize=8.4,
        leading=11,
        textColor=colors.black,
        alignment=TA_LEFT,
    )
    small = ParagraphStyle(
        "ClaimSmall",
        parent=body,
        fontSize=7,
        leading=8.5,
    )
    small_center = ParagraphStyle(
        "ClaimSmallCenter",
        parent=small,
        alignment=TA_CENTER,
    )
    small_header = ParagraphStyle(
        "ClaimSmallHeader",
        parent=small_center,
        textColor=colors.white,
    )
    heading = ParagraphStyle(
        "ClaimHeading",
        parent=body,
        fontName=bold,
        fontSize=13,
        leading=16,
        alignment=TA_CENTER,
        spaceAfter=4 * mm,
    )
    right = ParagraphStyle(
        "ClaimRight",
        parent=body,
        alignment=TA_RIGHT,
        fontSize=8,
        leading=10,
    )

    recipient = (
        "«UZUM MARKET» XK<br/>STIR 309376127<br/>"
        "O‘zbekiston Respublikasi, Toshkent shahri,<br/>"
        "Yakkasaroy tumani, Kichik Beshyog‘och ko‘chasi, 132A<br/>"
        "Ro‘yxatdan o‘tish raqami 2040163"
        if uz
        else "ИП ООО «UZUM MARKET»<br/>ИНН 309376127<br/>"
        "Республика Узбекистан, г. Ташкент,<br/>"
        "Яккасарайский район, ул. Кичик Бешагач, 132А<br/>"
        "Регистрационный № 2040163"
    )
    seller_lines = (
        [
            f"<b>Sotuvchi:</b> {xml_escape(_clean(details['full_name']))}",
            f"<b>YaTT / tashkilot:</b> {xml_escape(_clean(details['company']))}",
            f"<b>JShShIR / STIR:</b> {xml_escape(_clean(details['tax_id']))}",
            f"<b>Hisob raqami:</b> {xml_escape(_clean(details['bank_account']))}",
            f"<b>MFO:</b> {xml_escape(_clean(details['mfo']))}",
            f"<b>Do‘kon ID:</b> {xml_escape(_identifier(details['shop_id']))}",
        ]
        if uz
        else [
            f"<b>От:</b> {xml_escape(_clean(details['full_name']))}",
            f"<b>ИП / организация:</b> {xml_escape(_clean(details['company']))}",
            f"<b>ПИНФЛ / ИНН:</b> {xml_escape(_clean(details['tax_id']))}",
            f"<b>Расчётный счёт:</b> {xml_escape(_clean(details['bank_account']))}",
            f"<b>МФО:</b> {xml_escape(_clean(details['mfo']))}",
            f"<b>ID магазина:</b> {xml_escape(_identifier(details['shop_id']))}",
        ]
    )
    story: list[Any] = [
        Table(
            [
                [
                    Paragraph("<b>Seller.pro.uz</b>", body),
                    Paragraph(recipient, right),
                ]
            ],
            colWidths=[70 * mm, 116 * mm],
            style=TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]
            ),
        ),
        Spacer(1, 5 * mm),
        Paragraph("<br/>".join(seller_lines), body),
        Spacer(1, 5 * mm),
        Paragraph("PRETENZIYA" if uz else "ПРЕТЕНЗИЯ", heading),
        Paragraph(
            (
                "Quyida ko‘rsatilgan yo‘qolgan tovarlar uchun kompensatsiya "
                "to‘lashni so‘rayman:"
                if uz and normalized_kind == "loss"
                else "Quyida ko‘rsatilgan shikastlangan tovarlar uchun "
                "kompensatsiya to‘lashni so‘rayman:"
                if uz
                else "Прошу выплатить компенсацию за перечисленные ниже "
                "потерянные товары:"
                if normalized_kind == "loss"
                else "Прошу выплатить компенсацию за перечисленные ниже "
                "повреждённые товары:"
            ),
            body,
        ),
        Spacer(1, 3 * mm),
    ]

    reason = (
        "Yo‘qotish"
        if uz and normalized_kind == "loss"
        else "Shikastlanish"
        if uz
        else "Утеря"
        if normalized_kind == "loss"
        else "Повреждение"
    )
    headers = (
        ["Tovar nomi", "Shtrix-kod", "Sabab", "Qoplama", "Soni", "Jami"]
        if uz
        else [
            "Название товара",
            "Штрих-код",
            "Причина",
            "Возмещение",
            "Кол-во",
            "Итого",
        ]
    )
    table_data: list[list[Any]] = [
        [Paragraph(xml_escape(value), small_header) for value in headers]
    ]
    known_total = 0.0
    total_qty = 0
    incomplete = 0
    for item in rows:
        compensation = _num(item.get("compensation"))
        total = _num(item.get("total"))
        quantity = _qty(item.get("quantity"))
        total_qty += quantity
        if compensation is None or total is None:
            incomplete += 1
        else:
            known_total += total
        table_data.append(
            [
                Paragraph(xml_escape(_clean(item.get("title")) or "—"), small),
                Paragraph(xml_escape(_identifier(item.get("barcode")) or "—"), small_center),
                Paragraph(reason, small_center),
                Paragraph(_money(compensation), small_center),
                Paragraph(str(quantity), small_center),
                Paragraph(_money(total), small_center),
            ]
        )
    table_data.append(
        [
            Paragraph("<b>Umumiy</b>" if uz else "<b>Итого</b>", small),
            "",
            "",
            "",
            Paragraph(f"<b>{total_qty}</b>", small_center),
            Paragraph(f"<b>{_money(known_total)}</b>", small_center),
        ]
    )
    table = Table(
        table_data,
        colWidths=[65 * mm, 30 * mm, 27 * mm, 27 * mm, 17 * mm, 20 * mm],
        repeatRows=1,
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#5B6065")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E7E7E7")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#808080")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ("SPAN", (0, -1), (3, -1)),
            ]
        )
    )
    story.append(table)
    note = (
        "Qoplama miqdori Uzumdagi joriy narxdan aniq SKU komissiyasi "
        "ayrilgan holda hisoblangan."
        if uz
        else "Размер возмещения рассчитан по текущей цене Uzum за вычетом "
        "точной комиссии SKU."
    )
    if incomplete:
        note += (
            f" {incomplete} qator bo‘yicha narx yoki aniq komissiya yo‘q; "
            "summa taxmin qilinmadi."
            if uz
            else f" По {incomplete} строкам нет цены или точной комиссии; "
            "сумма не подставлялась приблизительно."
        )
    story.extend(
        [
            Spacer(1, 3 * mm),
            Paragraph(note, small),
            Spacer(1, 6 * mm),
            KeepTogether(
                [
                    Paragraph(
                        "Sana: ____________________     Imzo: ____________________"
                        if uz
                        else "Дата: ____________________     Подпись: ____________________",
                        body,
                    )
                ]
            ),
        ]
    )

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont(regular, 7)
        canvas.setFillColor(colors.HexColor("#4F4F4F"))
        canvas.drawString(
            12 * mm,
            7 * mm,
            "Seller.pro.uz · Uzum API ma’lumotlari"
            if uz
            else "Seller.pro.uz · данные Uzum API",
        )
        canvas.drawRightString(
            198 * mm,
            7 * mm,
            (f"Sahifa {document.page}" if uz else f"Страница {document.page}"),
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path


def _set_docx_run_font(run: Any, *, bold: bool | None = None, size: float | None = None) -> None:
    from docx.oxml.ns import qn
    from docx.shared import Pt

    run.font.name = "Arial"
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), "Arial")
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), "Arial")
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Arial")
    if bold is not None:
        run.bold = bold
    if size is not None:
        run.font.size = Pt(size)


def build_claim_docx(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    shop_id: int | str | None = None,
    seller_details: dict[str, Any] | None = None,
    lang: str = "ru",
) -> Path:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    path = _resolve_output(output, f"sellerpro_claim_{normalized_kind}_", ".docx")
    uz = str(lang).lower() == "uz"
    details = dict(seller_details or {})
    document = Document()
    section = document.sections[0]
    section.top_margin = Cm(1.15)
    section.bottom_margin = Cm(1.15)
    section.left_margin = Cm(1.15)
    section.right_margin = Cm(1.15)
    section.header_distance = Cm(0.5)
    section.footer_distance = Cm(0.5)

    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(8.5)
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Arial")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Arial")

    header = document.add_paragraph()
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    mark = header.add_run("⬡ ")
    _set_docx_run_font(mark, bold=True, size=15)
    mark.font.color.rgb = RGBColor(108, 49, 217)
    brand = header.add_run("UZUM MARKET")
    _set_docx_run_font(brand, bold=True, size=13)
    brand.font.color.rgb = RGBColor(108, 49, 217)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(6)
    run = title.add_run("PRETENZIYA" if uz else "ПРЕТЕНЗИЯ")
    _set_docx_run_font(run, bold=True, size=14)

    intro = document.add_paragraph()
    intro.paragraph_format.space_after = Pt(5)
    intro_text = (
        "Quyidagi tovarlar bo‘yicha kompensatsiya to‘lashni so‘rayman. "
        "Maydonlarni yuborishdan oldin sotuvchi ma’lumotlari bilan to‘ldiring."
        if uz
        else "Прошу выплатить компенсацию по перечисленным ниже товарам. "
        "Перед отправкой заполните реквизиты продавца."
    )
    run = intro.add_run(intro_text)
    _set_docx_run_font(run, size=8.5)

    labels = (
        [
            ("Sotuvchi F.I.Sh.", "full_name"),
            ("YaTT / tashkilot", "company"),
            ("JShShIR / STIR", "tax_id"),
            ("Hisob raqami", "bank_account"),
            ("MFO", "mfo"),
            ("Do‘kon ID", "shop_id"),
        ]
        if uz
        else [
            ("Ф.И.О. продавца", "full_name"),
            ("ИП / организация", "company"),
            ("ПИНФЛ / ИНН", "tax_id"),
            ("Расчётный счёт", "bank_account"),
            ("МФО", "mfo"),
            ("ID магазина", "shop_id"),
        ]
    )
    details["shop_id"] = details.get("shop_id") or shop_id or ""
    details_table = document.add_table(rows=3, cols=4)
    details_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    details_table.autofit = False
    widths = [Cm(3.2), Cm(6.2), Cm(3.0), Cm(6.0)]
    for index, (label, key) in enumerate(labels):
        table_row = index // 2
        pair = (index % 2) * 2
        details_table.cell(table_row, pair).width = widths[pair]
        details_table.cell(table_row, pair + 1).width = widths[pair + 1]
        details_table.cell(table_row, pair).text = label
        details_table.cell(table_row, pair + 1).text = _clean(details.get(key)) or "____________________________"
    for row in details_table.rows:
        for index, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                for item in paragraph.runs:
                    _set_docx_run_font(item, bold=index % 2 == 0, size=7.5)
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_borders = tc_pr.first_child_found_in("w:tcBorders")
            if tc_borders is None:
                tc_borders = OxmlElement("w:tcBorders")
                tc_pr.append(tc_borders)
            for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                tag = "w:" + edge
                element = tc_borders.find(qn(tag))
                if element is None:
                    element = OxmlElement(tag)
                    tc_borders.append(element)
                element.set(qn("w:val"), "single")
                element.set(qn("w:sz"), "4")
                element.set(qn("w:color"), "D9E2EA")

    preview_qty = sum(_qty(item.get("quantity")) for item in rows)
    preview_total = sum(float(_num(item.get("total")) or 0) for item in rows)
    preview_incomplete = sum(
        1
        for item in rows
        if _num(item.get("compensation")) is None or _num(item.get("total")) is None
    )
    summary = document.add_paragraph()
    summary.paragraph_format.space_before = Pt(5)
    summary.paragraph_format.space_after = Pt(5)
    summary_text = (
        f"Hujjat tarkibi: {len(rows)} pozitsiya · {preview_qty} dona · hisoblangan summa {_money(preview_total)} so‘m."
        if uz
        else f"Состав претензии: {len(rows)} позиций · {preview_qty} единиц · рассчитанная сумма {_money(preview_total)} сум."
    )
    if preview_incomplete:
        summary_text += (
            f" {preview_incomplete} qator bo‘yicha summa ma’lumot yetishmagani sababli bo‘sh qoldirilgan."
            if uz
            else f" По {preview_incomplete} строкам сумма оставлена пустой из-за отсутствующих данных."
        )
    summary_run = summary.add_run(summary_text)
    _set_docx_run_font(summary_run, bold=True, size=8.2)
    summary_run.font.color.rgb = RGBColor(23, 54, 93)

    reason = "Yo‘qotish" if uz and normalized_kind == "loss" else "Shikastlanish" if uz else "Утеря" if normalized_kind == "loss" else "Повреждение"
    headers = (
        ["Tovar nomi", "Shtrix-kod", "Sabab", "Qoplama*", "Soni", "Jami"]
        if uz
        else ["Название товара", "Штрих-код", "Причина", "Размер возмещения*", "Кол-во", "Итого"]
    )
    table = document.add_table(rows=1, cols=6)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    column_widths = [Cm(8.0), Cm(2.7), Cm(2.2), Cm(2.6), Cm(1.2), Cm(2.5)]
    for index, header_text in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.width = column_widths[index]
        cell.text = header_text
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "E7E7E7")
        cell._tc.get_or_add_tcPr().append(shading)
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for item in paragraph.runs:
                _set_docx_run_font(item, bold=True, size=6.6)

    known_total = 0.0
    total_qty = 0
    incomplete = 0
    for index, item in enumerate(rows, start=1):
        row = table.add_row()
        compensation = _num(item.get("compensation"))
        total = _num(item.get("total"))
        if compensation is None or total is None:
            incomplete += 1
        else:
            known_total += total
        quantity = _qty(item.get("quantity"))
        total_qty += quantity
        title_text = _clean(item.get("title"))
        values = [
            title_text,
            _identifier(item.get("barcode")) or "—",
            reason,
            _money(compensation),
            str(quantity),
            _money(total),
        ]
        for column, value in enumerate(values):
            cell = row.cells[column]
            cell.width = column_widths[column]
            cell.text = value
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if index % 2 == 0:
                shading = OxmlElement("w:shd")
                shading.set(qn("w:fill"), PALE_BLUE)
                cell._tc.get_or_add_tcPr().append(shading)
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT if column == 0 else WD_ALIGN_PARAGRAPH.CENTER
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                for item_run in paragraph.runs:
                    _set_docx_run_font(item_run, size=6.2)
        cant_split = OxmlElement("w:cantSplit")
        row._tr.get_or_add_trPr().append(cant_split)

    total_row = table.add_row()
    total_row.cells[0].merge(total_row.cells[3])
    total_row.cells[0].text = "Umumiy:" if uz else "Итого:"
    total_row.cells[4].text = str(total_qty)
    total_row.cells[5].text = _money(known_total)
    for cell in total_row.cells:
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "E7E7E7")
        cell._tc.get_or_add_tcPr().append(shading)
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for item in paragraph.runs:
                _set_docx_run_font(item, bold=True, size=7)

    table_header = OxmlElement("w:tblHeader")
    table_header.set(qn("w:val"), "true")
    table.rows[0]._tr.get_or_add_trPr().insert(0, table_header)
    note = document.add_paragraph()
    note.paragraph_format.space_before = Pt(4)
    note.paragraph_format.space_after = Pt(2)
    note_text = (
        "* Qoplama miqdori Uzumdagi joriy sotuv narxidan SKU komissiyasi ayrilgan holda hisoblandi."
        if uz
        else "* Размер возмещения рассчитан как текущая стоимость товара в Uzum за вычетом комиссии маркетплейса по SKU."
    )
    if incomplete:
        note_text += (
            f" {incomplete} ta SKU bo‘yicha narx yoki aniq komissiya yo‘q; qiymat taxmin qilinmadi."
            if uz
            else f" По {incomplete} SKU нет цены или точной комиссии; сумма не рассчитана и оставлена пустой."
        )
    run = note.add_run(note_text)
    _set_docx_run_font(run, size=7.3)
    run.italic = True

    signature = document.add_paragraph()
    signature.paragraph_format.space_before = Pt(8)
    signature.add_run(("Sana: ______________    Imzo: ____________________" if uz else "Дата: ______________    Подпись: ____________________"))
    for item in signature.runs:
        _set_docx_run_font(item, size=8.5)

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_run = footer_paragraph.add_run("Seller.pro.uz · Uzum API ma’lumotlari" if uz else "Seller.pro.uz · данные Uzum API")
    _set_docx_run_font(footer_run, size=7)
    footer_run.font.color.rgb = RGBColor(128, 139, 150)

    document.save(path)
    return path


def _group_daily_products(products: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Aggregate finance variants under the canonical Uzum product title."""
    grouped: dict[str, dict[str, Any]] = {}
    for item in products:
        title = _clean(item.get("title")) or "—"
        key = title.casefold()
        row = grouped.setdefault(
            key,
            {
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
                "payout": 0.0,
                "cost_total": 0.0,
                "tax_expense": 0.0,
                "net_profit": 0.0,
                "profit_known": False,
            },
        )
        row["qty"] += float(_num(item.get("qty")) or 0)
        row["revenue"] += float(_num(item.get("revenue")) or 0)
        row["payout"] += float(_num(item.get("payout")) or 0)
        cost = _num(item.get("cost_total"))
        if cost is not None:
            row["cost_total"] += cost
        row["tax_expense"] += float(_num(item.get("tax_expense")) or 0)
        profit = _num(item.get("net_profit"))
        if profit is not None:
            row["net_profit"] += profit
            row["profit_known"] = True
    return sorted(
        grouped.values(),
        key=lambda item: float(item.get("revenue") or 0),
        reverse=True,
    )


def build_daily_finance_workbook(
    payload: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "uz",
) -> Path:
    """Create a two-sheet daily workbook with plain labels and no charts."""

    payload = excel_safe_data(payload)
    path = _resolve_output(output, "sellerpro_daily_", ".xlsx")
    uz = str(lang).lower() == "uz"
    accepted = dict(payload.get("accepted") or {})
    issued = dict(payload.get("issued") or {})
    business = dict(payload.get("business") or {})
    products = _group_daily_products(payload.get("products") or [])
    report_date = _date_label(payload.get("date"))
    shop_label = _clean(payload.get("shop_label") or payload.get("shop_id") or "—")
    complete = bool(payload.get("complete"))

    header_fill = PatternFill("solid", fgColor="5B6065")
    total_fill = PatternFill("solid", fgColor="E7E7E7")
    side = Side(style="thin", color="808080")
    border = Border(left=side, right=side, top=side, bottom=side)

    def style_header(ws: Any, row: int) -> None:
        for cell in ws[row]:
            cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = border
        ws.row_dimensions[row].height = 27

    def style_rows(ws: Any, start: int, end: int) -> None:
        for row in ws.iter_rows(min_row=start, max_row=end):
            for cell in row:
                cell.font = Font(name="Arial", size=9)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border

    wb = Workbook()
    ws = wb.active
    ws.title = "Xulosa" if uz else "Сводка"
    ws.merge_cells("A1:C1")
    ws["A1"] = (
        f"Seller.pro.uz · Kunlik hisobot · {report_date}"
        if uz
        else f"Seller.pro.uz · Дневной отчёт · {report_date}"
    )
    ws["A1"].font = Font(name="Arial", size=15, bold=True)
    ws["A2"] = "Do‘kon" if uz else "Магазин"
    ws["B2"] = shop_label
    ws.append(
        ["Ko‘rsatkich", "Qiymat", "Nimani anglatadi"]
        if uz
        else ["Показатель", "Значение", "Что означает"]
    )
    style_header(ws, 3)
    summary_rows = [
        (
            "Qabul qilingan buyurtmalar" if uz else "Принято заказов",
            int(accepted.get("orders") or 0),
            "Foyda hisobiga kiradi" if uz else "Входит в расчёт прибыли",
        ),
        (
            "Sotilgan birliklar" if uz else "Продано, шт.",
            float(accepted.get("units") or 0),
            "Bekor va qaytarishsiz" if uz else "Без отмен и возвратов",
        ),
        (
            "Tushum" if uz else "Выручка",
            float(business.get("calculation_revenue") or 0),
            "Xarajatlarni ayrishdan oldin" if uz else "До вычета расходов",
        ),
        (
            "To‘lovga" if uz else "К выплате",
            float(business.get("calculation_payout") or 0),
            "Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum",
        ),
        (
            "Tannarx" if uz else "Себестоимость",
            float(business.get("cost_total") or 0),
            "Faqat Uzum purchasePrice" if uz else "Только Uzum purchasePrice",
        ),
        (
            "Soliq" if uz else "Налог",
            float(business.get("tax_expense") or 0),
            f"{float(business.get('tax_percent') or 0):.2f}%"
        ),
        (
            "Uzum xarajatlari" if uz else "Расходы Uzum",
            float(business.get("uzum_expense_deductions") or 0)
            - float(business.get("uzum_expense_refunds") or 0),
            "Xarajat qaytarishlari hisobga olingan"
            if uz
            else "С учётом возвратов расходов",
        ),
        (
            "Tashqi xarajatlar" if uz else "Внешние расходы",
            float(business.get("external_expense_total") or 0),
            "Sozlamalardan" if uz else "Из настроек",
        ),
        (
            "Berilgan buyurtmalar" if uz else "Выдано заказов",
            int(issued.get("orders") or 0),
            "Ma’lumot uchun, foydaga ikkinchi marta kirmaydi"
            if uz
            else "Справочно, повторно в прибыль не входит",
        ),
        (
            "Bekor buyurtmalar" if uz else "Отменено заказов",
            int(payload.get("cancellations") or 0),
            "Alohida tekshirish kerak" if uz else "Нужно проверить отдельно",
        ),
    ]
    for row in summary_rows:
        ws.append(row)
    result_row = ws.max_row + 1
    ws.cell(
        result_row,
        1,
        "Sof foyda" if uz and complete else
        "Ma’lum ma’lumotlar bo‘yicha natija" if uz else
        "Чистая прибыль" if complete else
        "Результат по известным данным",
    )
    ws.cell(result_row, 2, "=B7-B8-B9-B10-B11")
    ws.cell(
        result_row,
        3,
        "Barcha ma’lumotlar to‘liq" if uz and complete else
        "Ayrim tannarx yoki xarajatlar yetishmaydi" if uz else
        "Все данные получены" if complete else
        "Не хватает части себестоимости или расходов",
    )
    style_rows(ws, 4, result_row)
    for row_number in range(4, result_row + 1):
        ws.cell(row_number, 2).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[result_row]:
        cell.fill = total_fill
        cell.font = Font(name="Arial", size=9, bold=True)
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 52
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "3:3"

    ws = wb.create_sheet("Tovarlar" if uz else "Товары")
    headers = (
        ["Tovar nomi", "Soni", "Tushum", "To‘lov", "Tannarx", "Soliq", "Foyda"]
        if uz
        else [
            "Название товара",
            "Кол-во",
            "Выручка",
            "К выплате",
            "Себестоимость",
            "Налог",
            "Прибыль товара",
        ]
    )
    ws.append(headers)
    style_header(ws, 1)
    for item in products:
        ws.append(
            [
                item.get("title"),
                float(item.get("qty") or 0),
                float(item.get("revenue") or 0),
                float(item.get("payout") or 0),
                float(item.get("cost_total") or 0)
                if item.get("profit_known")
                else None,
                float(item.get("tax_expense") or 0),
                float(item.get("net_profit") or 0)
                if item.get("profit_known")
                else None,
            ]
        )
    if not products:
        ws.append([
            "Savdo yo‘q" if uz else "Нет продаж",
            0,
            0,
            0,
            None,
            0,
            None,
        ])
    total_row = ws.max_row + 1
    ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
    for column in range(2, 8):
        letter = get_column_letter(column)
        ws.cell(total_row, column, f"=SUM({letter}2:{letter}{total_row - 1})")
    style_rows(ws, 2, total_row)
    for row_number in range(2, total_row + 1):
        for column in range(3, 8):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[total_row]:
        cell.fill = total_fill
        cell.font = Font(name="Arial", size=9, bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(1, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for index, width in enumerate([61, 12, 18, 18, 18, 18, 25], start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"

    for sheet in wb.worksheets:
        sheet.oddFooter.center.text = (
            "Seller.pro.uz · Uzum API ma’lumotlari"
            if uz
            else "Seller.pro.uz · данные Uzum API"
        )
        sheet.oddFooter.right.text = "Стр. &P / &N"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_daily_finance_pdf(
    payload: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "uz",
) -> Path:
    """Create a plain daily PDF with one summary and one product table."""

    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    path = _resolve_output(output, "sellerpro_daily_", ".pdf")
    uz = str(lang).lower() == "uz"
    regular, bold = _pdf_fonts()
    accepted = dict(payload.get("accepted") or {})
    business = dict(payload.get("business") or {})
    products = _group_daily_products(payload.get("products") or [])
    report_date = _date_label(payload.get("date"))
    shop_label = _clean(payload.get("shop_label") or payload.get("shop_id") or "—")
    complete = bool(payload.get("complete"))
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title="Kunlik hisobot" if uz else "Дневной отчёт",
        author="Seller.pro.uz",
    )
    body = ParagraphStyle(
        "DailyPlain",
        fontName=regular,
        fontSize=8,
        leading=10,
        alignment=TA_LEFT,
    )
    center = ParagraphStyle("DailyCenter", parent=body, alignment=TA_CENTER)
    right = ParagraphStyle("DailyRight", parent=body, alignment=TA_RIGHT)
    title_style = ParagraphStyle(
        "DailyTitle",
        parent=body,
        fontName=bold,
        fontSize=15,
        leading=19,
        spaceAfter=3 * mm,
    )
    section = ParagraphStyle(
        "DailySection",
        parent=body,
        fontName=bold,
        fontSize=11,
        leading=14,
        spaceBefore=3 * mm,
        spaceAfter=2 * mm,
    )

    def paragraph(value: Any, style: ParagraphStyle = body, *, bold_value: bool = False) -> Paragraph:
        text = xml_escape(_clean(value) or "—")
        return Paragraph(f"<b>{text}</b>" if bold_value else text, style)

    def table(rows: list[list[Any]], widths: list[float], *, total: bool = False) -> Table:
        for column_index, cell in enumerate(rows[0]):
            if isinstance(cell, Paragraph):
                header_style = ParagraphStyle(
                    f"DailyHeader{column_index}",
                    parent=cell.style,
                    textColor=colors.white,
                )
                rows[0][column_index] = Paragraph(cell.text, header_style)
        result = Table(rows, colWidths=widths, repeatRows=1)
        commands: list[tuple[Any, ...]] = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#5B6065")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), bold),
            ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#808080")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        if total:
            commands.extend(
                [
                    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E7E7E7")),
                    ("FONTNAME", (0, -1), (-1, -1), bold),
                ]
            )
        result.setStyle(TableStyle(commands))
        return result

    result_label = (
        "Sof foyda" if uz and complete else
        "Ma’lum ma’lumotlar bo‘yicha natija" if uz else
        "Чистая прибыль" if complete else
        "Результат по известным данным"
    )
    story: list[Any] = [
        Paragraph(
            f"Seller.pro.uz · {'Kunlik hisobot' if uz else 'Дневной отчёт'}",
            title_style,
        ),
        Paragraph(
            (
                f"Sana: {report_date} · Do‘kon: {xml_escape(shop_label)}"
                if uz
                else f"Дата: {report_date} · Магазин: {xml_escape(shop_label)}"
            ),
            body,
        ),
        Paragraph("Asosiy" if uz else "Главное", section),
    ]
    summary = [
        [
            paragraph("Ko‘rsatkich" if uz else "Показатель", center, bold_value=True),
            paragraph("Qiymat" if uz else "Значение", center, bold_value=True),
            paragraph("Nimani anglatadi" if uz else "Что означает", center, bold_value=True),
        ],
        [
            paragraph("Buyurtmalar" if uz else "Заказы"),
            paragraph(int(accepted.get("orders") or 0), right),
            paragraph("Qabul qilingan" if uz else "Приняты за день"),
        ],
        [
            paragraph("Sotildi" if uz else "Продано"),
            paragraph(_qty(accepted.get("units")), right),
            paragraph("Bekor va qaytarishsiz" if uz else "Без отмен и возвратов"),
        ],
        [
            paragraph("Tushum" if uz else "Выручка"),
            paragraph(_money(business.get("calculation_revenue")), right),
            paragraph("Xarajatlarni ayrishdan oldin" if uz else "До вычета расходов"),
        ],
        [
            paragraph("To‘lovga" if uz else "К выплате"),
            paragraph(_money(business.get("calculation_payout")), right),
            paragraph("Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum"),
        ],
        [
            paragraph("Tannarx" if uz else "Себестоимость"),
            paragraph(_money(business.get("cost_total")), right),
            paragraph("Faqat Uzum purchasePrice" if uz else "Только Uzum purchasePrice"),
        ],
        [
            paragraph(result_label, bold_value=True),
            paragraph(_money(business.get("net_profit")), right, bold_value=True),
            paragraph(
                "Barcha ma’lumotlar to‘liq" if uz and complete else
                "Ma’lumot yetishmaydi" if uz else
                "Все данные получены" if complete else
                "Не хватает части данных"
            ),
        ],
    ]
    story.extend(
        [
            table(summary, [55 * mm, 50 * mm, 156 * mm], total=True),
            Spacer(1, 3 * mm),
            Paragraph(
                (
                    "<b>Savdo</b> aylanmani, <b>foyda</b> esa barcha ma’lum "
                    "xarajatlardan keyingi qoldiqni ko‘rsatadi."
                    if uz
                    else "<b>Продажи</b> показывают оборот, а <b>прибыль</b> — "
                    "остаток после всех известных расходов."
                ),
                body,
            ),
            Paragraph("Tovarlar" if uz else "Товары", section),
        ]
    )
    product_rows: list[list[Any]] = [
        [
            paragraph("Tovar nomi" if uz else "Название товара", center, bold_value=True),
            paragraph("Soni" if uz else "Кол-во", center, bold_value=True),
            paragraph("Tushum" if uz else "Выручка", center, bold_value=True),
            paragraph("To‘lov" if uz else "К выплате", center, bold_value=True),
            paragraph("Tannarx" if uz else "Себестоимость", center, bold_value=True),
            paragraph("Tovar foydasi" if uz else "Прибыль товара", center, bold_value=True),
        ]
    ]
    for item in products:
        product_rows.append(
            [
                paragraph(item.get("title")),
                paragraph(_qty(item.get("qty")), right),
                paragraph(_money(item.get("revenue")), right),
                paragraph(_money(item.get("payout")), right),
                paragraph(_money(item.get("cost_total")) if item.get("profit_known") else "—", right),
                paragraph(_money(item.get("net_profit")) if item.get("profit_known") else "—", right),
            ]
        )
    if len(product_rows) == 1:
        product_rows.append(
            [
                paragraph("Savdo yo‘q" if uz else "Продаж нет"),
                *[paragraph("—", center) for _ in range(5)],
            ]
        )
    story.append(
        table(
            product_rows,
            [116 * mm, 25 * mm, 33 * mm, 33 * mm, 28 * mm, 32 * mm],
        )
    )
    story.extend(
        [
            Spacer(1, 2 * mm),
            Paragraph(
                (
                    "Tovar foydasi soliqdan keyin, lekin umumiy Uzum va tashqi "
                    "xarajatlarni tovarlarga taqsimlamasdan ko‘rsatiladi."
                    if uz
                    else "Прибыль товара показана после налога, но без "
                    "распределения общих расходов Uzum и внешних расходов."
                ),
                body,
            ),
        ]
    )

    page_width, _ = landscape(A4)

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont(regular, 7)
        canvas.setFillColor(colors.HexColor("#4F4F4F"))
        canvas.drawString(
            12 * mm,
            7 * mm,
            "Seller.pro.uz · Uzum API ma’lumotlari"
            if uz
            else "Seller.pro.uz · данные Uzum API",
        )
        canvas.drawRightString(
            page_width - 12 * mm,
            7 * mm,
            f"Sahifa {document.page}" if uz else f"Страница {document.page}",
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path
