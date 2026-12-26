from __future__ import annotations

"""R74 seller reports facade.

Keep the existing reporting implementation intact while presenting lost goods
in one small seller-facing worksheet. Technical FBO reconciliation stays in
admin diagnostics and is not duplicated into the client workbook.
"""

from pathlib import Path
from typing import Any

import seller_reports_legacy as _legacy

# Preserve the complete historical API surface, including private helpers that
# older parts of the monolith may still reference through ``seller_reports``.
_EXPLICIT_FORWARDERS = {
    "build_compensation_workbook",
    "build_daily_finance_workbook",
    "build_daily_finance_pdf",
}
for _name in dir(_legacy):
    if _name in _EXPLICIT_FORWARDERS or _name.startswith("__"):
        continue
    globals()[_name] = getattr(_legacy, _name)


def build_daily_finance_workbook(*args: Any, **kwargs: Any) -> Path:
    """Compatibility forwarder retained as an explicit report entry point."""

    return _legacy.build_daily_finance_workbook(*args, **kwargs)


def build_daily_finance_pdf(*args: Any, **kwargs: Any) -> Path:
    """Compatibility forwarder retained as an explicit report entry point."""

    return _legacy.build_daily_finance_pdf(*args, **kwargs)


def build_compensation_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    lang: str = "ru",
) -> Path:
    """Create a minimal one-sheet lost-goods workbook.

    Damage reports keep their existing layout. A loss report intentionally
    contains only the fields a seller needs to identify the item and understand
    the quantity/compensation. No technical FBO ledger is added to this file.
    """

    normalized_kind = str(kind).strip().lower()
    if normalized_kind != "loss":
        return _legacy.build_compensation_workbook(
            rows,
            output,
            kind=kind,
            lang=lang,
        )

    safe_rows = _legacy.excel_safe_data(rows)
    path = _legacy._resolve_output(output, "sellerpro_loss_", ".xlsx")
    uz = str(lang or "ru").lower().startswith("uz")

    wb = _legacy.Workbook()
    ws = wb.active
    if ws is None:  # pragma: no cover - openpyxl creates one sheet
        ws = wb.create_sheet()
    ws.title = "Yo‘qolgan tovarlar" if uz else "Потерянные товары"

    headers = (
        [
            "Tovar nomi",
            "Variant / SKU",
            "Shtrix-kod",
            "Yo‘qolgan, dona",
            "1 dona uchun qoplama",
            "Jami",
        ]
        if uz
        else [
            "Название товара",
            "Вариант / SKU",
            "Штрих-код",
            "Потеряно, шт.",
            "Возмещение за 1 шт.",
            "Сумма",
        ]
    )
    if any(item.get("manual_claim_source") == "possible_loss"
           for item in safe_rows if isinstance(item, dict)):
        ws.title = "Tekshirish uchun tafovutlar" if uz else "Расхождения для сверки"
        headers[3:] = (
            ["Tafovut, dona", "Taxminiy narx", "Taxminiy summa"]
            if uz else ["Расхождение, шт.", "Оценка за 1 шт.", "Оценка суммы"]
        )
    widths = [58, 30, 22, 20, 23, 22]

    header_fill = _legacy.PatternFill("solid", fgColor="5B6065")
    total_fill = _legacy.PatternFill("solid", fgColor="EDEDED")
    edge = _legacy.Side(style="thin", color="D9D9D9")
    border = _legacy.Border(left=edge, right=edge, top=edge, bottom=edge)

    for column, label in enumerate(headers, start=1):
        cell = ws.cell(1, column, label)
        cell.font = _legacy.Font(
            name="Arial",
            size=10,
            bold=True,
            color=_legacy.WHITE,
        )
        cell.fill = header_fill
        cell.alignment = _legacy.Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = border
    ws.row_dimensions[1].height = 30

    total_quantity = 0
    known_total = 0.0
    unknown_rows = 0
    data_rows = 0
    for item in safe_rows:
        if not isinstance(item, dict):
            continue
        quantity = _legacy._qty(item.get("quantity"))
        if quantity <= 0:
            continue
        compensation = _legacy._num(item.get("compensation"))
        total = _legacy._num(item.get("total"))
        total_quantity += quantity
        if total is not None:
            known_total += total
        else:
            unknown_rows += 1

        ws.append(
            [
                item.get("title") or "—",
                item.get("sku")
                or _legacy._identifier(item.get("sku_id"))
                or "—",
                _legacy._identifier(item.get("barcode")) or "—",
                quantity,
                compensation,
                total,
            ]
        )
        data_rows += 1
        row_number = ws.max_row
        for column, cell in enumerate(ws[row_number], start=1):
            cell.font = _legacy.Font(name="Arial", size=9)
            cell.border = border
            cell.alignment = _legacy.Alignment(
                horizontal=("left" if column in {1, 2} else "center"),
                vertical="center",
                wrap_text=True,
            )
        ws.row_dimensions[row_number].height = 32

    if data_rows == 0:
        ws.append(
            [
                "Ma’lumot yo‘q" if uz else "Нет данных",
                None,
                None,
                0,
                None,
                None,
            ]
        )
        for cell in ws[2]:
            cell.font = _legacy.Font(name="Arial", size=9)
            cell.border = border
            cell.alignment = _legacy.Alignment(
                vertical="center",
                wrap_text=True,
            )

    total_row = ws.max_row + 1
    label = "Umumiy" if uz else "Итого"
    if unknown_rows:
        label = (f"Ma’lum narxlar bo‘yicha. Narxsiz qatorlar — {unknown_rows}" if uz
                 else f"По известным ценам. Строк без цены — {unknown_rows}")
    ws.cell(total_row, 1, label)
    ws.cell(total_row, 4, total_quantity)
    if data_rows > unknown_rows:
        ws.cell(total_row, 6, known_total)
    for cell in ws[total_row]:
        cell.font = _legacy.Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
        cell.border = border
        cell.alignment = _legacy.Alignment(vertical="center", wrap_text=True)

    # IDs must stay text so Excel never turns long barcodes into scientific
    # notation or strips leading zeroes.
    for column in (2, 3):
        for cell in ws[_legacy.get_column_letter(column)][1 : total_row - 1]:
            cell.number_format = "@"

    for column in (5, 6):
        for cell in ws[_legacy.get_column_letter(column)][1:]:
            cell.number_format = '#,##0;[Red]-#,##0;–'

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{max(1, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[_legacy.get_column_letter(index)].width = width

    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    ws.oddFooter.center.text = "ZUMIQ"
    ws.oddFooter.right.text = "Sahifa &P / &N" if uz else "Стр. &P / &N"

    wb.save(path)
    wb.close()
    return path
