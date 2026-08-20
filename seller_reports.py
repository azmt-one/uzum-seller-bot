from __future__ import annotations

"""R93 seller reports facade.

Keep the existing reporting implementation intact while presenting lost goods
in one small seller-facing worksheet. Technical FBO reconciliation stays in
admin diagnostics and is not duplicated into the client workbook.

R93 adds one truth boundary: a verified R92 lower bound is visibly labelled as
a minimum and is never presented with the same wording as an exact loss count.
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


LOWER_BOUND_SOURCE = "historical_fbo_verified_lower_bound"


def build_daily_finance_workbook(*args: Any, **kwargs: Any) -> Path:
    """Compatibility forwarder retained as an explicit report entry point."""

    return _legacy.build_daily_finance_workbook(*args, **kwargs)


def build_daily_finance_pdf(*args: Any, **kwargs: Any) -> Path:
    """Compatibility forwarder retained as an explicit report entry point."""

    return _legacy.build_daily_finance_pdf(*args, **kwargs)


def _is_lower_bound_row(item: Any) -> bool:
    return bool(
        isinstance(item, dict)
        and (
            item.get("verified_lower_bound") is True
            or str(item.get("missing_source") or item.get("data_source") or "")
            == LOWER_BOUND_SOURCE
        )
    )


def build_compensation_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    lang: str = "ru",
) -> Path:
    """Create a minimal seller-facing lost-goods workbook.

    Damage reports keep their existing layout. Exact loss reports remain the
    existing six-column format. If at least one row is an R92 verified lower
    bound, the workbook gains a visible warning and a row-level status column
    so the minimum cannot be mistaken for an exact quantity.
    """

    normalized_kind = str(kind).strip().lower()
    if normalized_kind != "loss":
        return _legacy.build_compensation_workbook(
            rows,
            output,
            kind=kind,
            lang=lang,
        )

    has_lower_bound = any(_is_lower_bound_row(item) for item in rows)
    safe_rows = _legacy.excel_safe_data(rows)
    path = _legacy._resolve_output(output, "sellerpro_loss_", ".xlsx")
    uz = str(lang or "ru").lower().startswith("uz")

    wb = _legacy.Workbook()
    ws = wb.active
    if ws is None:  # pragma: no cover - openpyxl creates one sheet
        ws = wb.create_sheet()
    ws.title = "Yo‘qolgan tovarlar" if uz else "Потерянные товары"

    if has_lower_bound:
        headers = (
            [
                "Tovar nomi",
                "Variant / SKU",
                "Shtrix-kod",
                "Miqdor, dona",
                "1 dona uchun qoplama",
                "Jami",
                "Ma’lumot holati",
            ]
            if uz
            else [
                "Название товара",
                "Вариант / SKU",
                "Штрих-код",
                "Количество, шт.",
                "Возмещение за 1 шт.",
                "Сумма",
                "Статус данных",
            ]
        )
        widths = [52, 27, 21, 16, 22, 21, 30]
    else:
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
        widths = [58, 30, 22, 16, 23, 22]

    header_fill = _legacy.PatternFill("solid", fgColor="5B6065")
    warning_fill = _legacy.PatternFill("solid", fgColor="FFF2CC")
    total_fill = _legacy.PatternFill("solid", fgColor="EDEDED")
    edge = _legacy.Side(style="thin", color="D9D9D9")
    border = _legacy.Border(left=edge, right=edge, top=edge, bottom=edge)

    if has_lower_bound:
        warning = (
            "⚠ Tasdiqlangan minimal yo‘qotish ko‘rsatilgan. Ayrim eski FBO "
            "qabul satrlari SKU bilan bog‘lanmagan, shuning uchun haqiqiy "
            "miqdor yuqoriroq bo‘lishi mumkin. Nol tasdiqlanmagan."
            if uz
            else "⚠ Показан подтверждённый минимум потерь. Часть старых строк "
            "FBO-приёмки не сопоставлена с SKU, поэтому фактическое количество "
            "может быть выше. Нулевой результат в этом режиме не подтверждается."
        )
        ws.cell(1, 1, warning)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        warning_cell = ws.cell(1, 1)
        warning_cell.font = _legacy.Font(name="Arial", size=9, bold=True)
        warning_cell.fill = warning_fill
        warning_cell.alignment = _legacy.Alignment(vertical="center", wrap_text=True)
        warning_cell.border = border
        ws.row_dimensions[1].height = 44
        header_row = 2
    else:
        header_row = 1

    for column, label in enumerate(headers, start=1):
        cell = ws.cell(header_row, column, label)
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
    ws.row_dimensions[header_row].height = 30

    total_quantity = 0
    known_total = 0.0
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

        values: list[Any] = [
            item.get("title") or "—",
            item.get("sku")
            or _legacy._identifier(item.get("sku_id"))
            or "—",
            _legacy._identifier(item.get("barcode")) or "—",
            quantity,
            compensation,
            total,
        ]
        if has_lower_bound:
            values.append(
                (
                    "Tasdiqlangan minimum"
                    if uz
                    else "Подтверждённый минимум"
                )
                if _is_lower_bound_row(item)
                else ("Tasdiqlangan" if uz else "Подтверждено")
            )
        ws.append(values)
        data_rows += 1
        row_number = ws.max_row
        for column, cell in enumerate(ws[row_number], start=1):
            cell.font = _legacy.Font(name="Arial", size=9)
            cell.border = border
            cell.alignment = _legacy.Alignment(
                horizontal=("left" if column in {1, 2, 7} else "center"),
                vertical="center",
                wrap_text=True,
            )
        ws.row_dimensions[row_number].height = 32

    if data_rows == 0:
        empty_values: list[Any] = [
            "Ma’lumot yo‘q" if uz else "Нет данных",
            None,
            None,
            0,
            None,
            None,
        ]
        if has_lower_bound:
            empty_values.append("—")
        ws.append(empty_values)
        for cell in ws[ws.max_row]:
            cell.font = _legacy.Font(name="Arial", size=9)
            cell.border = border
            cell.alignment = _legacy.Alignment(
                vertical="center",
                wrap_text=True,
            )

    data_last_row = ws.max_row
    total_row = data_last_row + 1
    ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
    ws.cell(total_row, 4, total_quantity)
    ws.cell(total_row, 6, known_total)
    for cell in ws[total_row]:
        cell.font = _legacy.Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
        cell.border = border
        cell.alignment = _legacy.Alignment(vertical="center", wrap_text=True)

    # IDs must stay text so Excel never turns long barcodes into scientific
    # notation or strips leading zeroes.
    for column in (2, 3):
        for row_number in range(header_row + 1, data_last_row + 1):
            ws.cell(row_number, column).number_format = "@"

    for column in (5, 6):
        for row_number in range(header_row + 1, total_row + 1):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'

    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = f"A{header_row}:{_legacy.get_column_letter(len(headers))}{data_last_row}"
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[_legacy.get_column_letter(index)].width = width

    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.oddFooter.center.text = "Seller.pro.uz"
    ws.oddFooter.right.text = "Стр. &P / &N"

    wb.save(path)
    wb.close()
    return path
