from __future__ import annotations

"""R93 seller reports facade.

Keep the existing reporting implementation intact while presenting lost goods
in one small seller-facing worksheet. Technical FBO reconciliation stays in
admin diagnostics and is not duplicated into the client workbook.

R93 adds two truth boundaries:

* a verified R92 lower bound is preserved as a seller-visible mathematical
  minimum instead of being discarded by the older ``confirmed_loss=False``
  guard, without presenting that minimum as an Uzum decision;
* historical compensation always starts from ``sale_price`` when the loss
  pipeline already stored a net ``price``, preventing a second commission
  deduction.
"""

from pathlib import Path
from typing import Any, Iterable

import seller_reports_legacy as _legacy

# Preserve the complete historical API surface, including private helpers that
# older parts of the monolith may still reference through ``seller_reports``.
_EXPLICIT_FORWARDERS = {
    "build_compensation_workbook",
    "build_daily_finance_workbook",
    "build_daily_finance_pdf",
    "prepare_compensation_rows",
}
for _name in dir(_legacy):
    if _name in _EXPLICIT_FORWARDERS or _name.startswith("__"):
        continue
    globals()[_name] = getattr(_legacy, _name)


LOWER_BOUND_SOURCE = "historical_fbo_verified_lower_bound"
HISTORICAL_SOURCE = "historical_fbo_reconciliation"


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


def _gross_price_view(source: dict[str, Any]) -> dict[str, Any]:
    """Restore the gross sale price before the report applies commission once."""

    row = dict(source)
    source_name = str(row.get("missing_source") or row.get("data_source") or "")
    sale_price = _legacy._num(row.get("sale_price"))
    if source_name in {HISTORICAL_SOURCE, LOWER_BOUND_SOURCE} and sale_price is not None and sale_price > 0:
        row["price"] = sale_price
    return row


def _validated_lower_bound_surrogate(source: dict[str, Any]) -> dict[str, Any] | None:
    """Build an internal validation view accepted by the legacy arithmetic gate.

    The surrogate exists only for calling the existing strict ledger validator;
    all lower-bound provenance is restored immediately on the prepared output.
    """

    if not _is_lower_bound_row(source):
        return None
    if source.get("verified_lower_bound") is not True:
        return None
    if str(source.get("lower_bound_reason") or "") != "invoice_only_additive_uncertainty":
        return None
    if source.get("confirmed_loss") is not False:
        return None
    if source.get("claim_eligible") is not False:
        return None
    if source.get("reconciliation_complete") is not False:
        return None
    if str(source.get("missing_source") or source.get("data_source") or "") != LOWER_BOUND_SOURCE:
        return None

    row = _gross_price_view(source)
    row["evidence_level"] = "historical_fbo_reconciliation"
    row["data_source"] = HISTORICAL_SOURCE
    row["missing_source"] = HISTORICAL_SOURCE
    row["claim_eligible"] = True
    row["reconciliation_complete"] = True
    row["confirmed_loss"] = True
    return row


def prepare_compensation_rows(
    stock_rows: Iterable[dict[str, Any]],
    *,
    kind: str,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Prepare exact rows plus explicitly-labelled R92 verified minimum rows."""

    source_rows = [dict(row) for row in stock_rows if isinstance(row, dict)]
    normalized_kind = str(kind).strip().lower()

    # The historical loss merger keeps ``sale_price`` (gross) and may replace
    # ``price`` with a net compensation value for compatibility. The legacy
    # report applies commission itself, so always restore gross price first.
    exact_input = [_gross_price_view(row) for row in source_rows]
    exact_rows, exact_summary = _legacy.prepare_compensation_rows(
        exact_input,
        kind=kind,
    )
    if normalized_kind != "loss":
        return exact_rows, exact_summary

    lower_rows: list[dict[str, Any]] = []
    for source in source_rows:
        surrogate = _validated_lower_bound_surrogate(source)
        if surrogate is None:
            continue
        prepared, _summary = _legacy.prepare_compensation_rows(
            [surrogate],
            kind="loss",
        )
        for row in prepared:
            row["verified_lower_bound"] = True
            row["lower_bound_reason"] = "invoice_only_additive_uncertainty"
            row["missing_source"] = LOWER_BOUND_SOURCE
            row["data_source"] = LOWER_BOUND_SOURCE
            row["evidence_level"] = "fbo_movement_verified_lower_bound_invoice_only"
            row["claim_eligible"] = False
            row["reconciliation_complete"] = False
            row["confirmed_loss"] = False
            lower_rows.append(row)

    combined = [*exact_rows, *lower_rows]
    combined.sort(
        key=lambda item: (
            -int(item.get("quantity") or 0),
            str(item.get("title") or "").casefold(),
            str(item.get("sku_id") or item.get("barcode") or ""),
        )
    )
    missing_compensation = sum(
        1 for row in combined if row.get("compensation") is None
    )
    known_total = sum(
        int(row.get("total") or 0)
        for row in combined
        if row.get("total") is not None
    )
    return combined, {
        "kind": "loss",
        "rows": len(combined),
        "quantity": sum(int(row.get("quantity") or 0) for row in combined),
        "known_total": known_total,
        "missing_compensation": missing_compensation,
        "complete": missing_compensation == 0,
        "verified_lower_bound_rows": len(lower_rows),
        "verified_lower_bound_units": sum(
            int(row.get("quantity") or 0) for row in lower_rows
        ),
        "exact_rows": len(exact_rows),
    }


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
    so the minimum cannot be mistaken for an exact quantity or Uzum decision.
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
                "Hisobiy qoplama / 1 dona",
                "Hisobiy jami",
                "Ma’lumot holati",
            ]
            if uz
            else [
                "Название товара",
                "Вариант / SKU",
                "Штрих-код",
                "Количество, шт.",
                "Расчётное возмещение за 1 шт.",
                "Расчётная сумма",
                "Статус данных",
            ]
        )
        widths = [50, 26, 21, 16, 25, 22, 38]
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
            "⚠ Mavjud ma’lumotlar bo‘yicha matematik tekshirilgan minimal "
            "yo‘qotish ko‘rsatilgan. Bu aniq yakuniy miqdor ham, Uzum qarori "
            "ham emas. Ayrim eski FBO qabul satrlari SKU bilan bog‘lanmagan, "
            "shuning uchun haqiqiy miqdor yuqoriroq bo‘lishi mumkin. Nol "
            "tasdiqlanmagan. Qoplama summasi hisobiy."
            if uz
            else "⚠ Показан математически проверенный минимум потерь по "
            "доступным данным. Это не точное итоговое количество и не решение "
            "Uzum. Часть старых строк FBO-приёмки не сопоставлена с SKU, поэтому "
            "фактическое количество может быть выше. Нулевой результат не "
            "подтверждается. Сумма возмещения расчётная."
        )
        ws.cell(1, 1, warning)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        warning_cell = ws.cell(1, 1)
        warning_cell.font = _legacy.Font(name="Arial", size=9, bold=True)
        warning_cell.fill = warning_fill
        warning_cell.alignment = _legacy.Alignment(vertical="center", wrap_text=True)
        warning_cell.border = border
        ws.row_dimensions[1].height = 58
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
                    "Matematik minimum; Uzum qarori emas"
                    if uz
                    else "Математический минимум; не решение Uzum"
                )
                if _is_lower_bound_row(item)
                else (
                    "To‘liq FBO solishtiruvi"
                    if uz
                    else "Полная FBO-сверка"
                )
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
        ws.row_dimensions[row_number].height = 36 if has_lower_bound else 32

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
