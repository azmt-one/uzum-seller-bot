from __future__ import annotations

import argparse
import json
import math
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


BOT_SHEET = "Потерянные SKU"
LEDGER_SHEET = "FBO ledger"
HEADERS = {
    "barcode": {"barcode", "bar code", "штрих код", "штрих-код", "штрихкод", "shtrix kod", "shtrix-kod"},
    "qty": {"qty", "quantity", "missing", "quantity missing", "потеряно", "количество", "кол-во", "yoqolgan", "yo'qolgan", "yo‘qolgan"},
    "amount": {"amount", "sum", "total", "сумма", "стоимость", "сумма потерь", "оценка суммы"},
    "price": {"price", "unit price", "цена", "цена за единицу", "нарх"},
    "title": {"product", "product title", "title", "name", "товар", "название", "наименование", "mahsulot"},
    "sku_id": {"sku", "sku id", "sku_id", "sku-id"},
}


@dataclass(frozen=True)
class LossRow:
    barcode: str
    qty: int
    amount: float = 0.0
    title: str = ""
    sku_id: str = ""
    price: float = 0.0


@dataclass(frozen=True)
class ParityRow:
    barcode: str
    bot_qty: int
    market_qty: int
    qty_diff: int
    bot_amount: float
    market_amount: float
    amount_diff: float
    status: str
    title: str
    sku_id: str
    accepted: int = 0
    total_sold: int = 0
    terminal_fbs_dbs: int = 0
    fbo_sold: int = 0
    current_stock: int = 0
    seller_returns: int = 0
    buyer_returns_in_transit: int = 0
    compensated: int = 0
    accounted: int = 0
    calculated_missing: int = 0
    complete: str = ""
    reason: str = ""


def _norm(value: Any) -> str:
    text = str(value or "").strip().casefold().replace("ё", "е")
    text = text.replace("’", "'").replace("`", "'")
    return re.sub(r"\s+", " ", re.sub(r"[_/\\]+", " ", text))


def _number(value: Any) -> float:
    if value is None or isinstance(value, bool):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else 0.0
    text = re.sub(r"[^0-9.+\-Ee]", "", str(value).strip().replace(" ", "").replace(",", "."))
    try:
        result = float(text)
    except (TypeError, ValueError):
        return 0.0
    return result if math.isfinite(result) else 0.0


def _int(value: Any) -> int:
    return max(0, int(round(_number(value))))


def _barcode(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and math.isfinite(value) and value.is_integer():
        return str(int(value))
    text = str(value).strip().replace(" ", "")
    if re.fullmatch(r"\d+", text):
        return text
    try:
        number = Decimal(text.replace(",", "."))
    except (InvalidOperation, ValueError):
        digits = re.sub(r"\D", "", text)
        return digits if len(digits) >= 6 else ""
    return str(int(number)) if number.is_finite() and number == number.to_integral_value() else ""


def _safe(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        return value
    text = str(value)
    return "'" + text if text.startswith(("=", "+", "-", "@")) else text


def _find_col(headers: Sequence[Any], aliases: set[str]) -> int | None:
    values = [_norm(value) for value in headers]
    for index, value in enumerate(values):
        if value in aliases:
            return index
    for index, value in enumerate(values):
        if any(alias in value for alias in aliases if len(alias) >= 5):
            return index
    return None


def _detect_header(ws: Any, max_rows: int = 30) -> tuple[int, dict[str, int]]:
    best: tuple[int, int, dict[str, int]] | None = None
    for row_no, values in enumerate(ws.iter_rows(min_row=1, max_row=min(max_rows, ws.max_row), values_only=True), 1):
        cols: dict[str, int] = {}
        for field, aliases in HEADERS.items():
            column = _find_col(values, aliases)
            if column is not None:
                cols[field] = column
        score = (3 if "barcode" in cols else 0) + (3 if "qty" in cols else 0) + len(cols)
        if best is None or score > best[0]:
            best = (score, row_no, cols)
    if best is None or "barcode" not in best[2] or "qty" not in best[2]:
        raise ValueError(f"Could not detect barcode/quantity columns in sheet {ws.title!r}")
    return best[1], best[2]


def _aggregate(rows: list[LossRow]) -> dict[str, LossRow]:
    grouped: dict[str, LossRow] = {}
    for row in rows:
        previous = grouped.get(row.barcode)
        if previous is None:
            grouped[row.barcode] = row
            continue
        grouped[row.barcode] = LossRow(
            barcode=row.barcode,
            qty=previous.qty + row.qty,
            amount=previous.amount + row.amount,
            title=previous.title or row.title,
            sku_id=previous.sku_id or row.sku_id,
            price=previous.price or row.price,
        )
    return grouped


def read_market_plus(path: str | Path) -> dict[str, LossRow]:
    wb = load_workbook(Path(path), read_only=True, data_only=True)
    candidates: list[tuple[int, Any, int, dict[str, int]]] = []
    for ws in wb.worksheets:
        try:
            header_row, cols = _detect_header(ws)
        except ValueError:
            continue
        candidates.append((len(cols), ws, header_row, cols))
    if not candidates:
        raise ValueError("Market Plus workbook has no detectable loss table")
    _score, ws, header_row, cols = max(candidates, key=lambda item: item[0])
    rows: list[LossRow] = []
    for values in ws.iter_rows(min_row=header_row + 1, values_only=True):
        barcode = _barcode(values[cols["barcode"]] if cols["barcode"] < len(values) else None)
        qty = _int(values[cols["qty"]] if cols["qty"] < len(values) else None)
        if not barcode or qty <= 0:
            continue
        amount = _number(values[cols["amount"]]) if "amount" in cols and cols["amount"] < len(values) else 0.0
        price = _number(values[cols["price"]]) if "price" in cols and cols["price"] < len(values) else 0.0
        if amount <= 0 and price > 0:
            amount = price * qty
        rows.append(LossRow(
            barcode=barcode,
            qty=qty,
            amount=amount,
            title=str(values[cols["title"]] or "") if "title" in cols and cols["title"] < len(values) else "",
            sku_id=str(values[cols["sku_id"]] or "") if "sku_id" in cols and cols["sku_id"] < len(values) else "",
            price=price,
        ))
    return _aggregate(rows)


def _header_map(ws: Any) -> dict[str, int]:
    return {_norm(value): index for index, value in enumerate(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))}


def _pick(columns: Mapping[str, int], *names: str) -> int | None:
    for name in names:
        if _norm(name) in columns:
            return columns[_norm(name)]
    return None


def read_bot_diagnostic(path: str | Path) -> tuple[dict[str, LossRow], dict[str, dict[str, Any]]]:
    wb = load_workbook(Path(path), read_only=True, data_only=True)
    if BOT_SHEET not in wb.sheetnames:
        raise ValueError(f"Bot diagnostic has no {BOT_SHEET!r} sheet")
    ws = wb[BOT_SHEET]
    cols = _header_map(ws)
    barcode_col = _pick(cols, "Штрих-код", "barcode")
    qty_col = _pick(cols, "Потеряно", "missing")
    if barcode_col is None or qty_col is None:
        raise ValueError("Bot loss sheet has no barcode/missing columns")
    amount_col = _pick(cols, "Оценка суммы", "estimated_amount")
    title_col = _pick(cols, "Товар", "product_title")
    sku_col = _pick(cols, "SKU ID", "sku_id")
    price_col = _pick(cols, "Цена", "price")
    rows: list[LossRow] = []
    for values in ws.iter_rows(min_row=2, values_only=True):
        barcode = _barcode(values[barcode_col] if barcode_col < len(values) else None)
        qty = _int(values[qty_col] if qty_col < len(values) else None)
        if not barcode or qty <= 0:
            continue
        rows.append(LossRow(
            barcode=barcode,
            qty=qty,
            amount=_number(values[amount_col]) if amount_col is not None and amount_col < len(values) else 0.0,
            title=str(values[title_col] or "") if title_col is not None and title_col < len(values) else "",
            sku_id=str(values[sku_col] or "") if sku_col is not None and sku_col < len(values) else "",
            price=_number(values[price_col]) if price_col is not None and price_col < len(values) else 0.0,
        ))

    ledger: dict[str, dict[str, Any]] = {}
    if LEDGER_SHEET in wb.sheetnames:
        ls = wb[LEDGER_SHEET]
        lc = _header_map(ls)
        fields = {
            "barcode": ("Штрих-код", "barcode"), "accepted": ("Принято FBO", "accepted"),
            "total_sold": ("quantitySold всего", "total_sold"), "terminal_fbs_dbs": ("Завершено FBS/DBS", "terminal_fbs_dbs"),
            "fbo_sold": ("Продажи FBO", "fbo_sold"), "current_stock": ("Текущие состояния FBO", "current_stock"),
            "seller_returns": ("Возвраты продавцу", "seller_returns"), "buyer_returns_in_transit": ("Возвраты в пути", "buyer_returns_in_transit"),
            "compensated": ("Компенсировано", "compensated"), "accounted": ("Учтено", "accounted"),
            "calculated_missing": ("Расчётная потеря", "calculated_missing"), "complete": ("Строка полностью сверена", "complete"),
            "reason": ("Причина/статус", "reason"),
        }
        indices = {field: _pick(lc, *names) for field, names in fields.items()}
        barcode_index = indices["barcode"]
        if barcode_index is not None:
            for values in ls.iter_rows(min_row=2, values_only=True):
                barcode = _barcode(values[barcode_index] if barcode_index < len(values) else None)
                if not barcode:
                    continue
                item: dict[str, Any] = {}
                for field, index in indices.items():
                    if field == "barcode" or index is None or index >= len(values):
                        continue
                    item[field] = values[index]
                ledger[barcode] = item
    return _aggregate(rows), ledger


def compare_losses(bot: Mapping[str, LossRow], market: Mapping[str, LossRow], ledger: Mapping[str, Mapping[str, Any]] | None = None) -> list[ParityRow]:
    trace = ledger or {}
    result: list[ParityRow] = []
    for barcode in sorted(set(bot) | set(market)):
        b = bot.get(barcode, LossRow(barcode, 0))
        m = market.get(barcode, LossRow(barcode, 0))
        qty_diff = b.qty - m.qty
        amount_diff = b.amount - m.amount
        if b.qty == 0:
            status = "market_plus_only"
        elif m.qty == 0:
            status = "bot_only"
        elif qty_diff != 0:
            status = "qty_mismatch"
        elif b.amount > 0 and m.amount > 0 and abs(amount_diff) >= 1:
            status = "amount_mismatch"
        else:
            status = "match"
        row = trace.get(barcode, {})
        result.append(ParityRow(
            barcode=barcode, bot_qty=b.qty, market_qty=m.qty, qty_diff=qty_diff,
            bot_amount=b.amount, market_amount=m.amount, amount_diff=amount_diff,
            status=status, title=b.title or m.title, sku_id=b.sku_id or m.sku_id,
            accepted=_int(row.get("accepted")), total_sold=_int(row.get("total_sold")),
            terminal_fbs_dbs=_int(row.get("terminal_fbs_dbs")), fbo_sold=_int(row.get("fbo_sold")),
            current_stock=_int(row.get("current_stock")), seller_returns=_int(row.get("seller_returns")),
            buyer_returns_in_transit=_int(row.get("buyer_returns_in_transit")), compensated=_int(row.get("compensated")),
            accounted=_int(row.get("accounted")), calculated_missing=_int(row.get("calculated_missing")),
            complete=str(row.get("complete") or ""), reason=str(row.get("reason") or ""),
        ))
    return result


REPORT_HEADERS = [
    "Штрих-код", "Товар", "SKU ID", "BOT qty", "Market Plus qty", "Разница qty",
    "BOT сумма", "Market Plus сумма", "Разница суммы", "Статус",
    "Принято FBO", "quantitySold всего", "Завершено FBS/DBS", "Продажи FBO",
    "Текущий остаток", "Возвраты продавцу", "Возвраты в пути", "Компенсировано",
    "Учтено", "Расчётная потеря", "Полностью сверено", "Причина",
]


def _row_values(row: ParityRow) -> list[Any]:
    return [_safe(value) for value in (
        row.barcode, row.title, row.sku_id, row.bot_qty, row.market_qty, row.qty_diff,
        row.bot_amount, row.market_amount, row.amount_diff, row.status,
        row.accepted, row.total_sold, row.terminal_fbs_dbs, row.fbo_sold, row.current_stock,
        row.seller_returns, row.buyer_returns_in_transit, row.compensated, row.accounted,
        row.calculated_missing, row.complete, row.reason,
    )]


def build_workbook(rows: Sequence[ParityRow], summary: Mapping[str, Any]) -> bytes:
    from io import BytesIO
    wb = Workbook()
    wb.remove(wb.active)
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(color="FFFFFF", bold=True)
    groups = [
        ("Сверка", rows),
        ("Разное количество", [row for row in rows if row.status == "qty_mismatch"]),
        ("Только Market Plus", [row for row in rows if row.status == "market_plus_only"]),
        ("Только бот", [row for row in rows if row.status == "bot_only"]),
        ("Разная сумма", [row for row in rows if row.status == "amount_mismatch"]),
    ]
    for title, subset in groups:
        ws = wb.create_sheet(title)
        ws.append(REPORT_HEADERS)
        for row in subset:
            ws.append(_row_values(row))
        for cell in ws[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 44
        for col in range(3, 23):
            ws.column_dimensions[chr(64 + col)].width = 18
    meta = wb.create_sheet("Итоги")
    meta.append(["Показатель", "Значение"])
    for key, value in summary.items():
        meta.append([key, _safe(value)])
    for cell in meta[1]:
        cell.fill, cell.font = header_fill, header_font
    meta.column_dimensions["A"].width = 38
    meta.column_dimensions["B"].width = 28
    output = BytesIO()
    wb.save(output)
    return output.getvalue()


def summarize(rows: Sequence[ParityRow]) -> dict[str, Any]:
    bot_skus = sum(row.bot_qty > 0 for row in rows)
    market_skus = sum(row.market_qty > 0 for row in rows)
    comparable = sum(row.bot_qty > 0 and row.market_qty > 0 for row in rows)
    exact_qty = sum(row.bot_qty > 0 and row.market_qty > 0 and row.bot_qty == row.market_qty for row in rows)
    return {
        "bot_skus": bot_skus, "bot_units": sum(row.bot_qty for row in rows), "bot_amount": sum(row.bot_amount for row in rows),
        "market_skus": market_skus, "market_units": sum(row.market_qty for row in rows), "market_amount": sum(row.market_amount for row in rows),
        "qty_mismatch_skus": sum(row.status == "qty_mismatch" for row in rows),
        "market_plus_only_skus": sum(row.status == "market_plus_only" for row in rows),
        "bot_only_skus": sum(row.status == "bot_only" for row in rows),
        "amount_mismatch_skus": sum(row.status == "amount_mismatch" for row in rows),
        "exact_qty_skus": exact_qty,
        "qty_parity_pct": round((exact_qty / comparable * 100.0) if comparable else 100.0, 2),
        "perfect_parity": bool(bot_skus == market_skus and all(row.status == "match" for row in rows)),
    }


def run(bot_path: str | Path, market_path: str | Path, out_path: str | Path) -> dict[str, Any]:
    bot, ledger = read_bot_diagnostic(bot_path)
    market = read_market_plus(market_path)
    rows = compare_losses(bot, market, ledger)
    summary = summarize(rows)
    Path(out_path).write_bytes(build_workbook(rows, summary))
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="Compare Seller Pro loss diagnostic with Market Plus by barcode")
    parser.add_argument("--bot", required=True, help="Seller Pro loss_diagnostic_*.xlsx")
    parser.add_argument("--market-plus", required=True, help="Market Plus lost-products XLSX")
    parser.add_argument("--out", default="loss_parity.xlsx", help="Output XLSX")
    parser.add_argument("--strict", action="store_true", help="Exit 2 unless parity is exact")
    args = parser.parse_args()
    summary = run(args.bot, args.market_plus, args.out)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 2 if args.strict and not summary["perfect_parity"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
