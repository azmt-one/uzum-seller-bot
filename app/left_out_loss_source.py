from __future__ import annotations

"""R111: confirmed positive loss rows from an official Uzum LEFT_OUT XLSX.

The manager cabinet already exposes completed ``LEFT_OUT_REPORT`` documents.
Unlike the deprecated product ``quantityMissing`` counter and the inferred FBO
movement gap, a positive row in this report is direct Uzum evidence.  This
module intentionally authorizes positive rows only: an absent, empty, bounded,
ambiguous or partially parsed report can never prove that a shop has zero
losses. Generic quantity columns in stock/sales exports are not accepted as a
loss register, even when Uzum writes a broken ``A1:A1`` worksheet dimension.
"""

import asyncio
import hashlib
import io
import math
import re
import unicodedata
from collections.abc import Awaitable, Callable, Mapping, MutableMapping, Sequence
from decimal import Decimal, InvalidOperation
from typing import Any

from openpyxl import load_workbook

from app.left_out_report_reader import (
    LeftOutReportReadError,
    _check_xlsx_container,
    _load_ready_reports,
    _repair_read_only_dimensions,
    _validated_link,
    download_allowlisted_report,
)

POLICY_VERSION = 111
OFFICIAL_SOURCE = "official_left_out_report"
SOURCE_ENDPOINT = "/seller/documents/requests:LEFT_OUT_REPORT"
MAPPING_STRATEGY = "r111_explicit_loss_semantics_positive_register"

MAX_SHEETS = 8
MAX_HEADER_SCAN_ROWS = 25
MAX_COLUMNS = 64
MAX_DATA_ROWS = 100_000
MAX_IDENTIFIER_LENGTH = 160
MAX_TITLE_LENGTH = 500

_SPACE_RE = re.compile(r"\s+")
_PUNCTUATION_RE = re.compile(r"[^0-9a-zа-яёўқғҳіїє]+", re.IGNORECASE)
_TOTAL_MARKERS = frozenset(
    {
        "итого",
        "всего",
        "total",
        "grand total",
        "jami",
        "жами",
        "umumiy",
    }
)
_DATE_SCOPE_KEYS = frozenset(
    {
        "datefrom",
        "dateto",
        "fromdate",
        "todate",
        "startdate",
        "enddate",
        "periodfrom",
        "periodto",
    }
)
_LOSS_CONTEXT_TOKENS = (
    "потер",
    "утер",
    "недост",
    "выбыл",
    "выбыв",
    "missing",
    "left out",
    "leftout",
    "yo qol",
    "yoqol",
    "списан",
)


class LeftOutLossParseError(LeftOutReportReadError):
    pass


def _header(value: Any) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold().replace("ё", "е")
    text = _PUNCTUATION_RE.sub(" ", text)
    return _SPACE_RE.sub(" ", text).strip()


def _display_text(value: Any, *, limit: int) -> str:
    if value is None or isinstance(value, bool):
        return ""
    text = _SPACE_RE.sub(" ", unicodedata.normalize("NFKC", str(value))).strip()
    if text.startswith(("=", "+", "-", "@")):
        return ""
    return text[:limit]


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)[:MAX_IDENTIFIER_LENGTH]
    if isinstance(value, float):
        if not math.isfinite(value):
            return ""
        if value.is_integer():
            return str(int(value))[:MAX_IDENTIFIER_LENGTH]
    text = _display_text(value, limit=MAX_IDENTIFIER_LENGTH)
    if not text or text.startswith("="):
        return ""
    return text


def _decimal(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, str) and value.lstrip().startswith("="):
        return None
    text = str(value).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        number = Decimal(text)
    except (InvalidOperation, TypeError, ValueError):
        return None
    return number if number.is_finite() else None


def _positive_integer(value: Any) -> int | None:
    number = _decimal(value)
    if number is None or number <= 0 or number != number.to_integral_value():
        return None
    try:
        result = int(number)
    except (TypeError, ValueError, OverflowError):
        return None
    return result if result <= 1_000_000_000 else None


def _nonnegative_money(value: Any) -> float | None:
    number = _decimal(value)
    if number is None or number < 0:
        return None
    try:
        result = float(number)
    except (TypeError, ValueError, OverflowError):
        return None
    return result if math.isfinite(result) else None


def _contains_any(text: str, tokens: Sequence[str]) -> bool:
    return any(token in text for token in tokens)


def _has_explicit_loss_context(value: Any) -> bool:
    return _contains_any(_header(value), _LOSS_CONTEXT_TOKENS)


def _column_role(header: str) -> str:
    if not header:
        return ""
    title_like = _contains_any(
        header,
        ("название", "наименование", "номи", "name", "title", "вариант"),
    )
    if _contains_any(header, ("штрих код", "штрихкод", "barcode", "bar code", "баркод")):
        return "barcode"
    if _contains_any(
        header,
        (
            "артикул продавца",
            "seller sku",
            "seller article",
            "offer id",
            "offerid",
            "код продавца",
        ),
    ):
        return "seller_item_code"
    if not title_like and (
        header in {"sku", "sku id", "id sku", "sku uzum", "код sku"}
        or header.startswith("sku id ")
        or header.endswith(" sku id")
        or header in {"артикул sku", "код sku uzum", "идентификатор sku"}
    ):
        return "sku_id"
    if not title_like and header in {"артикул", "article", "offer"}:
        return "seller_item_code"
    if _contains_any(header, ("product id", "id товара", "id товар", "товар id")):
        return "product_id"
    if title_like and _contains_any(header, ("sku", "вариант", "модификац", "variant")):
        return "sku_title"
    if title_like and _contains_any(header, ("товар", "product", "махсул", "mahsul")):
        return "product_title"
    if header in {"наименование", "название", "товар"}:
        return "product_title"

    quantity_like = _contains_any(
        header,
        (
            "колич",
            "quantity",
            " qty",
            "qty ",
            " штук",
            "штук ",
            " шт",
            "шт ",
            "единиц",
            "дона",
            "units",
            "count",
        ),
    ) or header in {"qty", "amount", "кол во"}
    loss_like = _contains_any(header, _LOSS_CONTEXT_TOKENS)
    if loss_like and (
        quantity_like
        or header
        in {
            "потеряно",
            "утеряно",
            "недостача",
            "выбыло",
            "missing",
            "left out",
            "yoqolgan",
        }
    ):
        return "loss_quantity"
    if quantity_like and not _contains_any(
        header,
        ("сумм", "стоим", "цена", "price", "money", "компен", "возмещ"),
    ):
        return "quantity"
    if _contains_any(header, ("компен", "возмещ", "compens", "reimburse", "qoplam")):
        return "compensation"
    return ""


def _header_contract(
    values: Sequence[Any],
    *,
    sheet_loss_context: bool,
) -> dict[str, Any]:
    roles: dict[str, list[int]] = {}
    normalized: list[str] = []
    for index, value in enumerate(values):
        header = _header(value)
        normalized.append(header)
        role = _column_role(header)
        if role:
            roles.setdefault(role, []).append(index)

    identity_roles = [
        role
        for role in ("sku_id", "barcode", "seller_item_code")
        if roles.get(role)
    ]
    explicit_quantity = list(roles.get("loss_quantity") or [])
    generic_quantity = list(roles.get("quantity") or [])
    quantity_columns = explicit_quantity or generic_quantity
    explicit_loss_context = bool(explicit_quantity or sheet_loss_context)
    valid_quantity = bool(explicit_quantity) or bool(
        sheet_loss_context and len(generic_quantity) == 1
    )
    score = (
        (100 if identity_roles else 0)
        + (80 if explicit_quantity else 50 if valid_quantity else 0)
        + len(identity_roles) * 8
        + (8 if roles.get("product_title") else 0)
        + (5 if roles.get("sku_title") else 0)
        + (4 if roles.get("compensation") else 0)
        + sum(1 for value in normalized if value)
    )
    return {
        "roles": roles,
        "identity_roles": identity_roles,
        "quantity_columns": quantity_columns,
        "explicit_loss_context": explicit_loss_context,
        "valid": bool(identity_roles and valid_quantity and explicit_loss_context),
        "ambiguous_quantity": bool(not explicit_quantity and len(generic_quantity) > 1),
        "score": score,
    }


def _first_cell(values: Sequence[Any], columns: Sequence[int]) -> Any:
    for index in columns:
        if 0 <= index < len(values) and values[index] not in (None, ""):
            return values[index]
    return None


def _is_total_row(values: Sequence[Any]) -> bool:
    for value in values:
        normalized = _header(value)
        if normalized in _TOTAL_MARKERS or any(
            normalized.startswith(marker + " ") for marker in _TOTAL_MARKERS
        ):
            return True
    return False


def _critical_formula(value: Any) -> bool:
    return isinstance(value, str) and value.lstrip().startswith("=")


def _aliases(row: Mapping[str, Any]) -> list[tuple[str, str]]:
    result: list[tuple[str, str]] = []
    for field in ("sku_id", "barcode", "seller_item_code"):
        value = _identifier(row.get(field))
        if value:
            result.append((field, value.casefold()))
    return result


def _group_rows(rows: Sequence[dict[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    grouped: list[dict[str, Any]] = []
    alias_index: dict[tuple[str, str], int] = {}
    conflicts = 0
    for source in rows:
        aliases = _aliases(source)
        matches = {alias_index[alias] for alias in aliases if alias in alias_index}
        if len(matches) > 1:
            conflicts += 1
            continue
        if matches:
            target_index = next(iter(matches))
            target = grouped[target_index]
            target["missing"] = int(target.get("missing") or 0) + int(source["missing"])
            if source.get("official_compensation_total") is not None:
                current = target.get("official_compensation_total")
                target["official_compensation_total"] = float(current or 0.0) + float(
                    source["official_compensation_total"]
                )
            for field in (
                "sku_id",
                "barcode",
                "seller_item_code",
                "product_id",
                "product_title",
                "sku_title",
            ):
                if not target.get(field) and source.get(field):
                    target[field] = source[field]
        else:
            target_index = len(grouped)
            target = dict(source)
            grouped.append(target)
        for alias in _aliases(target):
            previous = alias_index.get(alias)
            if previous is not None and previous != target_index:
                conflicts += 1
                continue
            alias_index[alias] = target_index
    return grouped, conflicts


def parse_left_out_xlsx(
    data: bytes,
    *,
    job_type: str,
    request_id: int,
) -> dict[str, Any]:
    """Parse one bounded report without ever authorizing an empty result."""

    _check_xlsx_container(data)
    try:
        workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    except Exception as error:
        raise LeftOutLossParseError("left_out_xlsx_open_failed") from error

    candidates: list[dict[str, Any]] = []
    sheet_limit_hit = len(workbook.worksheets) > MAX_SHEETS
    any_dimension_repaired = False
    any_explicit_loss_context = False
    try:
        for sheet_index, sheet in enumerate(workbook.worksheets[:MAX_SHEETS]):
            dimension_repaired = _repair_read_only_dimensions(sheet)
            any_dimension_repaired = bool(
                any_dimension_repaired or dimension_repaired
            )
            max_column = min(max(1, int(sheet.max_column or 1)), MAX_COLUMNS)
            sheet_loss_context = _has_explicit_loss_context(sheet.title)
            any_explicit_loss_context = bool(
                any_explicit_loss_context or sheet_loss_context
            )
            best: dict[str, Any] | None = None
            for row_number, values in enumerate(
                sheet.iter_rows(
                    min_row=1,
                    max_row=MAX_HEADER_SCAN_ROWS,
                    min_col=1,
                    max_col=max_column,
                    values_only=True,
                ),
                start=1,
            ):
                contract = _header_contract(
                    values,
                    sheet_loss_context=sheet_loss_context,
                )
                if not contract["valid"]:
                    continue
                candidate = {
                    "sheet_index": sheet_index,
                    "sheet_title": _display_text(sheet.title, limit=120),
                    "sheet": sheet,
                    "header_row": row_number,
                    "max_column": max_column,
                    "column_limit_hit": int(sheet.max_column or 0) > MAX_COLUMNS,
                    "row_limit_hit": int(sheet.max_row or 0) - row_number > MAX_DATA_ROWS,
                    "dimension_repaired": bool(dimension_repaired),
                    "sheet_loss_context": bool(sheet_loss_context),
                    **contract,
                }
                if best is None or int(candidate["score"]) > int(best["score"]):
                    best = candidate
            if best is not None:
                candidates.append(best)

        if not candidates:
            return {
                "rows": [],
                "parse_complete": False,
                "positive_rows": 0,
                "positive_units": 0,
                "rejected_rows": 0,
                "dimension_repaired": bool(any_dimension_repaired),
                "explicit_loss_context": bool(any_explicit_loss_context),
                "reason": "left_out_contract_not_found",
                "job_type": str(job_type),
                "request_id": int(request_id),
            }

        candidates.sort(
            key=lambda item: (int(item["score"]), -int(item["sheet_index"])),
            reverse=True,
        )
        chosen = candidates[0]
        tied = sum(1 for item in candidates if int(item["score"]) == int(chosen["score"])) > 1
        roles = chosen["roles"]
        raw_rows: list[dict[str, Any]] = []
        rejected_rows = 0
        scanned_rows = 0
        compensation_rejected = 0
        end_row = min(
            int(chosen["sheet"].max_row or chosen["header_row"]),
            int(chosen["header_row"]) + MAX_DATA_ROWS,
        )
        for values in chosen["sheet"].iter_rows(
            min_row=int(chosen["header_row"]) + 1,
            max_row=end_row,
            min_col=1,
            max_col=int(chosen["max_column"]),
            values_only=True,
        ):
            if not any(value not in (None, "") for value in values):
                continue
            scanned_rows += 1
            if _is_total_row(values):
                continue
            quantity_value = _first_cell(values, chosen["quantity_columns"])
            if quantity_value in (None, ""):
                continue
            if _critical_formula(quantity_value):
                rejected_rows += 1
                continue
            quantity = _positive_integer(quantity_value)
            if quantity is None:
                # A literal zero is not an invalid positive row; it simply does
                # not authorize a zero-loss conclusion.
                number = _decimal(quantity_value)
                if number == 0:
                    continue
                rejected_rows += 1
                continue

            row: dict[str, Any] = {"missing": quantity}
            identity_formula = False
            for role in ("sku_id", "barcode", "seller_item_code"):
                value = _first_cell(values, roles.get(role) or [])
                identity_formula = identity_formula or _critical_formula(value)
                normalized = _identifier(value)
                if normalized:
                    row[role] = normalized
            if identity_formula or not _aliases(row):
                rejected_rows += 1
                continue

            product_id = _identifier(_first_cell(values, roles.get("product_id") or []))
            if product_id:
                row["product_id"] = product_id
            product_title = _display_text(
                _first_cell(values, roles.get("product_title") or []),
                limit=MAX_TITLE_LENGTH,
            )
            sku_title = _display_text(
                _first_cell(values, roles.get("sku_title") or []),
                limit=MAX_TITLE_LENGTH,
            )
            if product_title:
                row["product_title"] = product_title
            if sku_title:
                row["sku_title"] = sku_title

            compensation_value = _first_cell(values, roles.get("compensation") or [])
            if compensation_value not in (None, ""):
                compensation = _nonnegative_money(compensation_value)
                if compensation is None:
                    compensation_rejected += 1
                else:
                    row["official_compensation_total"] = compensation
            raw_rows.append(row)

        grouped, identity_conflicts = _group_rows(raw_rows)
        grouped.sort(
            key=lambda row: (
                -int(row.get("missing") or 0),
                str(row.get("product_title") or "").casefold(),
                str(row.get("sku_id") or row.get("barcode") or row.get("seller_item_code") or ""),
            )
        )
        parse_complete = bool(
            grouped
            and not sheet_limit_hit
            and not bool(chosen["column_limit_hit"])
            and not bool(chosen["row_limit_hit"])
            and not tied
            and rejected_rows == 0
            and identity_conflicts == 0
        )
        return {
            "rows": grouped,
            "parse_complete": parse_complete,
            "positive_rows": len(grouped),
            "positive_units": sum(int(row.get("missing") or 0) for row in grouped),
            "rejected_rows": int(rejected_rows),
            "identity_conflicts": int(identity_conflicts),
            "compensation_rejected": int(compensation_rejected),
            "rows_scanned": int(scanned_rows),
            "candidate_sheets": len(candidates),
            "selected_sheet": str(chosen["sheet_title"]),
            "selected_header_row": int(chosen["header_row"]),
            "sheet_limit_hit": bool(sheet_limit_hit),
            "column_limit_hit": bool(chosen["column_limit_hit"]),
            "row_limit_hit": bool(chosen["row_limit_hit"]),
            "ambiguous_sheet": bool(tied),
            "dimension_repaired": bool(chosen["dimension_repaired"]),
            "explicit_loss_context": bool(chosen["explicit_loss_context"]),
            "reason": "ok" if parse_complete else "left_out_parse_incomplete",
            "job_type": str(job_type),
            "request_id": int(request_id),
        }
    finally:
        workbook.close()


def _report_has_bounded_dates(report: Mapping[str, Any]) -> bool:
    params = report.get("params")
    if not isinstance(params, Mapping):
        return False
    for key, value in params.items():
        normalized = _header(key).replace(" ", "")
        if normalized in _DATE_SCOPE_KEYS and value not in (None, "", 0, "0"):
            return True
    return False


async def load_latest_left_out_losses(
    cabinet: Any,
    shop_id: int,
    *,
    downloader: Callable[[str], Awaitable[bytes]] = download_allowlisted_report,
) -> dict[str, Any]:
    """Load exactly one newest completed report to avoid cross-report doubles."""

    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")
    ready = await _load_ready_reports(cabinet, normalized_shop)
    if not ready:
        return {
            "attempted": True,
            "available": False,
            "rows": [],
            "positive_rows": 0,
            "positive_units": 0,
            "parse_complete": False,
            "scope_complete": False,
            "zero_authoritative": False,
            "reason": "left_out_report_not_ready",
        }

    report = max(
        ready,
        key=lambda row: int(row.get("requestId") or row.get("id") or 0),
    )
    validated = _validated_link(report, normalized_shop)
    if validated is None:  # pragma: no cover - _load_ready_reports already validates
        raise LeftOutLossParseError("left_out_ready_report_invalid")
    job_type, link = validated
    request_id = int(report.get("requestId") or report.get("id") or 0)
    data = await downloader(link)
    parsed = await asyncio.to_thread(
        parse_left_out_xlsx,
        data,
        job_type=job_type,
        request_id=request_id,
    )
    bounded_dates = _report_has_bounded_dates(report)
    positive = int(parsed.get("positive_rows") or 0) > 0
    parse_complete = bool(parsed.get("parse_complete"))
    scope_complete = bool(positive and parse_complete and not bounded_dates)
    return {
        **parsed,
        "attempted": True,
        "available": positive,
        "scope_complete": scope_complete,
        "positive_authoritative": scope_complete,
        "zero_authoritative": False,
        "bounded_dates": bounded_dates,
        "report_sha256": hashlib.sha256(data).hexdigest(),
        "reports_considered": len(ready),
        "reports_downloaded": 1,
        "signed_link_exposed": False,
        "filename_exposed": False,
    }


def _existing_alias_index(
    merged: Mapping[Any, Mapping[str, Any]],
) -> dict[tuple[str, str], set[Any]]:
    result: dict[tuple[str, str], set[Any]] = {}
    for key, row in merged.items():
        if not isinstance(row, Mapping):
            continue
        for alias in _aliases(row):
            result.setdefault(alias, set()).add(key)
    return result


def merge_left_out_rows(
    result: Mapping[str, Any],
    *,
    merged: MutableMapping[Any, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
) -> tuple[int, int]:
    """Project direct rows into the shared model and retire weaker positives."""

    raw_rows = result.get("rows")
    rows = [dict(row) for row in raw_rows if isinstance(row, Mapping)] if isinstance(raw_rows, list) else []
    if not rows:
        return 0, 0

    # Once the official positive register is available, inferred/deprecated
    # missing counters cannot be added to its exact total. Damage fields and
    # stock enrichment remain untouched.
    for existing in merged.values():
        if not isinstance(existing, dict):
            continue
        existing["missing"] = 0
        existing["confirmed_loss"] = False
        existing["claim_eligible"] = False

    alias_index = _existing_alias_index(merged)
    merged_rows = 0
    merged_units = 0
    for source in rows:
        aliases = _aliases(source)
        matches: set[Any] = set()
        for alias in aliases:
            matches.update(alias_index.get(alias) or ())
        target_key: Any | None = next(iter(matches)) if len(matches) == 1 else None
        if target_key is not None and isinstance(merged.get(target_key), dict):
            target = merged[target_key]
        else:
            target = dict(source)
            base_key = str(row_key(target) or "official_left_out")
            target_key = base_key
            suffix = 1
            while target_key in merged:
                suffix += 1
                target_key = f"{base_key}:left_out:{suffix}"
            merged[target_key] = target

        for field in (
            "sku_id",
            "barcode",
            "seller_item_code",
            "product_id",
            "product_title",
            "sku_title",
            "official_compensation_total",
        ):
            if source.get(field) not in (None, ""):
                target[field] = source[field]
        quantity = int(source.get("missing") or 0)
        target.update(
            {
                "missing": quantity,
                "missing_source": OFFICIAL_SOURCE,
                "data_source": OFFICIAL_SOURCE,
                "evidence_level": OFFICIAL_SOURCE,
                "confirmed_loss": True,
                "claim_eligible": True,
                "reconciliation_complete": True,
                "left_out_job_type": str(result.get("job_type") or ""),
                "left_out_request_id": int(result.get("request_id") or 0),
                "left_out_report_sha256": str(result.get("report_sha256") or ""),
            }
        )
        for alias in _aliases(target):
            alias_index.setdefault(alias, set()).add(target_key)
        merged_rows += 1
        merged_units += quantity
    return merged_rows, merged_units


def apply_left_out_status(
    result: Mapping[str, Any],
    *,
    scan_status: dict[str, Any],
    rows: int,
    units: int,
) -> None:
    complete_positive = bool(
        rows > 0
        and units > 0
        and result.get("parse_complete")
        and result.get("scope_complete")
    )
    scan_status.update(
        {
            "history_left_out_policy_version": POLICY_VERSION,
            "history_left_out_attempted": bool(result.get("attempted")),
            "history_left_out_available": bool(rows > 0),
            "history_left_out_parse_complete": bool(result.get("parse_complete")),
            "history_left_out_scope_complete": bool(result.get("scope_complete")),
            "history_left_out_positive_authoritative": complete_positive,
            "history_left_out_rows": int(rows),
            "history_left_out_units": int(units),
            "history_left_out_rejected_rows": int(result.get("rejected_rows") or 0),
            "history_left_out_identity_conflicts": int(result.get("identity_conflicts") or 0),
            "history_left_out_bounded_dates": bool(result.get("bounded_dates")),
            "history_left_out_dimension_repaired": bool(result.get("dimension_repaired")),
            "history_left_out_explicit_loss_context": bool(
                result.get("explicit_loss_context")
            ),
            "history_left_out_job_type": str(result.get("job_type") or ""),
            "history_left_out_request_id": int(result.get("request_id") or 0),
            "history_left_out_report_sha256": str(result.get("report_sha256") or ""),
            "history_left_out_error": str(result.get("reason") or ""),
            "history_left_out_zero_authoritative": False,
        }
    )
    if rows <= 0:
        return
    scan_status.update(
        {
            "missing_field_present": True,
            "missing_data_available": True,
            "missing_source": OFFICIAL_SOURCE,
            "history_attempted": True,
            "history_available": True,
            "history_sources_loaded": True,
            "history_model_supported": True,
            "history_scope_complete": complete_positive,
            "history_authoritative": complete_positive,
            "history_zero_authoritative": False,
            "history_partial_verified": not complete_positive,
            "history_candidate_rows": int(rows),
            "history_candidate_units": int(units),
            "history_formula_version": max(
                int(scan_status.get("history_formula_version") or 0),
                POLICY_VERSION,
            ),
            "history_mapping_strategy": MAPPING_STRATEGY,
            "history_error": "" if complete_positive else "left_out_parse_incomplete",
        }
    )


async def merge_latest_left_out_losses(
    cabinet: Any,
    shop_id: int,
    *,
    scan_status: dict[str, Any],
    merged: MutableMapping[Any, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
    downloader: Callable[[str], Awaitable[bytes]] = download_allowlisted_report,
) -> dict[str, Any]:
    result = await load_latest_left_out_losses(
        cabinet,
        int(shop_id),
        downloader=downloader,
    )
    rows, units = merge_left_out_rows(result, merged=merged, row_key=row_key)
    apply_left_out_status(result, scan_status=scan_status, rows=rows, units=units)
    return result


__all__ = [
    "MAPPING_STRATEGY",
    "OFFICIAL_SOURCE",
    "POLICY_VERSION",
    "SOURCE_ENDPOINT",
    "LeftOutLossParseError",
    "apply_left_out_status",
    "load_latest_left_out_losses",
    "merge_latest_left_out_losses",
    "merge_left_out_rows",
    "parse_left_out_xlsx",
]
