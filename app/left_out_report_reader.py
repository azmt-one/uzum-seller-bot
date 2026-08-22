from __future__ import annotations

"""R104: bounded structural reader for completed Uzum LEFT_OUT XLSX reports.

The reader is admin-only and discovery-only. It downloads only signed HTTPS
files from the exact storage host confirmed by R103, never forwards manager
credentials, never follows redirects, never returns the signed URL/file name,
and never promotes workbook rows to client-visible losses.
"""

import asyncio
import io
import zipfile
from collections.abc import Awaitable, Callable, Mapping, Sequence
from html import escape
from typing import Any
from urllib.parse import urlsplit

import httpx
from openpyxl import load_workbook

from app.loss_source_probe import REPORT_JOB_TYPES, REPORT_REQUEST_PATH

POLICY_VERSION = 104
ALLOWED_REPORT_HOST = "um-seller-docs-prod.storage.yandexcloud.net"
MAX_REPORTS = 2
MAX_DOWNLOAD_BYTES = 20 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 120 * 1024 * 1024
MAX_ZIP_ENTRIES = 3000
MAX_SHEETS = 8
MAX_HEADER_SCAN_ROWS = 25
MAX_HEADER_COLUMNS = 64
MAX_HEADERS_RENDERED = 48


class LeftOutReportReadError(RuntimeError):
    pass


def _repair_read_only_dimensions(sheet: Any) -> bool:
    """Recalculate a worksheet whose producer incorrectly declares A1:A1.

    Some seller-report generators write all cells but leave the worksheet
    dimension at A1. In openpyxl read-only mode that silently hides every real
    row after the first one. The XLSX container is already bounded before this
    function is called, so a one-time forced calculation is safe.
    """

    declared_rows = int(getattr(sheet, "max_row", 0) or 0)
    declared_columns = int(getattr(sheet, "max_column", 0) or 0)
    if declared_rows > 1 or declared_columns > 1:
        return False
    reset = getattr(sheet, "reset_dimensions", None)
    calculate = getattr(sheet, "calculate_dimension", None)
    if not callable(reset) or not callable(calculate):
        return False
    reset()
    calculate(force=True)
    return bool(
        int(getattr(sheet, "max_row", 0) or 0) > declared_rows
        or int(getattr(sheet, "max_column", 0) or 0) > declared_columns
    )


def _text(value: Any, *, limit: int = 160) -> str:
    return " ".join(str(value or "").split())[:limit]


def _enum(value: Any) -> str:
    return _text(value, limit=80).upper()


def _rows(payload: Any) -> list[dict[str, Any]]:
    current = payload
    for _ in range(7):
        if isinstance(current, list):
            return [dict(row) for row in current if isinstance(row, Mapping)]
        if not isinstance(current, Mapping):
            return []
        nested = None
        for key in ("payload", "data", "requests", "content", "items", "rows"):
            value = current.get(key)
            if value is not None and value is not current:
                nested = value
                break
        if nested is None:
            return []
        current = nested
    return []


def _shop_matches(row: Mapping[str, Any], shop_id: int) -> bool:
    params = row.get("params")
    if not isinstance(params, Mapping):
        return True
    values = params.get("shopIds")
    if not isinstance(values, (list, tuple, set)):
        return True
    normalized: set[int] = set()
    for value in values:
        try:
            normalized.add(int(value))
        except (TypeError, ValueError, OverflowError):
            continue
    return not normalized or int(shop_id) in normalized


def _validated_link(row: Mapping[str, Any], shop_id: int) -> tuple[str, str] | None:
    job = _enum(row.get("jobType") or row.get("type"))
    status = _enum(row.get("status") or row.get("state"))
    result = row.get("result")
    if job not in REPORT_JOB_TYPES or status != "COMPLETED":
        return None
    if not isinstance(result, Mapping) or not _shop_matches(row, int(shop_id)):
        return None

    file_name = _text(result.get("fileName"), limit=240).casefold()
    if not file_name.endswith(".xlsx"):
        return None

    link = str(result.get("link") or "").strip()
    parsed = urlsplit(link)
    if parsed.scheme.lower() != "https":
        raise LeftOutReportReadError("report_link_not_https")
    if (parsed.hostname or "").lower().strip(".") != ALLOWED_REPORT_HOST:
        raise LeftOutReportReadError("report_host_not_allowlisted")
    if parsed.port not in (None, 443):
        raise LeftOutReportReadError("report_port_not_allowlisted")
    if parsed.username or parsed.password:
        raise LeftOutReportReadError("report_url_credentials_rejected")
    if not parsed.path:
        raise LeftOutReportReadError("report_path_missing")
    return job, link


async def _load_ready_reports(cabinet: Any, shop_id: int) -> list[dict[str, Any]]:
    found: dict[tuple[str, int], dict[str, Any]] = {}
    for job_type in sorted(REPORT_JOB_TYPES):
        query = f"jobFilter={job_type}&shopIds={int(shop_id)}&page=0&size=100"
        payload = await cabinet.request(
            "GET",
            f"{REPORT_REQUEST_PATH}?{query}",
            audit_shop_id=int(shop_id),
            accept_language="ru",
        )
        for raw in _rows(payload):
            validated = _validated_link(raw, int(shop_id))
            if validated is None:
                continue
            job, _link = validated
            try:
                request_id = int(raw.get("requestId") or raw.get("id") or 0)
            except (TypeError, ValueError, OverflowError):
                request_id = 0
            found[(job, request_id)] = dict(raw)

    reports = list(found.values())
    reports.sort(
        key=lambda row: int(row.get("requestId") or row.get("id") or 0),
        reverse=True,
    )
    return reports[:MAX_REPORTS]


async def download_allowlisted_report(url: str) -> bytes:
    parsed = urlsplit(str(url or "").strip())
    if parsed.scheme.lower() != "https":
        raise LeftOutReportReadError("report_link_not_https")
    if (parsed.hostname or "").lower().strip(".") != ALLOWED_REPORT_HOST:
        raise LeftOutReportReadError("report_host_not_allowlisted")
    if parsed.port not in (None, 443):
        raise LeftOutReportReadError("report_port_not_allowlisted")
    if parsed.username or parsed.password:
        raise LeftOutReportReadError("report_url_credentials_rejected")

    # Intentionally no Authorization/Cookie headers from the manager client.
    headers = {
        "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream;q=0.9,*/*;q=0.1",
        "User-Agent": "Seller.pro.uz LEFT_OUT inspector",
    }
    async with httpx.AsyncClient(
        timeout=httpx.Timeout(35.0, connect=12.0),
        follow_redirects=False,
        trust_env=False,
        headers=headers,
    ) as client:
        async with client.stream("GET", str(url)) as response:
            if response.status_code in {301, 302, 303, 307, 308}:
                raise LeftOutReportReadError("report_redirect_rejected")
            if response.status_code != 200:
                raise LeftOutReportReadError(
                    f"report_download_http_{int(response.status_code)}"
                )
            declared = response.headers.get("content-length")
            if declared:
                try:
                    if int(declared) > MAX_DOWNLOAD_BYTES:
                        raise LeftOutReportReadError("report_download_too_large")
                except ValueError:
                    pass

            chunks: list[bytes] = []
            total = 0
            async for chunk in response.aiter_bytes():
                total += len(chunk)
                if total > MAX_DOWNLOAD_BYTES:
                    raise LeftOutReportReadError("report_download_too_large")
                chunks.append(chunk)

    data = b"".join(chunks)
    if not data:
        raise LeftOutReportReadError("report_download_empty")
    if not data.startswith(b"PK"):
        raise LeftOutReportReadError("report_not_xlsx_zip")
    return data


def _check_xlsx_container(data: bytes) -> None:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            entries = archive.infolist()
            if len(entries) > MAX_ZIP_ENTRIES:
                raise LeftOutReportReadError("report_xlsx_too_many_entries")
            total = sum(max(0, int(info.file_size)) for info in entries)
            if total > MAX_UNCOMPRESSED_BYTES:
                raise LeftOutReportReadError("report_xlsx_uncompressed_too_large")
            if "[Content_Types].xml" not in {info.filename for info in entries}:
                raise LeftOutReportReadError("report_xlsx_content_types_missing")
    except LeftOutReportReadError:
        raise
    except zipfile.BadZipFile as error:
        raise LeftOutReportReadError("report_xlsx_bad_zip") from error


def _safe_header(value: Any) -> str:
    text = _text(value, limit=120)
    if not text:
        return ""
    lowered = text.casefold()
    if "http://" in lowered or "https://" in lowered or "@" in text:
        return "[redacted]"
    return text


def _header_score(headers: Sequence[str]) -> int:
    non_empty = [value for value in headers if value]
    if not non_empty:
        return -1
    keywords = (
        "sku",
        "артикул",
        "штрих",
        "barcode",
        "колич",
        "quantity",
        "qty",
        "причин",
        "reason",
        "статус",
        "status",
        "дата",
        "date",
        "выбыл",
        "выбыв",
        "потер",
        "утер",
        "missing",
        "left",
    )
    bonus = 0
    for value in non_empty:
        folded = value.casefold()
        bonus += sum(4 for token in keywords if token in folded)
    return len(non_empty) * 3 + len(set(non_empty)) + bonus


def _classify_headers(headers: Sequence[str]) -> dict[str, list[str]]:
    roles: dict[str, list[str]] = {
        "sku": [],
        "barcode": [],
        "quantity": [],
        "left_out_or_loss": [],
        "reason_or_status": [],
        "date": [],
        "money_or_compensation": [],
    }
    for header in headers:
        folded = header.casefold()
        if any(token in folded for token in ("sku", "артикул", "offer id", "offer_id")):
            roles["sku"].append(header)
        if any(token in folded for token in ("barcode", "штрих", "баркод")):
            roles["barcode"].append(header)
        if any(token in folded for token in ("колич", "quantity", "qty", "единиц", "дона", "amount")):
            roles["quantity"].append(header)
        if any(
            token in folded
            for token in (
                "потер",
                "утер",
                "недост",
                "выбыл",
                "выбыв",
                "missing",
                "left out",
                "left_out",
                "yo'qol",
                "yoqol",
                "списан",
            )
        ):
            roles["left_out_or_loss"].append(header)
        if any(token in folded for token in ("причин", "reason", "статус", "status", "тип", "type")):
            roles["reason_or_status"].append(header)
        if any(token in folded for token in ("дата", "date", "time", "время", "сана")):
            roles["date"].append(header)
        if any(token in folded for token in ("компен", "compens", "сумма", "стоим", "price", "sum")):
            roles["money_or_compensation"].append(header)
    return {key: values[:12] for key, values in roles.items() if values}


def inspect_xlsx_structure(data: bytes) -> dict[str, Any]:
    _check_xlsx_container(data)
    try:
        workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as error:
        raise LeftOutReportReadError("report_xlsx_open_failed") from error

    sheets: list[dict[str, Any]] = []
    try:
        for sheet in workbook.worksheets[:MAX_SHEETS]:
            dimension_repaired = _repair_read_only_dimensions(sheet)
            max_col = min(max(1, int(sheet.max_column or 1)), MAX_HEADER_COLUMNS)
            best_row = 0
            best_headers: list[str] = []
            best_score = -1
            for row_number, row in enumerate(
                sheet.iter_rows(
                    min_row=1,
                    max_row=MAX_HEADER_SCAN_ROWS,
                    min_col=1,
                    max_col=max_col,
                    values_only=True,
                ),
                start=1,
            ):
                headers = [_safe_header(value) for value in row]
                score = _header_score(headers)
                if score > best_score:
                    best_score = score
                    best_row = row_number
                    best_headers = [value for value in headers if value][
                        :MAX_HEADERS_RENDERED
                    ]

            sheets.append(
                {
                    "title": _safe_header(sheet.title),
                    "rows": int(sheet.max_row or 0),
                    "columns": int(sheet.max_column or 0),
                    "header_row": int(best_row),
                    "headers": best_headers,
                    "roles": _classify_headers(best_headers),
                    "dimension_repaired": bool(dimension_repaired),
                }
            )
    finally:
        workbook.close()

    return {"format": "xlsx", "sheets": sheets}


async def inspect_ready_left_out_reports(
    cabinet: Any,
    shop_id: int,
    *,
    downloader: Callable[[str], Awaitable[bytes]] = download_allowlisted_report,
) -> dict[str, Any]:
    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")

    ready = await _load_ready_reports(cabinet, normalized_shop)
    inspected: list[dict[str, Any]] = []
    for row in ready:
        validated = _validated_link(row, normalized_shop)
        if validated is None:
            continue
        job, link = validated
        raw = await downloader(link)
        structure = await asyncio.to_thread(inspect_xlsx_structure, raw)
        try:
            request_id = int(row.get("requestId") or row.get("id") or 0)
        except (TypeError, ValueError, OverflowError):
            request_id = 0
        inspected.append(
            {
                "job_type": job,
                "request_id": request_id,
                "bytes": len(raw),
                "format": structure.get("format") or "unknown",
                "sheets": structure.get("sheets") or [],
            }
        )

    return {
        "policy_version": POLICY_VERSION,
        "shop_id": normalized_shop,
        "read_only": True,
        "fbo_only": True,
        "allowed_host": ALLOWED_REPORT_HOST,
        "ready_reports": len(ready),
        "downloaded_reports": len(inspected),
        "reports": inspected,
        "signed_links_exposed": False,
        "filenames_exposed": False,
        "row_values_exposed": False,
        "client_loss_state_changed": False,
        "fbs_dbs_requests": 0,
    }


def _render_roles(roles: Any) -> str:
    if not isinstance(roles, Mapping) or not roles:
        return "none"
    chunks: list[str] = []
    for role, values in roles.items():
        if not isinstance(values, (list, tuple)) or not values:
            continue
        rendered = "/".join(escape(_text(value, limit=80)) for value in values[:6])
        if rendered:
            chunks.append(f"{escape(_text(role, limit=40))}={rendered}")
    return "; ".join(chunks) or "none"


def render_left_out_structure(result: Mapping[str, Any]) -> str:
    reports = result.get("reports")
    rows = reports if isinstance(reports, list) else []
    lines = [
        "📦 <b>R104 · LEFT_OUT XLSX structure</b>",
        "",
        f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
        f"• Разрешённый host: <code>{escape(_text(result.get('allowed_host'), limit=253))}</code>",
        "• Скачивание: <b>только HTTPS, без manager Authorization/Cookie, без редиректов</b>.",
        "• Signed URL, имя файла и строки товаров: <b>не выводятся</b>.",
        f"• Готовых отчётов: <b>{int(result.get('ready_reports') or 0)}</b> · разобрано: <b>{int(result.get('downloaded_reports') or 0)}</b>",
    ]

    if not rows:
        lines.extend(["", "❌ Готовые LEFT_OUT XLSX не удалось разобрать."])
        return "\n".join(lines)

    for index, report in enumerate(rows, start=1):
        job = escape(_text(report.get("job_type"), limit=80) or "UNKNOWN")
        lines.extend(
            [
                "",
                f"<b>#{index} · {job}</b>",
                f"• Размер: <b>{int(report.get('bytes') or 0)}</b> bytes · формат: <code>{escape(_text(report.get('format'), limit=20))}</code>",
            ]
        )
        sheets = report.get("sheets")
        if not isinstance(sheets, list) or not sheets:
            lines.append("• Листы: none")
            continue
        for sheet_index, sheet in enumerate(sheets, start=1):
            if not isinstance(sheet, Mapping):
                continue
            title = escape(_text(sheet.get("title"), limit=80) or f"Sheet {sheet_index}")
            headers = sheet.get("headers")
            header_values = headers if isinstance(headers, list) else []
            rendered_headers = ", ".join(
                escape(_text(value, limit=100)) for value in header_values[:24]
            ) or "none"
            lines.extend(
                [
                    f"• Лист <code>{title}</code>: rows≈{int(sheet.get('rows') or 0)} · cols≈{int(sheet.get('columns') or 0)} · header row={int(sheet.get('header_row') or 0)}",
                    f"  Заголовки: <code>{rendered_headers}</code>",
                    f"  Роли: <code>{_render_roles(sheet.get('roles'))}</code>",
                ]
            )

    lines.extend(
        [
            "",
            "ℹ️ R104 пока определяет только контракт XLSX. Ни одна строка отчёта ещё не объявляется потерей.",
        ]
    )
    return "\n".join(lines)


__all__ = [
    "ALLOWED_REPORT_HOST",
    "POLICY_VERSION",
    "LeftOutReportReadError",
    "_repair_read_only_dimensions",
    "download_allowlisted_report",
    "inspect_xlsx_structure",
    "inspect_ready_left_out_reports",
    "render_left_out_structure",
]
