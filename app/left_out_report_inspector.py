from __future__ import annotations

"""Safe admin-only inspection of completed Uzum LEFT_OUT reports.

R103 reads existing completed reports only.  It never creates a report, never
changes client loss state and never exposes the signed download URL.  Report
files are downloaded without the manager Authorization header, with SSRF and
size guards, then inspected structurally so the real Uzum column contract can be
established before any row is promoted as a loss.
"""

import asyncio
import csv
import io
import ipaddress
import socket
import zipfile
from collections.abc import Awaitable, Callable, Mapping, Sequence
from html import escape
from typing import Any
from urllib.parse import urljoin, urlsplit

import httpx
from openpyxl import load_workbook

from app.loss_source_probe import REPORT_JOB_TYPES, REPORT_REQUEST_PATH

POLICY_VERSION = 103
MAX_DOWNLOAD_BYTES = 25 * 1024 * 1024
MAX_REDIRECTS = 4
MAX_REPORTS_TO_INSPECT = 2
MAX_HEADERS = 48
MAX_SHEETS = 8


class LeftOutReportError(RuntimeError):
    pass


def _text(value: Any, *, limit: int = 160) -> str:
    return " ".join(str(value or "").split())[:limit]


def _enum(value: Any) -> str:
    text = _text(value, limit=80).upper()
    return text if text else ""


def _mapping_rows(payload: Any) -> list[dict[str, Any]]:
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


def _ready_reports(rows: Sequence[Mapping[str, Any]], shop_id: int) -> list[dict[str, Any]]:
    selected: list[dict[str, Any]] = []
    for raw in rows:
        job = _enum(raw.get("jobType") or raw.get("type"))
        status = _enum(raw.get("status") or raw.get("state"))
        result = raw.get("result")
        if job not in REPORT_JOB_TYPES or status != "COMPLETED":
            continue
        if not isinstance(result, Mapping):
            continue
        link = str(result.get("link") or "").strip()
        if not link or not _shop_matches(raw, int(shop_id)):
            continue
        selected.append(dict(raw))

    def sort_key(row: Mapping[str, Any]) -> tuple[int, int]:
        try:
            date_started = int(row.get("dateStarted") or row.get("dateCreated") or 0)
        except (TypeError, ValueError, OverflowError):
            date_started = 0
        try:
            request_id = int(row.get("requestId") or row.get("id") or 0)
        except (TypeError, ValueError, OverflowError):
            request_id = 0
        return date_started, request_id

    selected.sort(key=sort_key, reverse=True)
    return selected[:MAX_REPORTS_TO_INSPECT]


def _host_is_public_literal(host: str) -> bool:
    try:
        address = ipaddress.ip_address(host)
    except ValueError:
        return True
    return not (
        address.is_private
        or address.is_loopback
        or address.is_link_local
        or address.is_multicast
        or address.is_reserved
        or address.is_unspecified
    )


async def _validate_public_https_url(url: str) -> None:
    parsed = urlsplit(str(url or "").strip())
    if parsed.scheme.lower() != "https" or not parsed.hostname:
        raise LeftOutReportError("report_download_url_not_https")
    if parsed.username or parsed.password:
        raise LeftOutReportError("report_download_url_credentials_rejected")
    host = parsed.hostname
    if not _host_is_public_literal(host):
        raise LeftOutReportError("report_download_private_host_rejected")
    try:
        infos = await asyncio.to_thread(
            socket.getaddrinfo,
            host,
            parsed.port or 443,
            type=socket.SOCK_STREAM,
        )
    except OSError as error:
        raise LeftOutReportError("report_download_dns_failed") from error
    addresses: set[str] = set()
    for info in infos:
        try:
            addresses.add(str(info[4][0]))
        except (IndexError, TypeError):
            continue
    if not addresses:
        raise LeftOutReportError("report_download_dns_empty")
    for value in addresses:
        try:
            address = ipaddress.ip_address(value)
        except ValueError:
            raise LeftOutReportError("report_download_dns_invalid") from None
        if (
            address.is_private
            or address.is_loopback
            or address.is_link_local
            or address.is_multicast
            or address.is_reserved
            or address.is_unspecified
        ):
            raise LeftOutReportError("report_download_private_dns_rejected")


async def download_signed_report(url: str) -> bytes:
    """Download a signed Uzum report without forwarding cabinet credentials."""

    current = str(url or "").strip()
    if not current:
        raise LeftOutReportError("report_download_link_missing")
    async with httpx.AsyncClient(
        timeout=httpx.Timeout(30.0, connect=12.0),
        follow_redirects=False,
        headers={"Accept": "*/*", "User-Agent": "Seller.pro.uz Report Inspector"},
    ) as client:
        for _ in range(MAX_REDIRECTS + 1):
            await _validate_public_https_url(current)
            async with client.stream("GET", current) as response:
                if response.status_code in {301, 302, 303, 307, 308}:
                    location = str(response.headers.get("location") or "").strip()
                    if not location:
                        raise LeftOutReportError("report_download_redirect_missing")
                    current = urljoin(current, location)
                    continue
                if response.status_code != 200:
                    raise LeftOutReportError(
                        f"report_download_http_{int(response.status_code)}"
                    )
                declared = response.headers.get("content-length")
                if declared:
                    try:
                        if int(declared) > MAX_DOWNLOAD_BYTES:
                            raise LeftOutReportError("report_download_too_large")
                    except ValueError:
                        pass
                chunks: list[bytes] = []
                total = 0
                async for chunk in response.aiter_bytes():
                    total += len(chunk)
                    if total > MAX_DOWNLOAD_BYTES:
                        raise LeftOutReportError("report_download_too_large")
                    chunks.append(chunk)
                if total <= 0:
                    raise LeftOutReportError("report_download_empty")
                return b"".join(chunks)
    raise LeftOutReportError("report_download_redirect_limit")


def _safe_header(value: Any) -> str:
    text = _text(value, limit=120)
    lowered = text.casefold()
    if not text:
        return ""
    if "@" in text or "+998" in lowered or "http://" in lowered or "https://" in lowered:
        return "[redacted]"
    return text


def _header_roles(headers: Sequence[str]) -> dict[str, list[str]]:
    roles: dict[str, list[str]] = {
        "sku": [],
        "barcode": [],
        "loss_quantity": [],
        "status_or_type": [],
        "date": [],
    }
    for header in headers:
        value = header.casefold()
        if any(token in value for token in ("sku", "артикул", "offer id", "offer_id")):
            roles["sku"].append(header)
        if any(token in value for token in ("barcode", "штрих", "баркод")):
            roles["barcode"].append(header)
        loss_word = any(
            token in value
            for token in (
                "потер",
                "утер",
                "недост",
                "missing",
                "left out",
                "left_out",
                "yo'qol",
                "yoqol",
            )
        )
        quantity_word = any(
            token in value
            for token in ("колич", "quantity", "qty", "amount", "единиц", "дона")
        )
        if loss_word and (quantity_word or len(value) <= 48):
            roles["loss_quantity"].append(header)
        if any(token in value for token in ("status", "статус", "type", "тип", "reason", "причин")):
            roles["status_or_type"].append(header)
        if any(token in value for token in ("date", "дата", "сана")):
            roles["date"].append(header)
    return {key: values[:10] for key, values in roles.items() if values}


def _best_header_row(values: Sequence[Sequence[Any]]) -> tuple[int, list[str]]:
    best_index = 0
    best_headers: list[str] = []
    best_score = -1
    for index, row in enumerate(values, start=1):
        headers = [_safe_header(value) for value in row]
        non_empty = [value for value in headers if value]
        unique = len(set(non_empty))
        score = len(non_empty) * 3 + unique
        if score > best_score:
            best_score = score
            best_index = index
            best_headers = headers
    trimmed = [value for value in best_headers if value][:MAX_HEADERS]
    return best_index, trimmed


def _inspect_xlsx_bytes(data: bytes) -> dict[str, Any]:
    workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    sheets: list[dict[str, Any]] = []
    try:
        for sheet in workbook.worksheets[:MAX_SHEETS]:
            preview: list[tuple[Any, ...]] = []
            for row in sheet.iter_rows(min_row=1, max_row=15, values_only=True):
                preview.append(tuple(row))
            header_row, headers = _best_header_row(preview)
            sheets.append(
                {
                    "title": _safe_header(sheet.title),
                    "max_row": int(sheet.max_row or 0),
                    "max_column": int(sheet.max_column or 0),
                    "header_row": int(header_row),
                    "headers": headers,
                    "roles": _header_roles(headers),
                }
            )
    finally:
        workbook.close()
    return {"format": "XLSX", "sheets": sheets}


def _inspect_csv_bytes(data: bytes) -> dict[str, Any]:
    text = ""
    for encoding in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if not text:
        raise LeftOutReportError("report_csv_decode_failed")
    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    reader = csv.reader(io.StringIO(text), dialect)
    preview: list[list[str]] = []
    total_rows = 0
    for row in reader:
        total_rows += 1
        if len(preview) < 15:
            preview.append(row)
    header_row, headers = _best_header_row(preview)
    return {
        "format": "CSV",
        "sheets": [
            {
                "title": "CSV",
                "max_row": total_rows,
                "max_column": max((len(row) for row in preview), default=0),
                "header_row": header_row,
                "headers": headers,
                "roles": _header_roles(headers),
            }
        ],
    }


def inspect_report_bytes(data: bytes) -> dict[str, Any]:
    if data.startswith(b"PK"):
        try:
            return _inspect_xlsx_bytes(data)
        except Exception as direct_error:
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as archive:
                    candidates = [
                        info
                        for info in archive.infolist()
                        if not info.is_dir()
                        and info.file_size <= MAX_DOWNLOAD_BYTES
                        and info.filename.lower().endswith((".xlsx", ".csv"))
                    ]
                    if not candidates:
                        raise LeftOutReportError("report_zip_has_no_supported_file")
                    selected = candidates[0]
                    nested = archive.read(selected)
                    if selected.filename.lower().endswith(".xlsx"):
                        inspected = _inspect_xlsx_bytes(nested)
                    else:
                        inspected = _inspect_csv_bytes(nested)
                    inspected["container"] = "ZIP"
                    return inspected
            except LeftOutReportError:
                raise
            except Exception as zip_error:
                raise LeftOutReportError("report_zip_parse_failed") from zip_error
            finally:
                del direct_error
    if data.startswith(bytes.fromhex("D0CF11E0")):
        raise LeftOutReportError("legacy_xls_not_supported")
    return _inspect_csv_bytes(data)


async def _load_ready_report_rows(cabinet: Any, shop_id: int) -> list[dict[str, Any]]:
    all_rows: list[dict[str, Any]] = []
    for job_type in sorted(REPORT_JOB_TYPES):
        query = httpx.QueryParams(
            {
                "jobFilter": job_type,
                "shopIds": str(int(shop_id)),
                "page": 0,
                "size": 100,
            }
        )
        payload = await cabinet.request(
            "GET",
            f"{REPORT_REQUEST_PATH}?{query}",
            audit_shop_id=int(shop_id),
            accept_language="ru",
        )
        all_rows.extend(_mapping_rows(payload))
    return _ready_reports(all_rows, int(shop_id))


async def inspect_ready_left_out_reports(
    cabinet: Any,
    shop_id: int,
    *,
    downloader: Callable[[str], Awaitable[bytes]] = download_signed_report,
) -> dict[str, Any]:
    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")
    ready = await _load_ready_report_rows(cabinet, normalized_shop)
    reports: list[dict[str, Any]] = []
    for row in ready:
        result = row.get("result")
        if not isinstance(result, Mapping):
            continue
        link = str(result.get("link") or "").strip()
        if not link:
            continue
        raw = await downloader(link)
        inspected = await asyncio.to_thread(inspect_report_bytes, raw)
        try:
            request_id = int(row.get("requestId") or row.get("id") or 0)
        except (TypeError, ValueError, OverflowError):
            request_id = 0
        reports.append(
            {
                "job_type": _enum(row.get("jobType") or row.get("type")),
                "request_id": request_id,
                "bytes": len(raw),
                "format": inspected.get("format") or "UNKNOWN",
                "container": inspected.get("container") or "",
                "sheets": inspected.get("sheets") or [],
            }
        )
    return {
        "policy_version": POLICY_VERSION,
        "shop_id": normalized_shop,
        "read_only": True,
        "fbo_only": True,
        "fbs_dbs_requests": 0,
        "ready_reports": len(ready),
        "inspected_reports": len(reports),
        "reports": reports,
        "signed_links_exposed": False,
    }


def _render_roles(roles: Any) -> str:
    if not isinstance(roles, Mapping) or not roles:
        return "none"
    chunks: list[str] = []
    labels = {
        "sku": "SKU",
        "barcode": "barcode",
        "loss_quantity": "loss_qty",
        "status_or_type": "status/type",
        "date": "date",
    }
    for key, values in roles.items():
        if not isinstance(values, (list, tuple)) or not values:
            continue
        chunks.append(
            f"{labels.get(str(key), str(key))}="
            + "/".join(escape(_text(value, limit=80)) for value in values[:8])
        )
    return "; ".join(chunks) or "none"


def render_report_inspection(result: Mapping[str, Any]) -> str:
    reports = result.get("reports") if isinstance(result.get("reports"), list) else []
    lines = [
        "📄 <b>R103 · LEFT_OUT report inspector</b>",
        "",
        f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
        "• Режим: <b>только чтение</b> · FBO-only · FBS/DBS запросов: <b>0</b>",
        f"• Готовых отчётов: <b>{int(result.get('ready_reports') or 0)}</b> · разобрано: <b>{int(result.get('inspected_reports') or 0)}</b>",
        "• Signed download links: <b>не выводятся и не логируются</b>.",
    ]
    if not reports:
        lines.extend(["", "⚠️ Готовый LEFT_OUT-файл для анализа не найден."])
        return "\n".join(lines)

    for index, report in enumerate(reports, start=1):
        lines.extend(
            [
                "",
                f"<b>Отчёт {index}: {escape(_text(report.get('job_type'), limit=80))}</b>",
                f"• requestId: <code>{int(report.get('request_id') or 0)}</code>",
                f"• Формат: <code>{escape(_text(report.get('format'), limit=30))}</code>"
                + (f" внутри <code>{escape(_text(report.get('container'), limit=30))}</code>" if report.get("container") else ""),
                f"• Размер: <b>{int(report.get('bytes') or 0)}</b> байт",
            ]
        )
        sheets = report.get("sheets") if isinstance(report.get("sheets"), list) else []
        for sheet in sheets[:MAX_SHEETS]:
            headers = sheet.get("headers") if isinstance(sheet.get("headers"), list) else []
            rendered_headers = " | ".join(
                escape(_text(value, limit=90)) for value in headers[:MAX_HEADERS]
            ) or "none"
            lines.extend(
                [
                    f"• Лист <b>{escape(_text(sheet.get('title'), limit=80))}</b>: "
                    f"строк≈{int(sheet.get('max_row') or 0)}, колонок≈{int(sheet.get('max_column') or 0)}, "
                    f"заголовок строка {int(sheet.get('header_row') or 0)}",
                    f"  Headers: <code>{rendered_headers}</code>",
                    f"  Возможные роли: <code>{_render_roles(sheet.get('roles'))}</code>",
                ]
            )

    lines.extend(
        [
            "",
            "ℹ️ R103 пока не считает строки отчёта потерями. Его задача — установить точный официальный контракт колонок Uzum без догадок.",
        ]
    )
    return "\n".join(lines)


__all__ = [
    "LeftOutReportError",
    "POLICY_VERSION",
    "download_signed_report",
    "inspect_report_bytes",
    "inspect_ready_left_out_reports",
    "render_report_inspection",
]
