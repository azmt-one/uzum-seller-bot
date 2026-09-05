from __future__ import annotations

"""R107: inspect the official Uzum EXPENSES_REPORT filtered to warehouse source.

This is an admin-only source-contract probe. It may create one document-export
request, but it never changes seller inventory, loss rows, notifications, or
orders. The generated XLSX is downloaded only through the already allowlisted
Uzum storage reader and only structural headers are rendered.
"""

import asyncio
import uuid
from collections.abc import Awaitable, Callable, Mapping
from datetime import datetime, timedelta, timezone
from html import escape
from typing import Any
from urllib.parse import urlencode

from app.left_out_report_reader import (
    ALLOWED_REPORT_HOST,
    download_allowlisted_report,
    inspect_xlsx_structure,
)

POLICY_VERSION = 107
JOB_TYPE = "EXPENSES_REPORT"
WAREHOUSE_SOURCE = "Склад"
CREATE_PATH = "/seller/documents/create"
REQUEST_PATH = "/seller/documents/requests"
LOOKBACK_DAYS = 30
POLL_ATTEMPTS = 8
POLL_INTERVAL_SECONDS = 2.0


def _text(value: Any, *, limit: int = 180) -> str:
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
        return False
    values = params.get("shopIds")
    if not isinstance(values, (list, tuple, set)):
        return False
    normalized: set[int] = set()
    for value in values:
        try:
            normalized.add(int(value))
        except (TypeError, ValueError, OverflowError):
            continue
    return int(shop_id) in normalized


def _warehouse_filtered(row: Mapping[str, Any]) -> bool:
    params = row.get("params")
    if not isinstance(params, Mapping):
        return False
    sources = params.get("sources")
    if not isinstance(sources, (list, tuple, set)):
        return False
    return any(_text(value, limit=80).casefold() == WAREHOUSE_SOURCE.casefold() for value in sources)


def _ready_link(row: Mapping[str, Any], shop_id: int) -> str | None:
    if _enum(row.get("jobType") or row.get("type")) != JOB_TYPE:
        return None
    if _enum(row.get("status") or row.get("state")) != "COMPLETED":
        return None
    if not _shop_matches(row, shop_id) or not _warehouse_filtered(row):
        return None
    result = row.get("result")
    if not isinstance(result, Mapping):
        return None
    filename = _text(result.get("fileName"), limit=240).casefold()
    link = str(result.get("link") or "").strip()
    if not filename.endswith(".xlsx") or not link:
        return None
    return link


async def _list_requests(cabinet: Any, shop_id: int) -> list[dict[str, Any]]:
    query = urlencode(
        {
            "jobFilter": JOB_TYPE,
            "shopIds": int(shop_id),
            "page": 0,
            "size": 100,
        }
    )
    payload = await cabinet.request(
        "GET",
        f"{REQUEST_PATH}?{query}",
        audit_shop_id=int(shop_id),
        accept_language="ru",
    )
    return _rows(payload)


def _latest_ready(rows: list[dict[str, Any]], shop_id: int) -> tuple[dict[str, Any], str] | None:
    candidates: list[tuple[int, dict[str, Any], str]] = []
    for row in rows:
        link = _ready_link(row, int(shop_id))
        if not link:
            continue
        try:
            request_id = int(row.get("requestId") or row.get("id") or 0)
        except (TypeError, ValueError, OverflowError):
            request_id = 0
        candidates.append((request_id, row, link))
    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0], reverse=True)
    _request_id, row, link = candidates[0]
    return row, link


def _report_window(now: datetime) -> tuple[int, int]:
    end = now.astimezone(timezone.utc)
    start = end - timedelta(days=LOOKBACK_DAYS)
    return int(start.timestamp() * 1000), int(end.timestamp() * 1000)


async def _create_warehouse_report(cabinet: Any, shop_id: int, now: datetime) -> None:
    date_from, date_to = _report_window(now)
    idem = uuid.uuid5(
        uuid.NAMESPACE_URL,
        f"sellerpro:r107:{int(shop_id)}:{now.astimezone(timezone.utc).date().isoformat()}",
    )
    payload = {
        "idempotencyKey": str(idem),
        "jobType": JOB_TYPE,
        "contentType": "MS_EXCEL",
        "selectedRadio": "30 days",
        "params": {
            "shopIds": [int(shop_id)],
            "group": False,
            "dateFrom": int(date_from),
            "dateTo": int(date_to),
            "sources": [WAREHOUSE_SOURCE],
        },
    }
    await cabinet.request(
        "POST",
        CREATE_PATH,
        payload,
        audit_shop_id=int(shop_id),
        accept_language="ru",
    )


def _contract_flags(structure: Mapping[str, Any]) -> dict[str, bool]:
    has_sku = False
    has_quantity = False
    has_evidence = False
    sheets = structure.get("sheets")
    if not isinstance(sheets, list):
        sheets = []
    for sheet in sheets:
        if not isinstance(sheet, Mapping):
            continue
        roles = sheet.get("roles")
        if not isinstance(roles, Mapping):
            continue
        has_sku = has_sku or bool(roles.get("sku") or roles.get("barcode"))
        has_quantity = has_quantity or bool(roles.get("quantity"))
        has_evidence = has_evidence or bool(
            roles.get("left_out_or_loss")
            or roles.get("reason_or_status")
            or roles.get("money_or_compensation")
        )
    return {
        "has_sku": has_sku,
        "has_quantity": has_quantity,
        "has_evidence": has_evidence,
        "loss_contract_candidate": has_sku and has_quantity and has_evidence,
    }


async def inspect_warehouse_expenses_report(
    cabinet: Any,
    shop_id: int,
    *,
    downloader: Callable[[str], Awaitable[bytes]] = download_allowlisted_report,
    sleep_fn: Callable[[float], Awaitable[Any]] = asyncio.sleep,
    poll_attempts: int = POLL_ATTEMPTS,
    now: datetime | None = None,
) -> dict[str, Any]:
    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")
    scan_now = now or datetime.now(timezone.utc)
    if scan_now.tzinfo is None:
        scan_now = scan_now.replace(tzinfo=timezone.utc)

    rows = await _list_requests(cabinet, normalized_shop)
    ready = _latest_ready(rows, normalized_shop)
    created = False
    if ready is None:
        await _create_warehouse_report(cabinet, normalized_shop, scan_now)
        created = True
        for attempt in range(max(1, int(poll_attempts))):
            if attempt:
                await sleep_fn(POLL_INTERVAL_SECONDS)
            rows = await _list_requests(cabinet, normalized_shop)
            ready = _latest_ready(rows, normalized_shop)
            if ready is not None:
                break

    result: dict[str, Any] = {
        "policy_version": POLICY_VERSION,
        "shop_id": normalized_shop,
        "job_type": JOB_TYPE,
        "source": WAREHOUSE_SOURCE,
        "lookback_days": LOOKBACK_DAYS,
        "created_request": created,
        "ready": ready is not None,
        "allowed_host": ALLOWED_REPORT_HOST,
        "signed_link_exposed": False,
        "filename_exposed": False,
        "row_values_exposed": False,
        "fbs_dbs_order_requests": 0,
        "client_loss_state_changed": False,
        "sheets": [],
        "download_bytes": 0,
        "has_sku": False,
        "has_quantity": False,
        "has_evidence": False,
        "loss_contract_candidate": False,
    }
    if ready is None:
        return result

    _row, link = ready
    raw = await downloader(link)
    structure = await asyncio.to_thread(inspect_xlsx_structure, raw)
    flags = _contract_flags(structure)
    result.update(flags)
    result["download_bytes"] = len(raw)
    result["sheets"] = structure.get("sheets") or []
    return result


def _render_roles(roles: Any) -> str:
    if not isinstance(roles, Mapping) or not roles:
        return "none"
    chunks: list[str] = []
    for role, values in roles.items():
        if not isinstance(values, (list, tuple)) or not values:
            continue
        safe_values = "/".join(escape(_text(value, limit=80)) for value in values[:5])
        if safe_values:
            chunks.append(f"{escape(_text(role, limit=40))}={safe_values}")
    return "; ".join(chunks) or "none"


def render_warehouse_expenses_report(result: Mapping[str, Any]) -> str:
    lines = [
        "🏭 <b>R107 · Warehouse EXPENSES_REPORT contract</b>",
        "",
        f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
        "• Официальный документ: <code>EXPENSES_REPORT</code>",
        f"• Источник: <b>{escape(_text(result.get('source'), limit=80))}</b> · период: <b>{int(result.get('lookback_days') or 0)} дней</b>",
        f"• Новый report-request создан: {'✅ да' if result.get('created_request') else 'нет, использован готовый'}",
        "• FBS/DBS order API: <b>0 запросов</b> · клиентский реестр потерь не меняется.",
        "• Signed URL, имя файла и строки товаров: <b>не выводятся</b>.",
    ]
    if not result.get("ready"):
        lines.extend(
            [
                "",
                "⏳ Uzum принял запрос отчёта, но XLSX ещё не перешёл в COMPLETED в пределах текущей проверки.",
                "• Повторный запуск той же команды использует тот же 30-дневный контракт и не должен создавать дубликат за текущую дату.",
            ]
        )
        return "\n".join(lines)

    lines.extend(
        [
            "",
            f"• XLSX получен: <b>{int(result.get('download_bytes') or 0)}</b> bytes",
            f"• SKU/штрихкод: {'✅ есть' if result.get('has_sku') else '❌ нет'}",
            f"• Количество: {'✅ есть' if result.get('has_quantity') else '❌ нет'}",
            f"• Причина/тип/денежное событие: {'✅ есть' if result.get('has_evidence') else '❌ нет'}",
        ]
    )
    sheets = result.get("sheets")
    if isinstance(sheets, list):
        for sheet in sheets[:6]:
            if not isinstance(sheet, Mapping):
                continue
            title = escape(_text(sheet.get("title"), limit=90) or "Sheet")
            raw_headers = sheet.get("headers")
            headers = raw_headers if isinstance(raw_headers, list) else []
            rendered_headers = ", ".join(escape(_text(value, limit=90)) for value in headers[:24]) or "none"
            lines.extend(
                [
                    f"• Лист <code>{title}</code>: rows≈{int(sheet.get('rows') or 0)} · cols≈{int(sheet.get('columns') or 0)} · header row={int(sheet.get('header_row') or 0)}",
                    f"  Заголовки: <code>{rendered_headers}</code>",
                    f"  Роли: <code>{_render_roles(sheet.get('roles'))}</code>",
                ]
            )

    lines.append("")
    if result.get("loss_contract_candidate"):
        lines.append(
            "✅ В складском EXPENSES_REPORT есть контракт, достаточный для следующей точной SKU-сверки."
        )
    else:
        lines.append(
            "❌ В складском EXPENSES_REPORT нет одновременно SKU + количества + события. Этот путь не годится для точного исторического реестра потерь."
        )
    lines.append("ℹ️ Ни одна строка отчёта R107 пока не объявляется потерей.")
    return "\n".join(lines)


__all__ = [
    "POLICY_VERSION",
    "inspect_warehouse_expenses_report",
    "render_warehouse_expenses_report",
]
