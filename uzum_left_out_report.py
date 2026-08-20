from __future__ import annotations

"""Exact lost-goods document source from the authenticated Uzum seller cabinet.

This module does not calculate losses. It asks the cabinet to generate its own
LEFT_OUT_REPORT document, waits for the matching request to expose a result
link, and downloads the original MS Excel file without forwarding the manager
Bearer token to the file host.
"""

import asyncio
import ipaddress
import time
import uuid
from collections.abc import Awaitable, Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import Any
from urllib.parse import urlencode, urlsplit

import httpx


JOB_TYPE = "LEFT_OUT_REPORT"
CONTENT_TYPE = "MS_EXCEL"
DEFAULT_TIMEOUT_SECONDS = 180.0
DEFAULT_POLL_INTERVAL_SECONDS = 2.0
MAX_DOCUMENT_ROWS = 50
_DASHBOARD_LANGUAGE = "ru-RU"


@dataclass(frozen=True)
class LeftOutReport:
    request_id: str
    file_name: str
    content: bytes
    date_created: int | None = None


def _unwrap(value: Any) -> Any:
    current = value
    for _ in range(4):
        if not isinstance(current, Mapping):
            break
        if current.get("payload") is not None:
            current = current["payload"]
            continue
        if current.get("data") is not None and len(current) <= 4:
            current = current["data"]
            continue
        break
    return current


def _identifier(value: Any) -> str:
    text = str(value or "").strip()
    return text if text and text.lower() not in {"none", "null"} else ""


def _created_request(value: Any) -> tuple[str, Mapping[str, Any] | None]:
    payload = _unwrap(value)
    if not isinstance(payload, Mapping):
        raise ValueError("left_out_create_invalid_payload")
    request_id = _identifier(payload.get("requestId") or payload.get("id"))
    if not request_id:
        raise ValueError("left_out_create_request_id_missing")
    result = payload.get("result")
    return request_id, result if isinstance(result, Mapping) else None


def _request_rows(value: Any) -> list[Mapping[str, Any]]:
    payload = _unwrap(value)
    if isinstance(payload, Mapping):
        for key in ("requests", "items", "content", "list"):
            rows = payload.get(key)
            if isinstance(rows, Sequence) and not isinstance(
                rows, (str, bytes, bytearray)
            ):
                return [row for row in rows if isinstance(row, Mapping)]
    if isinstance(payload, Sequence) and not isinstance(
        payload, (str, bytes, bytearray)
    ):
        return [row for row in payload if isinstance(row, Mapping)]
    raise ValueError("left_out_requests_invalid_payload")


def _row_shop_matches(row: Mapping[str, Any], shop_id: int) -> bool:
    params = row.get("params")
    if not isinstance(params, Mapping):
        return True
    raw_shop_ids = params.get("shopIds")
    if not isinstance(raw_shop_ids, Sequence) or isinstance(
        raw_shop_ids, (str, bytes, bytearray)
    ):
        return True
    normalized = {
        int(value)
        for value in raw_shop_ids
        if str(value).strip().isdigit()
    }
    return not normalized or int(shop_id) in normalized


def _matching_request(
    rows: Sequence[Mapping[str, Any]],
    *,
    request_id: str,
    shop_id: int,
) -> Mapping[str, Any] | None:
    for row in rows:
        row_request_id = _identifier(row.get("requestId") or row.get("id"))
        if row_request_id != request_id:
            continue
        job_type = str(row.get("jobType") or "").strip().upper()
        if job_type and job_type not in {JOB_TYPE, "LEFT_OUT_REPORT_2024"}:
            continue
        if not _row_shop_matches(row, shop_id):
            continue
        return row
    return None


def _report_result(row: Mapping[str, Any]) -> Mapping[str, Any] | None:
    result = row.get("result")
    return result if isinstance(result, Mapping) else None


def _safe_structural_template(
    rows: Sequence[Mapping[str, Any]],
    *,
    shop_id: int,
) -> dict[str, Any]:
    """Reuse only non-period structural params from a prior exact report."""

    for row in rows:
        job_type = str(row.get("jobType") or "").strip().upper()
        if job_type != JOB_TYPE or not _row_shop_matches(row, shop_id):
            continue
        params = row.get("params")
        if not isinstance(params, Mapping):
            continue
        template: dict[str, Any] = {}
        if isinstance(params.get("group"), bool):
            template["group"] = bool(params["group"])
        if isinstance(params.get("returns"), bool):
            template["returns"] = bool(params["returns"])
        seller_id = params.get("sellerId")
        if str(seller_id or "").strip().isdigit() and int(seller_id) > 0:
            template["sellerId"] = int(seller_id)
        sources = params.get("sources")
        if isinstance(sources, Sequence) and not isinstance(
            sources, (str, bytes, bytearray)
        ):
            values = [str(value).strip() for value in sources if str(value).strip()]
            if values:
                template["sources"] = values[:20]
        language = str(params.get("language") or "").strip().lower()
        if language.startswith("uz"):
            template["language"] = "uz"
        elif language.startswith("ru"):
            template["language"] = "ru"
        return template
    return {}


def _documents_query(shop_id: int) -> str:
    return urlencode(
        {
            "jobFilter": JOB_TYPE,
            "shopIds": str(int(shop_id)),
            "page": 0,
            "size": MAX_DOCUMENT_ROWS,
        }
    )


async def _document_rows(cabinet: Any, shop_id: int) -> list[Mapping[str, Any]]:
    request = getattr(cabinet, "request", None)
    if not callable(request):
        raise TypeError("manager_cabinet_request_unavailable")
    response = await request(
        "GET",
        f"/seller/documents/requests?{_documents_query(shop_id)}",
        audit_shop_id=int(shop_id),
        accept_language=_DASHBOARD_LANGUAGE,
    )
    return _request_rows(response)


def _safe_download_url(value: Any) -> str:
    url = str(value or "").strip()
    parsed = urlsplit(url)
    if (
        parsed.scheme.lower() != "https"
        or not parsed.hostname
        or parsed.username
        or parsed.password
    ):
        raise ValueError("left_out_result_link_not_safe_https")
    host = parsed.hostname.lower().rstrip(".")
    if host == "localhost" or host.endswith(".localhost"):
        raise ValueError("left_out_result_link_localhost")
    try:
        address = ipaddress.ip_address(host)
    except ValueError:
        address = None
    if address is not None and (
        address.is_private
        or address.is_loopback
        or address.is_link_local
        or address.is_reserved
        or address.is_multicast
    ):
        raise ValueError("left_out_result_link_private_ip")
    return url


def _safe_file_name(value: Any, shop_id: int) -> str:
    raw = str(value or "").strip().replace("\\", "/").split("/")[-1]
    cleaned = "".join(
        character
        for character in raw
        if character.isalnum() or character in {" ", "-", "_", ".", "(", ")"}
    ).strip(" .")
    if not cleaned.lower().endswith(".xlsx"):
        cleaned = f"uzum_left_out_report_{int(shop_id)}.xlsx"
    return cleaned[:180] or f"uzum_left_out_report_{int(shop_id)}.xlsx"


async def _download_xlsx(url: str) -> bytes:
    safe_url = _safe_download_url(url)
    async with httpx.AsyncClient(follow_redirects=True, timeout=60.0) as client:
        response = await client.get(
            safe_url,
            headers={
                "Accept": (
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet,application/octet-stream"
                ),
                "User-Agent": "Seller.pro.uz Loss Report Downloader",
            },
        )
        response.raise_for_status()
        content = bytes(response.content)
    if len(content) < 100 or not content.startswith(b"PK\x03\x04"):
        raise ValueError("left_out_result_not_xlsx")
    return content


async def fetch_left_out_report(
    cabinet: Any,
    shop_id: int,
    *,
    timeout_seconds: float = DEFAULT_TIMEOUT_SECONDS,
    poll_interval_seconds: float = DEFAULT_POLL_INTERVAL_SECONDS,
    downloader: Callable[[str], Awaitable[bytes]] | None = None,
) -> LeftOutReport:
    """Generate and download the cabinet's own lost-goods XLSX for one shop."""

    resolved_shop_id = int(shop_id)
    if resolved_shop_id <= 0:
        raise ValueError("shop_id_must_be_positive")
    request = getattr(cabinet, "request", None)
    if not callable(request):
        raise TypeError("manager_cabinet_request_unavailable")

    # Read the cabinet's own document history first. Besides confirming that the
    # documents endpoint is available for this manager, a previous exact report
    # gives us safe structural params (sellerId/group/etc.) from this account.
    # Date bounds are intentionally never cloned: an old period must not become
    # the period of the new exact report.
    template: dict[str, Any] = {}
    try:
        template = _safe_structural_template(
            await _document_rows(cabinet, resolved_shop_id),
            shop_id=resolved_shop_id,
        )
    except asyncio.CancelledError:
        raise
    except Exception:
        # Preflight is advisory. Creation remains the source of truth.
        template = {}

    params: dict[str, Any] = {"shopIds": [resolved_shop_id]}
    params.update(template)

    # Uzum Dashboard expects the idempotency key in UUID form. The R95
    # prefixed free-form string was accepted by our synthetic test but rejected
    # by the live cabinet with HTTP 400.
    idempotency_key = str(uuid.uuid4())
    created = await request(
        "POST",
        "/seller/documents/create",
        {
            "idempotencyKey": idempotency_key,
            "jobType": JOB_TYPE,
            "contentType": CONTENT_TYPE,
            "params": params,
        },
        audit_shop_id=resolved_shop_id,
        accept_language=_DASHBOARD_LANGUAGE,
    )
    request_id, created_result = _created_request(created)

    result: Mapping[str, Any] | None = created_result
    deadline = time.monotonic() + max(5.0, float(timeout_seconds))
    while result is None or not str(result.get("link") or "").strip():
        if time.monotonic() >= deadline:
            raise TimeoutError("left_out_report_generation_timeout")
        rows = await _document_rows(cabinet, resolved_shop_id)
        row = _matching_request(
            rows,
            request_id=request_id,
            shop_id=resolved_shop_id,
        )
        if row is not None:
            fail_reason = str(row.get("failReason") or "").strip()
            status = str(row.get("status") or "").strip().upper()
            if fail_reason:
                raise RuntimeError(f"left_out_report_failed:{fail_reason[:120]}")
            if status in {"FAILED", "FAILURE", "ERROR", "CANCELED", "CANCELLED"}:
                raise RuntimeError(f"left_out_report_status:{status}")
            result = _report_result(row)
            if result is not None and str(result.get("link") or "").strip():
                break
        await asyncio.sleep(max(0.25, float(poll_interval_seconds)))

    if result is None:
        raise ValueError("left_out_report_result_missing")
    link = _safe_download_url(result.get("link"))
    content = await (downloader or _download_xlsx)(link)
    if len(content) < 100 or not content.startswith(b"PK\x03\x04"):
        raise ValueError("left_out_result_not_xlsx")
    date_created_raw = result.get("dateCreated")
    try:
        date_created = int(date_created_raw) if date_created_raw is not None else None
    except (TypeError, ValueError, OverflowError):
        date_created = None
    return LeftOutReport(
        request_id=request_id,
        file_name=_safe_file_name(result.get("fileName"), resolved_shop_id),
        content=content,
        date_created=date_created,
    )


__all__ = [
    "CONTENT_TYPE",
    "JOB_TYPE",
    "LeftOutReport",
    "fetch_left_out_report",
]
