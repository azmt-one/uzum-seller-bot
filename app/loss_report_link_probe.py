from __future__ import annotations

"""Secret-free metadata probe for completed Uzum LEFT_OUT report files.

This module never downloads report bytes and never returns the signed URL. It
only exposes bounded metadata needed to identify the storage host safely before
R103 is allowed to fetch a report file.
"""

from collections.abc import Mapping
from pathlib import PurePosixPath
from typing import Any
from urllib.parse import urlsplit

from app.loss_source_probe import REPORT_JOB_TYPES, REPORT_REQUEST_PATH

POLICY_VERSION = 103
MAX_REPORTS = 4


def _text(value: Any, *, limit: int = 120) -> str:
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


def _extension(value: Any) -> str:
    name = _text(value, limit=240)
    if not name:
        return "unknown"
    suffix = PurePosixPath(name).suffix.lower().lstrip(".")
    if not suffix or len(suffix) > 12 or not suffix.replace("_", "").isalnum():
        return "unknown"
    return suffix


def _safe_host(link: Any) -> tuple[str, str, int | None]:
    parsed = urlsplit(str(link or "").strip())
    scheme = parsed.scheme.lower()
    host = (parsed.hostname or "").lower().strip(".")
    port = parsed.port
    if scheme != "https" or not host:
        return scheme or "none", "invalid", port
    # Hostname only. Path/query/fragment are intentionally discarded because
    # signed credentials commonly live there.
    if any(char not in "abcdefghijklmnopqrstuvwxyz0123456789.-" for char in host):
        return scheme, "invalid", port
    return scheme, host[:253], port


def _report_meta(row: Mapping[str, Any], shop_id: int) -> dict[str, Any] | None:
    job = _enum(row.get("jobType") or row.get("type"))
    status = _enum(row.get("status") or row.get("state"))
    result = row.get("result")
    if job not in REPORT_JOB_TYPES or status != "COMPLETED" or not isinstance(result, Mapping):
        return None

    params = row.get("params")
    if isinstance(params, Mapping):
        raw_shop_ids = params.get("shopIds")
        if isinstance(raw_shop_ids, (list, tuple, set)):
            normalized: set[int] = set()
            for value in raw_shop_ids:
                try:
                    normalized.add(int(value))
                except (TypeError, ValueError, OverflowError):
                    continue
            if normalized and int(shop_id) not in normalized:
                return None

    scheme, host, port = _safe_host(result.get("link"))
    try:
        request_id = int(row.get("requestId") or row.get("id") or 0)
    except (TypeError, ValueError, OverflowError):
        request_id = 0
    try:
        result_id = int(result.get("id") or 0)
    except (TypeError, ValueError, OverflowError):
        result_id = 0

    extension = _extension(result.get("fileName"))
    return {
        "job_type": job,
        "status": status,
        "request_id": request_id,
        "result_id": result_id,
        "scheme": scheme,
        "host": host,
        "port": port,
        "extension": extension,
        "has_signed_link": bool(str(result.get("link") or "").strip()),
        "link_exposed": False,
        "filename_exposed": False,
    }


async def probe_left_out_file_metadata(cabinet: Any, shop_id: int) -> dict[str, Any]:
    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")

    found: dict[tuple[str, int, int], dict[str, Any]] = {}
    for job_type in sorted(REPORT_JOB_TYPES):
        query = (
            f"jobFilter={job_type}&shopIds={normalized_shop}&page=0&size=100"
        )
        payload = await cabinet.request(
            "GET",
            f"{REPORT_REQUEST_PATH}?{query}",
            audit_shop_id=normalized_shop,
            accept_language="ru",
        )
        for raw in _rows(payload):
            meta = _report_meta(raw, normalized_shop)
            if not meta:
                continue
            key = (
                str(meta.get("job_type") or ""),
                int(meta.get("request_id") or 0),
                int(meta.get("result_id") or 0),
            )
            found[key] = meta

    reports = list(found.values())
    reports.sort(
        key=lambda row: (
            int(row.get("request_id") or 0),
            int(row.get("result_id") or 0),
        ),
        reverse=True,
    )
    reports = reports[:MAX_REPORTS]
    return {
        "policy_version": POLICY_VERSION,
        "shop_id": normalized_shop,
        "read_only": True,
        "downloads": 0,
        "signed_links_exposed": False,
        "reports": reports,
    }


def render_left_out_file_metadata(result: Mapping[str, Any]) -> str:
    reports = result.get("reports")
    rows = reports if isinstance(reports, list) else []
    lines = [
        "🧾 <b>R103 · LEFT_OUT file metadata</b>",
        "",
        f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
        "• Режим: <b>только чтение</b> · скачиваний: <b>0</b>",
        "• Signed URL и имя файла: <b>не выводятся</b>.",
        "",
    ]
    if not rows:
        lines.append("❌ Готовых LEFT_OUT-файлов не найдено.")
        return "\n".join(lines)

    lines.append(f"<b>Готовых файлов: {len(rows)}</b>")
    for index, row in enumerate(rows, start=1):
        host = _text(row.get("host"), limit=253) or "invalid"
        scheme = _text(row.get("scheme"), limit=16) or "none"
        extension = _text(row.get("extension"), limit=20) or "unknown"
        job = _text(row.get("job_type"), limit=80) or "UNKNOWN"
        port = row.get("port")
        port_text = f":{int(port)}" if isinstance(port, int) and port not in {0, 443} else ""
        lines.extend(
            [
                "",
                f"<b>#{index} · {job}</b>",
                f"• Host: <code>{host}{port_text}</code>",
                f"• Scheme: <code>{scheme}</code>",
                f"• Формат по имени файла: <code>{extension}</code>",
                f"• Signed link существует: {'✅ да' if row.get('has_signed_link') else '❌ нет'}",
            ]
        )
    lines.extend(
        [
            "",
            "Следующий шаг: разрешить скачивание только с подтверждённого host и структурно разобрать файл.",
        ]
    )
    return "\n".join(lines)


__all__ = [
    "POLICY_VERSION",
    "probe_left_out_file_metadata",
    "render_left_out_file_metadata",
]
