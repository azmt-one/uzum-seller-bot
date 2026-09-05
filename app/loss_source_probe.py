from __future__ import annotations

"""Admin-only discovery probe for historical FBO loss sources in Uzum Dashboard.

R102 deliberately does not publish loss rows and never calls FBS/DBS endpoints.
It inspects already-existing Dashboard report requests plus FBO return and finance
source shapes so we can establish the real historical contract before changing
client-facing loss logic.

Only bounded field names and enum-like values are returned. Signed report links,
free-form text, customer data and auth material are never surfaced.
"""

from collections import Counter
from collections.abc import Mapping, Sequence
from html import escape
from typing import Any
from urllib.parse import urlencode

from app.loss_source_profile import profile_loss_sources

POLICY_VERSION = 102
REPORT_JOB_TYPES = frozenset({"LEFT_OUT_REPORT", "LEFT_OUT_REPORT_2024"})
REPORT_REQUEST_PATH = "/seller/documents/requests"
MAX_REPORT_ROWS = 100
MAX_RETURN_ROWS = 200
MAX_RETURN_DETAILS = 12
MAX_FINANCE_ROWS = 1000
NON_FBO_SCHEMES = frozenset({"FBS", "DBS"})

_SENSITIVE_KEY_PARTS = (
    "token",
    "authorization",
    "password",
    "secret",
    "cookie",
    "phone",
    "email",
    "address",
    "customer",
    "buyer",
    "fio",
    "name",
    "comment",
    "message",
    "link",
    "url",
)


def _text(value: Any, *, limit: int = 120) -> str:
    return " ".join(str(value or "").split())[:limit]


def _safe_key(value: Any) -> str:
    key = _text(value, limit=64)
    lowered = key.casefold()
    if not key or any(part in lowered for part in _SENSITIVE_KEY_PARTS):
        return ""
    return key


def _enum(value: Any) -> str:
    if isinstance(value, Mapping):
        for key in ("value", "code", "status", "type"):
            candidate = value.get(key)
            if candidate not in (None, ""):
                value = candidate
                break
        else:
            return ""
    if value is None or isinstance(value, (dict, list, tuple, set)):
        return ""
    text = _text(value, limit=80).upper()
    if not text:
        return ""
    if not all(char.isalnum() or char in "_-.:/ " for char in text):
        return ""
    return text


def _mapping_rows(payload: Any, *, keys: Sequence[str]) -> list[dict[str, Any]]:
    current = payload
    for _ in range(7):
        if isinstance(current, list):
            return [dict(row) for row in current if isinstance(row, Mapping)]
        if not isinstance(current, Mapping):
            return []
        nested = None
        for key in keys:
            value = current.get(key)
            if value is not None and value is not current:
                nested = value
                break
        if nested is None:
            return []
        current = nested
    return []


def _report_rows(payload: Any) -> list[dict[str, Any]]:
    return _mapping_rows(
        payload,
        keys=("payload", "data", "requests", "content", "items", "rows"),
    )


def _return_rows(payload: Any) -> list[dict[str, Any]]:
    return _mapping_rows(
        payload,
        keys=("payload", "data", "returns", "returnList", "content", "items", "rows"),
    )


def _finance_rows(payload: Any) -> list[dict[str, Any]]:
    return _mapping_rows(
        payload,
        keys=("payload", "data", "orders", "orderItems", "content", "items", "rows"),
    )


def _explicit_scheme(row: Mapping[str, Any]) -> str:
    for key in (
        "scheme",
        "orderScheme",
        "deliveryScheme",
        "fulfillmentScheme",
        "fulfilmentScheme",
    ):
        value = _enum(row.get(key))
        if value:
            return value
    return ""


def _return_scope(row: Mapping[str, Any]) -> str:
    return _enum(row.get("returnType") or row.get("type") or row.get("scheme"))


def _fbo_safe_returns(rows: Sequence[Mapping[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    kept: list[dict[str, Any]] = []
    ignored = 0
    for raw in rows:
        scope = _return_scope(raw)
        if scope in NON_FBO_SCHEMES:
            ignored += 1
            continue
        kept.append(dict(raw))
    return kept, ignored


def _fbo_safe_finance(rows: Sequence[Mapping[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    kept: list[dict[str, Any]] = []
    ignored = 0
    for raw in rows:
        scheme = _explicit_scheme(raw)
        if scheme in NON_FBO_SCHEMES:
            ignored += 1
            continue
        kept.append(dict(raw))
    return kept, ignored


def _report_summary(rows: Sequence[Mapping[str, Any]], *, query_errors: int = 0) -> dict[str, Any]:
    jobs: Counter[str] = Counter()
    statuses: Counter[str] = Counter()
    result_ready: Counter[str] = Counter()
    field_names: Counter[str] = Counter()
    params_fields: Counter[str] = Counter()

    matched = 0
    for raw in rows:
        job = _enum(raw.get("jobType") or raw.get("type"))
        if job not in REPORT_JOB_TYPES:
            continue
        matched += 1
        jobs[job] += 1
        status = _enum(raw.get("status") or raw.get("state")) or "UNKNOWN"
        statuses[status] += 1
        result = raw.get("result")
        if isinstance(result, Mapping):
            result_ready[job] += 1
        for key in raw:
            safe = _safe_key(key)
            if safe:
                field_names[safe] += 1
        params = raw.get("params")
        if isinstance(params, Mapping):
            for key in params:
                safe = _safe_key(key)
                if safe:
                    params_fields[safe] += 1

    return {
        "rows_scanned": len(rows),
        "matched_rows": matched,
        "job_counts": dict(jobs),
        "status_counts": dict(statuses),
        "ready_result_counts": dict(result_ready),
        "field_names": [key for key, _ in field_names.most_common(30)],
        "param_fields": [key for key, _ in params_fields.most_common(20)],
        "query_errors": int(query_errors),
        "signed_links_exposed": False,
    }


def _return_id(row: Mapping[str, Any]) -> int | None:
    for key in ("id", "returnId"):
        value = row.get(key)
        if value is None or isinstance(value, bool):
            continue
        try:
            number = int(value)
        except (TypeError, ValueError, OverflowError):
            continue
        if number > 0:
            return number
    return None


async def _load_report_requests(cabinet: Any, shop_id: int) -> tuple[list[dict[str, Any]], int]:
    """Read current and legacy LEFT_OUT filters independently and fail partially."""

    rows: list[dict[str, Any]] = []
    query_errors = 0
    seen_ids: set[str] = set()
    for job_type in ("LEFT_OUT_REPORT", "LEFT_OUT_REPORT_2024"):
        query = urlencode(
            {
                "jobFilter": job_type,
                "shopIds": str(int(shop_id)),
                "page": 0,
                "size": MAX_REPORT_ROWS,
            }
        )
        try:
            payload = await cabinet.request(
                "GET",
                f"{REPORT_REQUEST_PATH}?{query}",
                audit_shop_id=int(shop_id),
                accept_language="ru",
            )
        except Exception:  # noqa: BLE001 -- independent read-only filter; counted as unavailable
            query_errors += 1
            continue
        for row in _report_rows(payload):
            identity = _text(row.get("requestId") or row.get("id"), limit=80)
            if identity and identity in seen_ids:
                continue
            if identity:
                seen_ids.add(identity)
            rows.append(row)
    return rows, query_errors


async def probe_existing_historical_sources(
    cabinet: Any,
    shop_id: int,
) -> dict[str, Any]:
    """Inspect existing historical candidates without creating server-side jobs."""

    normalized_shop = int(shop_id)
    if normalized_shop <= 0:
        raise ValueError("shop_id must be positive")

    reports, report_query_errors = await _load_report_requests(cabinet, normalized_shop)

    return_payload = await cabinet.get_seller_returns(
        normalized_shop,
        page=0,
        size=MAX_RETURN_ROWS,
        language="ru",
    )
    all_return_headers = _return_rows(return_payload)
    return_headers, ignored_non_fbo_returns = _fbo_safe_returns(all_return_headers)

    detailed_returns: list[dict[str, Any]] = []
    detail_errors = 0
    for header in return_headers[:MAX_RETURN_DETAILS]:
        return_id = _return_id(header)
        if return_id is None:
            continue
        try:
            detail = await cabinet.get_return(
                normalized_shop,
                return_id,
                language="ru",
            )
        except Exception:  # noqa: BLE001 -- source discovery is best-effort; errors remain counted
            detail_errors += 1
            continue
        detailed_returns.append({"header": dict(header), "detail": detail})

    finance_payload = await cabinet.get_finance_orders(
        shop_id=normalized_shop,
        page=0,
        size=MAX_FINANCE_ROWS,
        group=False,
    )
    all_finance = _finance_rows(finance_payload)
    finance, ignored_non_fbo_finance = _fbo_safe_finance(all_finance)

    # Profile headers so returnType/type enums remain visible. Details are fetched
    # only to prove that the endpoint is usable and to discover failures safely.
    profile = profile_loss_sources(
        finance_orders=finance,
        returns=return_headers,
        fbs_orders=(),
        invoice_wrappers=(),
    )

    return {
        "policy_version": POLICY_VERSION,
        "shop_id": normalized_shop,
        "fbo_only": True,
        "fbs_dbs_requests": 0,
        "read_only": True,
        "reports": _report_summary(reports, query_errors=report_query_errors),
        "returns": {
            "headers": len(return_headers),
            "details": len(detailed_returns),
            "detail_errors": detail_errors,
            "ignored_non_fbo": ignored_non_fbo_returns,
            "profile": profile.get("returns", {}),
        },
        "finance": {
            "rows": len(finance),
            "ignored_non_fbo": ignored_non_fbo_finance,
            "profile": profile.get("finance", {}),
        },
    }


def _html(value: Any, *, limit: int = 500) -> str:
    return escape(_text(value, limit=limit))


def _counts(value: Any) -> str:
    if not isinstance(value, Mapping) or not value:
        return "none"
    chunks: list[str] = []
    for key, count in value.items():
        try:
            number = int(count or 0)
        except (TypeError, ValueError, OverflowError):
            number = 0
        chunks.append(f"{_html(key, limit=80)}={number}")
    return ", ".join(chunks) or "none"


def _paths(profile: Any, *, limit: int = 24) -> str:
    if not isinstance(profile, Mapping):
        return "none"
    values = profile.get("field_paths")
    if not isinstance(values, (list, tuple)):
        return "none"
    cleaned = [_html(value, limit=120) for value in values if _text(value)]
    return ", ".join(cleaned[:limit]) or "none"


def _enums(profile: Any, *, limit: int = 12) -> str:
    if not isinstance(profile, Mapping):
        return "none"
    raw = profile.get("enum_counts")
    if not isinstance(raw, Mapping):
        return "none"
    chunks: list[str] = []
    for field, values in raw.items():
        if not isinstance(values, Mapping):
            continue
        rendered = "/".join(_html(value, limit=60) for value in list(values)[:8])
        if rendered:
            chunks.append(f"{_html(field, limit=60)}={rendered}")
    return ", ".join(chunks[:limit]) or "none"


def render_probe_text(result: Mapping[str, Any]) -> str:
    raw_reports, raw_returns, raw_finance = result.get("reports"), result.get("returns"), result.get("finance")
    reports = raw_reports if isinstance(raw_reports, Mapping) else {}
    returns = raw_returns if isinstance(raw_returns, Mapping) else {}
    finance = raw_finance if isinstance(raw_finance, Mapping) else {}
    return_profile = returns.get("profile") if isinstance(returns, Mapping) else {}
    finance_profile = finance.get("profile") if isinstance(finance, Mapping) else {}

    matched = int(reports.get("matched_rows") or 0)
    ready = reports.get("ready_result_counts")
    conclusion = (
        "✅ Найдены исторические LEFT_OUT report-запросы Uzum. Следующий шаг — безопасно проверить структуру готового файла."
        if matched > 0
        else "⚠️ Готовых/старых LEFT_OUT report-запросов для магазина не найдено. Следующий шаг — отдельно создать официальный LEFT_OUT_REPORT и проверить его результат."
    )

    return "\n".join(
        [
            "🔎 <b>R102 · Historical FBO source probe</b>",
            "",
            f"🏪 Shop: <code>{int(result.get('shop_id') or 0)}</code>",
            "• Режим: <b>только чтение</b> · FBO-only · FBS/DBS запросов: <b>0</b>",
            "",
            "<b>Официальные документы Uzum:</b>",
            f"• LEFT_OUT_REPORT / LEFT_OUT_REPORT_2024: <b>{matched}</b>",
            f"• Job types: <code>{_counts(reports.get('job_counts'))}</code>",
            f"• Statuses: <code>{_counts(reports.get('status_counts'))}</code>",
            f"• С готовым result: <code>{_counts(ready)}</code>",
            f"• Ошибок отдельных report-фильтров: <b>{int(reports.get('query_errors') or 0)}</b>",
            "• Signed download links: <b>не выводятся</b>.",
            "",
            "<b>FBO return source:</b>",
            f"• Заголовков: <b>{int(returns.get('headers') or 0)}</b> · деталей: <b>{int(returns.get('details') or 0)}</b>",
            f"• FBS/DBS строк отброшено: <b>{int(returns.get('ignored_non_fbo') or 0)}</b>",
            f"• Enum: <code>{_enums(return_profile)}</code>",
            f"• Paths: <code>{_paths(return_profile)}</code>",
            "",
            "<b>Finance source:</b>",
            f"• FBO/unknown строк: <b>{int(finance.get('rows') or 0)}</b>",
            f"• FBS/DBS строк отброшено: <b>{int(finance.get('ignored_non_fbo') or 0)}</b>",
            f"• Enum: <code>{_enums(finance_profile)}</code>",
            f"• Paths: <code>{_paths(finance_profile)}</code>",
            "",
            conclusion,
            "",
            "ℹ️ Probe ничего не добавляет в реестр потерь и не отправляет клиентские уведомления.",
        ]
    )


__all__ = [
    "NON_FBO_SCHEMES",
    "POLICY_VERSION",
    "REPORT_JOB_TYPES",
    "REPORT_REQUEST_PATH",
    "probe_existing_historical_sources",
    "render_probe_text",
]
