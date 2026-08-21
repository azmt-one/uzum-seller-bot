from __future__ import annotations

"""Secret-free structural profiling for R97 loss source discovery.

The profiler intentionally records no arbitrary values. It keeps only bounded
field-name signatures, nested field paths and values from a small allow-list of
enum-like business fields. This is enough to establish real DTO contracts from
admin diagnostics without logging tokens, prices, customer data or free-form
text.
"""

from collections import Counter
from collections.abc import Iterable, Mapping
from typing import Any

_ENUM_FIELDS = (
    "status",
    "state",
    "orderStatus",
    "type",
    "returnType",
    "source",
    "operationType",
    "operation",
    "compensationType",
)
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
)
_MAX_SIGNATURES = 6
_MAX_ENUM_VALUES = 12
_MAX_FIELD_PATHS = 40
_MAX_DEPTH = 4
_MAX_COLLECTION_ITEMS = 6


def _safe_key(value: Any) -> str:
    key = str(value or "").strip()
    lowered = key.casefold()
    if not key or any(part in lowered for part in _SENSITIVE_KEY_PARTS):
        return ""
    return key[:64]


def _enum_text(value: Any) -> str:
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
    text = str(value).strip().upper()
    if not text or len(text) > 80:
        return ""
    if not all(char.isalnum() or char in "_-.:/ " for char in text):
        return ""
    return text


def _collect_field_paths(
    value: Any,
    *,
    prefix: str = "",
    depth: int = 0,
    output: Counter[str],
) -> None:
    """Collect bounded structural paths without recording business values."""

    if depth >= _MAX_DEPTH:
        return
    if isinstance(value, Mapping):
        for raw_key, nested in value.items():
            key = _safe_key(raw_key)
            if not key:
                continue
            path = f"{prefix}.{key}" if prefix else key
            output[path] += 1
            if isinstance(nested, (Mapping, list, tuple)):
                _collect_field_paths(
                    nested,
                    prefix=path,
                    depth=depth + 1,
                    output=output,
                )
        return
    if isinstance(value, (list, tuple)):
        for nested in list(value)[:_MAX_COLLECTION_ITEMS]:
            if isinstance(nested, (Mapping, list, tuple)):
                _collect_field_paths(
                    nested,
                    prefix=prefix,
                    depth=depth + 1,
                    output=output,
                )


def _profile_rows(rows: Iterable[Mapping[str, Any]]) -> dict[str, Any]:
    signatures: Counter[str] = Counter()
    field_paths: Counter[str] = Counter()
    enums: dict[str, Counter[str]] = {field: Counter() for field in _ENUM_FIELDS}
    count = 0
    for raw in rows:
        if not isinstance(raw, Mapping):
            continue
        count += 1
        keys = sorted(
            key
            for key in (_safe_key(value) for value in raw.keys())
            if key
        )
        if keys:
            signatures[",".join(keys[:40])] += 1
        _collect_field_paths(raw, output=field_paths)
        for field in _ENUM_FIELDS:
            value = raw.get(field)
            normalized = _enum_text(value)
            if normalized:
                enums[field][normalized] += 1

    signature_rows = [
        {"keys": signature, "rows": int(rows_count)}
        for signature, rows_count in signatures.most_common(_MAX_SIGNATURES)
    ]
    enum_rows = {
        field: {
            value: int(value_count)
            for value, value_count in counter.most_common(_MAX_ENUM_VALUES)
        }
        for field, counter in enums.items()
        if counter
    }
    return {
        "rows": int(count),
        "field_signatures": signature_rows,
        "field_paths": [
            path for path, _rows_count in field_paths.most_common(_MAX_FIELD_PATHS)
        ],
        "enum_counts": enum_rows,
    }


def profile_loss_sources(
    *,
    finance_orders: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    fbs_orders: Iterable[Mapping[str, Any]],
    invoice_wrappers: Iterable[Mapping[str, Any]],
) -> dict[str, Any]:
    """Return bounded source-shape evidence suitable for admin-only status."""

    return {
        "finance": _profile_rows(finance_orders),
        "returns": _profile_rows(returns),
        "fbs": _profile_rows(fbs_orders),
        "invoices": _profile_rows(
            (
                row.get("header")
                if isinstance(row, Mapping) and isinstance(row.get("header"), Mapping)
                else row
            )
            for row in invoice_wrappers
            if isinstance(row, Mapping)
        ),
    }


__all__ = ["profile_loss_sources"]
