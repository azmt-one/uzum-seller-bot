from __future__ import annotations

"""R91 safe structure evidence for unmapped historical FBO movements.

R90 proved that the remaining production blocker is mapping completeness, not
publication policy: several live shops have a handful of invoice rows that do
not join the current SKU catalogue, while shop 41000 has also exposed unmapped
outbound movements.  The previous diagnostic sample printed only a few known
identity values, so a structurally valid DTO with a new/nested identity shape
collapsed to the useless string ``invoice``.

R91 does not change reconciliation, quantities, aliases or publication rules.
It replaces only the diagnostic formatter used when a mapping has already
failed.  The formatter exposes a bounded view of field names and allow-listed
identity values so the next live run can distinguish:

* identity truly absent from the row;
* identity present under an unexpected nested DTO;
* a generic line id with no marketplace SKU identity;
* identity present but unresolved against the current catalogue.

No arbitrary payload values are emitted.  Authorization, cookies, sessions,
tokens, passwords and other secret-like fields are excluded entirely.
"""

import logging
from collections.abc import Mapping
from typing import Any

from . import r75_flow_reconciliation as _r75

DIAGNOSTIC_VERSION = 91
SAMPLE_LIMIT = 220
LOGGER = logging.getLogger("loss_history.r91")

_INSTALLED = False

_SENSITIVE_FRAGMENTS = (
    "authorization",
    "cookie",
    "session",
    "token",
    "secret",
    "password",
    "passwd",
    "api_key",
    "apikey",
    "access_key",
    "refresh",
)

_IDENTITY_ALIASES: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("sku", ("skuId", "sku_id", "skuID")),
    ("product", ("productId", "product_id", "productID")),
    ("barcode", ("barcode", "barCode", "ean")),
    (
        "seller",
        ("sellerItemCode", "seller_item_code", "vendorCode", "article"),
    ),
    ("order", ("orderId", "order_id", "customerOrderId")),
)

_CONTEXTUAL_ID_HINTS = (
    "sku",
    "product",
    "order",
    "invoice",
    "return",
)


def _safe_key(value: Any) -> str:
    key = str(value or "").strip()
    if not key:
        return ""
    folded = key.casefold()
    if any(fragment in folded for fragment in _SENSITIVE_FRAGMENTS):
        return ""
    return key[:48]


def _safe_identity_value(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if not isinstance(value, (str, int, float)):
        return ""
    text = " ".join(str(value).strip().split())
    if not text or len(text) > 80:
        return ""
    # Identity fields are expected to be compact identifiers.  Keeping the
    # character set narrow prevents an unexpectedly repurposed API field from
    # leaking free-form payloads into logs.
    allowed = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_.:/")
    if any(char not in allowed for char in text):
        return ""
    return text[:64]


def _folded(source: Mapping[str, Any]) -> dict[str, tuple[str, Any]]:
    output: dict[str, tuple[str, Any]] = {}
    for raw_key, value in source.items():
        key = _safe_key(raw_key)
        if not key:
            continue
        output.setdefault(key.casefold(), (key, value))
    return output


def _walk_mappings(
    value: Any,
    *,
    path: str = "",
    depth: int = 0,
    max_depth: int = 3,
) -> list[tuple[str, Mapping[str, Any]]]:
    if depth > max_depth:
        return []
    rows: list[tuple[str, Mapping[str, Any]]] = []
    if isinstance(value, Mapping):
        rows.append((path, value))
        for raw_key, child in value.items():
            key = _safe_key(raw_key)
            if not key:
                continue
            child_path = f"{path}.{key}" if path else key
            if isinstance(child, Mapping):
                rows.extend(
                    _walk_mappings(
                        child,
                        path=child_path,
                        depth=depth + 1,
                        max_depth=max_depth,
                    )
                )
            elif isinstance(child, (list, tuple)):
                for index, item in enumerate(child[:2]):
                    if isinstance(item, Mapping):
                        rows.extend(
                            _walk_mappings(
                                item,
                                path=f"{child_path}[{index}]",
                                depth=depth + 1,
                                max_depth=max_depth,
                            )
                        )
    return rows


def _identity_evidence(source: Mapping[str, Any]) -> list[str]:
    evidence: list[str] = []
    seen: set[str] = set()
    for path, mapping in _walk_mappings(source):
        folded = _folded(mapping)
        explicit_here = False
        for label, aliases in _IDENTITY_ALIASES:
            for alias in aliases:
                hit = folded.get(alias.casefold())
                if hit is None:
                    continue
                key, raw_value = hit
                value = _safe_identity_value(raw_value)
                if not value:
                    continue
                field_path = f"{path}.{key}" if path else key
                item = f"{label}={field_path}:{value}"
                if item not in seen:
                    seen.add(item)
                    evidence.append(item)
                explicit_here = True
                break
        if explicit_here:
            continue
        # A generic nested `id` can still reveal the DTO shape, but it is not
        # labelled as a SKU id.  This avoids repeating the old R81 mistake where
        # an invoice-line id was mistaken for marketplace SKU identity.
        if path and any(hint in path.casefold() for hint in _CONTEXTUAL_ID_HINTS):
            hit = folded.get("id")
            if hit is not None:
                key, raw_value = hit
                value = _safe_identity_value(raw_value)
                if value:
                    item = f"ctx_id={path}.{key}:{value}"
                    if item not in seen:
                        seen.add(item)
                        evidence.append(item)
        if len(evidence) >= 5:
            break
    return evidence[:5]


def _nested_shapes(source: Mapping[str, Any]) -> list[str]:
    shapes: list[str] = []
    for raw_key, child in source.items():
        key = _safe_key(raw_key)
        if not key:
            continue
        mapping: Mapping[str, Any] | None = None
        if isinstance(child, Mapping):
            mapping = child
        elif isinstance(child, (list, tuple)):
            mapping = next((item for item in child[:2] if isinstance(item, Mapping)), None)
        if mapping is None:
            continue
        child_keys = [_safe_key(value) for value in mapping.keys()]
        child_keys = [value for value in child_keys if value][:7]
        shapes.append(f"{key}[{','.join(child_keys)}]")
        if len(shapes) >= 3:
            break
    return shapes


def _top_keys(source: Mapping[str, Any]) -> list[str]:
    keys = [_safe_key(value) for value in source.keys()]
    return [value for value in keys if value][:12]


def mapping_sample(legacy: Any, source: Mapping[str, Any], source_name: str) -> str:
    """Return bounded, secret-free structural evidence for one failed mapping."""

    del legacy
    label = _safe_key(source_name) or "unknown"
    identity = _identity_evidence(source)
    nested = _nested_shapes(source)
    top_keys = _top_keys(source)

    folded = _folded(source)
    line_id = ""
    generic_id = folded.get("id")
    if generic_id is not None:
        line_id = _safe_identity_value(generic_id[1])

    reason = "identity_present_unresolved" if identity else "identity_missing"
    parts = [f"{label}|r91={DIAGNOSTIC_VERSION}|reason={reason}"]
    if line_id:
        parts.append(f"line_id={line_id}")
    if identity:
        parts.append("ids=" + ",".join(identity))
    if nested:
        parts.append("nested=" + ";".join(nested))
    if top_keys:
        parts.append("keys=" + ",".join(top_keys))

    sample = "|".join(parts)
    return sample[:SAMPLE_LIMIT]


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _r75._mapping_sample = mapping_sample
    _INSTALLED = True
    LOGGER.info(
        "LOSS_RECONCILIATION_R91_LOADED: diagnostic_only=True "
        "unmapped_identity_structure=True arbitrary_values=False secrets=False"
    )


__all__ = [
    "DIAGNOSTIC_VERSION",
    "SAMPLE_LIMIT",
    "install",
    "mapping_sample",
]
