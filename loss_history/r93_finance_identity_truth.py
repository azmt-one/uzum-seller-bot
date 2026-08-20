from __future__ import annotations

"""R93 strict identity for Finance collision diagnostics.

The production helper ``finance_identity_key`` is intentionally permissive for
watcher continuity and can fall back to a visible SKU title. That is useful for
legacy notifications but not strong enough to decide whether Finance rows may be
deduplicated for money calculations.

This module upgrades only the R93 diagnostic analyzer. A strong Finance identity
requires an explicit order/sale-operation identifier plus an explicit SKU
identifier (SKU ID, seller SKU/article/offer ID, or barcode). Generic ``id`` and
all title/name fields are excluded. Ambiguous repeated identifiers fail closed.
"""

from collections.abc import Mapping, Sequence
from typing import Any

from . import r93_finance_identity_probe as _probe

POLICY_VERSION = 93
_INSTALLED = False
_ORIGINAL_ANALYZE = _probe.analyze_finance_rows


def _primitive_text(value: Any) -> str:
    if value is None or isinstance(value, (dict, list, tuple, set, bool)):
        return ""
    text = str(value).strip()
    return text if text and text not in {"-", "—", "0"} else ""


def _collect_named_values(
    value: Any,
    names: Sequence[str],
    *,
    depth: int = 0,
    max_depth: int = 5,
) -> set[str]:
    if depth > max_depth:
        return set()
    wanted = {str(name).casefold() for name in names}
    found: set[str] = set()
    if isinstance(value, Mapping):
        for key, nested in value.items():
            if str(key).casefold() in wanted:
                text = _primitive_text(nested)
                if text:
                    found.add(text)
            if isinstance(nested, (Mapping, list, tuple)):
                found.update(
                    _collect_named_values(
                        nested,
                        names,
                        depth=depth + 1,
                        max_depth=max_depth,
                    )
                )
    elif isinstance(value, (list, tuple)):
        for nested in value:
            if isinstance(nested, (Mapping, list, tuple)):
                found.update(
                    _collect_named_values(
                        nested,
                        names,
                        depth=depth + 1,
                        max_depth=max_depth,
                    )
                )
    return found


def _unique_explicit(value: Any, aliases: Sequence[str]) -> str:
    values = _collect_named_values(value, aliases)
    return next(iter(values)) if len(values) == 1 else ""


def _first_unambiguous_group(
    value: Any,
    groups: Sequence[Sequence[str]],
) -> tuple[str, str]:
    for aliases in groups:
        values = _collect_named_values(value, aliases)
        if len(values) > 1:
            # Conflicting values for a higher-priority semantic identifier are
            # not resolved by falling through to a weaker identity.
            return "", "ambiguous"
        if len(values) == 1:
            return next(iter(values)), str(aliases[0])
    return "", "missing"


def stable_finance_identity(row: Mapping[str, Any]) -> str:
    """Build a collision key from explicit durable IDs only, never titles."""

    order_value, order_source = _first_unambiguous_group(
        row,
        (
            ("orderId", "order_id"),
            ("orderNumber", "postingNumber"),
        ),
    )
    sale_value, sale_source = _first_unambiguous_group(
        row,
        (
            ("saleId", "sale_id"),
            ("operationId", "operation_id"),
            ("orderItemId", "orderItem_id", "order_item_id"),
        ),
    )
    sku_value, sku_source = _first_unambiguous_group(
        row,
        (
            ("skuId", "sku_id"),
            (
                "sellerSku",
                "sellerSKU",
                "seller_sku",
                "shopSku",
                "offerId",
                "sellerItemCode",
                "article",
            ),
            ("barcode", "barCode"),
        ),
    )

    if not sku_value or sku_source == "ambiguous":
        return ""
    transaction_parts: list[str] = []
    if order_value and order_source != "ambiguous":
        transaction_parts.append(f"order:{order_value}")
    if sale_value and sale_source != "ambiguous":
        transaction_parts.append(f"sale:{sale_value}")
    if not transaction_parts:
        return ""
    return "|".join([*transaction_parts, f"sku:{sku_value}"])


def analyze_finance_rows_strict(
    rows: list[dict[str, Any]],
    _legacy_identity_func: Any,
    **kwargs: Any,
) -> dict[str, Any]:
    """Use strict explicit identity while preserving the probe's metrics/UI."""

    return _ORIGINAL_ANALYZE(
        rows,
        stable_finance_identity,
        **kwargs,
    )


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _probe.analyze_finance_rows = analyze_finance_rows_strict
    _INSTALLED = True
    _probe.LOGGER.info(
        "FINANCE_IDENTITY_TRUTH_R93_LOADED: title_identity=False generic_id=False explicit_transaction_plus_sku=True"
    )


__all__ = [
    "POLICY_VERSION",
    "analyze_finance_rows_strict",
    "install",
    "stable_finance_identity",
]
