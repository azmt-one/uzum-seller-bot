from __future__ import annotations

"""R73 quantity recovery for Seller OpenAPI FBO invoice details.

The official Seller OpenAPI schema exposes ``quantityToStock`` and
``quantityAccepted`` both on ProductForInvoiceDto and on SkuForInvoiceDto.
Historical payloads are not guaranteed to populate every optional SKU field.
R73 therefore preserves the product/SKU relationship and recovers a missing
SKU quantity only when the parent totals make the value mathematically unique.

This module is deliberately conservative:
* documented SKU values win;
* a single missing child is inferred as parent total minus known siblings;
* a one-SKU product can inherit the parent total directly;
* multiple unresolved children are never guessed;
* impossible parent/child totals remain unresolved;
* unresolved rows are kept for diagnostics instead of poisoning every valid
  loss event in the shop.
"""

from collections.abc import Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

FORMULA_VERSION = 15
MAPPING_STRATEGY = "r73_parent_child_quantity_recovery_partial_verified"

_PRODUCT_KEYS = (
    "productForInvoiceDto",
    "productForInvoiceDtoList",
    "invoiceProducts",
    "products",
    "productList",
)
_EXPLICIT_SKU_KEYS = (
    "skuForInvoiceDtoList",
    "skuList",
    "skus",
)
_SKU_KEYS = (*_EXPLICIT_SKU_KEYS, "items")
_TO_STOCK_KEYS = (
    "quantityToStock",
    "toStock",
    "quantity",
    "plannedQuantity",
    "quantityPlanned",
    "quantityDeclared",
)
_ACCEPTED_KEYS = (
    "quantityAccepted",
    "acceptedQuantity",
    "accepted",
    "acceptedAmount",
)


@dataclass(frozen=True)
class RecoveryStats:
    product_rows: int = 0
    sku_rows: int = 0
    direct_complete_rows: int = 0
    inferred_to_stock_rows: int = 0
    inferred_accepted_rows: int = 0
    single_sku_parent_rows: int = 0
    unresolved_rows: int = 0
    parent_total_conflicts: int = 0


def _mapping_rows(value: Any) -> list[dict[str, Any]]:
    if isinstance(value, Mapping):
        return [dict(value)]
    if isinstance(value, (list, tuple)):
        return [dict(row) for row in value if isinstance(row, Mapping)]
    return []


def _parse_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        return None
    return int(number)


def _direct_quantity(row: Mapping[str, Any], aliases: tuple[str, ...]) -> int | None:
    """Use ordered aliases on this exact DTO only, never nested siblings."""

    normalized = [(str(key).casefold(), value) for key, value in row.items()]
    for alias in aliases:
        target = alias.casefold()
        values = [_parse_int(value) for key, value in normalized if key == target]
        valid = [value for value in values if value is not None]
        if valid:
            return valid[0]
    return None


def _looks_like_sku(row: Mapping[str, Any], legacy: Any) -> bool:
    if any(
        isinstance(legacy._first(row, key), (Mapping, list, tuple))
        for key in _EXPLICIT_SKU_KEYS
    ):
        return False
    return bool(
        legacy._first(row, "skuId", "sku_id", "barcode", "barCode", "sellerItemCode")
        is not None
        or _direct_quantity(row, _TO_STOCK_KEYS) is not None
        or _direct_quantity(row, _ACCEPTED_KEYS) is not None
    )


def _collect_products(payload: Any, legacy: Any) -> list[dict[str, Any]]:
    """Collect ProductForInvoiceDto-like objects without flattening SKU lists."""

    queue: list[tuple[Any, int]] = [(payload, 0)]
    seen: set[int] = set()
    products: list[dict[str, Any]] = []
    while queue:
        current, depth = queue.pop(0)
        if depth > 6:
            continue
        if isinstance(current, (list, tuple)):
            for value in current:
                if isinstance(value, (Mapping, list, tuple)):
                    queue.append((value, depth + 1))
            continue
        if not isinstance(current, Mapping):
            continue
        marker = id(current)
        if marker in seen:
            continue
        seen.add(marker)

        explicit_skus = any(
            isinstance(legacy._first(current, key), (Mapping, list, tuple))
            for key in _EXPLICIT_SKU_KEYS
        )
        generic_items = _mapping_rows(legacy._first(current, "items"))
        items_are_skus = bool(generic_items) and all(
            _looks_like_sku(row, legacy) for row in generic_items
        )
        if explicit_skus or items_are_skus:
            products.append(dict(current))
            continue

        # Generic ``items`` is often a response envelope, not a SKU list. Walk
        # it unless its children were proven SKU-like above.
        for key in (
            "payload",
            "data",
            "content",
            "result",
            "invoice",
            "items",
            *_PRODUCT_KEYS,
        ):
            nested = legacy._first(current, key)
            if isinstance(nested, (Mapping, list, tuple)):
                queue.append((nested, depth + 1))
    return products


def _sku_rows(product: Mapping[str, Any], legacy: Any) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for key in _EXPLICIT_SKU_KEYS:
        rows.extend(_mapping_rows(legacy._first(product, key)))
    if rows:
        return rows
    generic = _mapping_rows(legacy._first(product, "items"))
    if generic and all(_looks_like_sku(row, legacy) for row in generic):
        return generic
    return []


def _inherit_metadata(product: Mapping[str, Any], sku: dict[str, Any], legacy: Any) -> None:
    if legacy._first(sku, "skuId", "sku_id") is None:
        raw = legacy._first(sku, "id")
        if raw is not None:
            sku["skuId"] = raw
    for target, aliases in (
        ("productId", ("productId", "product_id", "id")),
        ("productTitle", ("productTitle", "product_title", "title")),
        ("commission", ("commission", "commissionPercent", "commissionRate")),
        ("purchasePrice", ("purchasePrice", "purchase_price")),
    ):
        if legacy._first(sku, target) is None:
            value = legacy._first(product, *aliases)
            if value is not None:
                sku[target] = value


def _infer_dimension(
    values: list[int | None],
    parent_total: int | None,
) -> tuple[list[int | None], int, bool]:
    """Infer one unknown child from an exact parent total.

    Returns (values, inferred_count, parent_conflict).
    """

    if parent_total is None:
        return values, 0, False
    known_sum = sum(value for value in values if value is not None)
    unknown = [index for index, value in enumerate(values) if value is None]
    if known_sum > parent_total:
        return values, 0, True
    if not unknown:
        return values, 0, known_sum != parent_total
    if len(unknown) != 1:
        return values, 0, False
    residual = parent_total - known_sum
    recovered = list(values)
    recovered[unknown[0]] = residual
    return recovered, 1, False


def normalize_detail_items(
    payload: Any,
    legacy: Any,
    *,
    fallback_extractor: Any | None = None,
) -> tuple[list[dict[str, Any]], RecoveryStats]:
    """Return canonical SKU rows plus conservative recovery metrics."""

    products = _collect_products(payload, legacy)
    if not products:
        if callable(fallback_extractor):
            rows = [dict(row) for row in fallback_extractor(payload) if isinstance(row, Mapping)]
            return rows, RecoveryStats(sku_rows=len(rows), direct_complete_rows=len(rows))
        return [], RecoveryStats()

    output: list[dict[str, Any]] = []
    direct_complete = 0
    inferred_to_stock = 0
    inferred_accepted = 0
    single_sku_parent = 0
    unresolved = 0
    conflicts = 0

    for product in products:
        children = _sku_rows(product, legacy)
        if not children:
            continue
        parent_to = _direct_quantity(product, _TO_STOCK_KEYS)
        parent_acc = _direct_quantity(product, _ACCEPTED_KEYS)

        to_values = [_direct_quantity(child, _TO_STOCK_KEYS) for child in children]
        acc_values = [_direct_quantity(child, _ACCEPTED_KEYS) for child in children]
        direct_mask = [
            to_values[index] is not None and acc_values[index] is not None
            for index in range(len(children))
        ]

        to_values, inferred_to, to_conflict = _infer_dimension(to_values, parent_to)
        acc_values, inferred_acc, acc_conflict = _infer_dimension(acc_values, parent_acc)
        inferred_to_stock += inferred_to
        inferred_accepted += inferred_acc
        conflicts += int(to_conflict) + int(acc_conflict)

        if len(children) == 1:
            if to_values[0] is None and parent_to is not None:
                to_values[0] = parent_to
                inferred_to_stock += 1
                single_sku_parent += 1
            if acc_values[0] is None and parent_acc is not None:
                acc_values[0] = parent_acc
                inferred_accepted += 1
                single_sku_parent += 1

        for index, raw in enumerate(children):
            row = dict(raw)
            _inherit_metadata(product, row, legacy)
            to_stock = to_values[index]
            accepted = acc_values[index]
            if direct_mask[index]:
                direct_complete += 1
            origin: list[str] = []
            if _direct_quantity(raw, _TO_STOCK_KEYS) is None and to_stock is not None:
                origin.append("to_stock_parent_residual")
            if _direct_quantity(raw, _ACCEPTED_KEYS) is None and accepted is not None:
                origin.append("accepted_parent_residual")
            if to_stock is not None:
                row["quantityToStock"] = int(to_stock)
            if accepted is not None:
                row["quantityAccepted"] = int(accepted)
            if origin:
                row["_r73_quantity_origin"] = ",".join(origin)
            if to_stock is None or accepted is None:
                unresolved += 1
                missing: list[str] = []
                if to_stock is None:
                    missing.append("quantityToStock")
                if accepted is None:
                    missing.append("quantityAccepted")
                row["_r73_invalid_quantity"] = ",".join(missing)
                row["_r73_parent_quantityToStock"] = parent_to
                row["_r73_parent_quantityAccepted"] = parent_acc
                row["_r73_sibling_count"] = len(children)
            output.append(row)

    return output, RecoveryStats(
        product_rows=len(products),
        sku_rows=len(output),
        direct_complete_rows=direct_complete,
        inferred_to_stock_rows=inferred_to_stock,
        inferred_accepted_rows=inferred_accepted,
        single_sku_parent_rows=single_sku_parent,
        unresolved_rows=unresolved,
        parent_total_conflicts=conflicts,
    )
