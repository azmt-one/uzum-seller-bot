from __future__ import annotations

"""R81 quantity and identity recovery for FBO invoice details.

Historical Seller/manager invoice DTOs are not uniform. In particular, an
invoice-line object can have its own ``id`` while the real marketplace SKU id
lives inside a nested ``sku``/``skuDto`` object. Older recovery code treated
that line id as ``skuId``. The quantity was then correct but every shipment row
failed to join the current product catalogue, producing ``flow_mapping_incomplete``
and an empty FBO ledger.

R81 keeps the conservative quantity rules from R73 and makes identity recovery
explicit: documented/nested SKU identity wins; a generic line ``id`` is only a
last-resort SKU id when no nested SKU identity exists.
"""

from collections.abc import Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

FORMULA_VERSION = 19
MAPPING_STRATEGY = "r81_parent_child_quantity_and_nested_identity_recovery"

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
_SKU_OBJECT_KEYS = (
    "sku",
    "skuDto",
    "skuInfo",
    "skuData",
    "skuForInvoiceDto",
)
_PRODUCT_OBJECT_KEYS = (
    "product",
    "productDto",
    "productInfo",
    "productData",
    "productForInvoiceDto",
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
    nested_identity_rows: int = 0
    line_id_fallback_rows: int = 0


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
    normalized = [(str(key).casefold(), value) for key, value in row.items()]
    for alias in aliases:
        target = alias.casefold()
        values = [_parse_int(value) for key, value in normalized if key == target]
        valid = [value for value in values if value is not None]
        if valid:
            return valid[0]
    return None


def _nested_mapping(row: Mapping[str, Any], legacy: Any, keys: tuple[str, ...]) -> Mapping[str, Any] | None:
    for key in keys:
        value = legacy._first(row, key)
        if isinstance(value, Mapping):
            return value
    return None


def _copy_if_missing(target: dict[str, Any], field: str, source: Mapping[str, Any] | None, legacy: Any, *aliases: str) -> bool:
    if source is None or legacy._first(target, field) not in (None, ""):
        return False
    value = legacy._first(source, *aliases)
    if value in (None, ""):
        return False
    target[field] = value
    return True


def _recover_identity(product: Mapping[str, Any], sku: dict[str, Any], legacy: Any) -> tuple[bool, bool]:
    """Return (used_nested_identity, used_generic_line_id_fallback)."""

    nested_sku = _nested_mapping(sku, legacy, _SKU_OBJECT_KEYS)
    nested_product = _nested_mapping(sku, legacy, _PRODUCT_OBJECT_KEYS)
    used_nested = False

    # A previous normalizer may already have copied the invoice-line `id` into
    # skuId. If a nested SKU object exists, its id is the canonical marketplace
    # identity and must replace that synthetic value.
    nested_sku_id = legacy._first(nested_sku, "skuId", "sku_id", "id") if nested_sku else None
    line_id = legacy._first(sku, "id")
    current_sku_id = legacy._first(sku, "skuId", "sku_id")
    if nested_sku_id not in (None, "") and (
        current_sku_id in (None, "")
        or (line_id not in (None, "") and str(current_sku_id) == str(line_id))
    ):
        sku["skuId"] = nested_sku_id
        used_nested = True

    for field, aliases in (
        ("barcode", ("barcode", "barCode", "ean")),
        ("sellerItemCode", ("sellerItemCode", "seller_item_code", "article", "vendorCode")),
        ("skuTitle", ("skuTitle", "sku_title", "title", "name")),
        ("skuFullTitle", ("skuFullTitle", "sku_full_title", "fullTitle", "title")),
    ):
        used_nested = _copy_if_missing(sku, field, nested_sku, legacy, *aliases) or used_nested

    if legacy._first(sku, "productId", "product_id") in (None, ""):
        value = None
        if nested_product is not None:
            value = legacy._first(nested_product, "productId", "product_id", "id")
        if value in (None, ""):
            value = legacy._first(product, "productId", "product_id", "id")
        if value not in (None, ""):
            sku["productId"] = value
            used_nested = used_nested or nested_product is not None

    if legacy._first(sku, "productTitle", "product_title") in (None, ""):
        value = None
        if nested_product is not None:
            value = legacy._first(nested_product, "productTitle", "product_title", "title", "name")
        if value in (None, ""):
            value = legacy._first(product, "productTitle", "product_title", "title")
        if value not in (None, ""):
            sku["productTitle"] = value

    for target, aliases in (
        ("commission", ("commission", "commissionPercent", "commissionRate")),
        ("purchasePrice", ("purchasePrice", "purchase_price")),
    ):
        if legacy._first(sku, target) is None:
            value = legacy._first(product, *aliases)
            if value is not None:
                sku[target] = value

    used_line_id = False
    if legacy._first(sku, "skuId", "sku_id") in (None, "") and line_id not in (None, ""):
        sku["skuId"] = line_id
        used_line_id = True
    return used_nested, used_line_id


def _looks_like_sku(row: Mapping[str, Any], legacy: Any) -> bool:
    if any(
        isinstance(legacy._first(row, key), (Mapping, list, tuple))
        for key in _EXPLICIT_SKU_KEYS
    ):
        return False
    nested_sku = _nested_mapping(row, legacy, _SKU_OBJECT_KEYS)
    return bool(
        legacy._first(row, "skuId", "sku_id", "barcode", "barCode", "sellerItemCode")
        is not None
        or nested_sku is not None
        or _direct_quantity(row, _TO_STOCK_KEYS) is not None
        or _direct_quantity(row, _ACCEPTED_KEYS) is not None
    )


def _collect_products(payload: Any, legacy: Any) -> list[dict[str, Any]]:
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
        items_are_skus = bool(generic_items) and all(_looks_like_sku(row, legacy) for row in generic_items)
        if explicit_skus or items_are_skus:
            products.append(dict(current))
            continue
        for key in (
            "payload", "data", "content", "result", "invoice", "items", *_PRODUCT_KEYS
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


def _infer_dimension(values: list[int | None], parent_total: int | None) -> tuple[list[int | None], int, bool]:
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
    recovered = list(values)
    recovered[unknown[0]] = parent_total - known_sum
    return recovered, 1, False


def normalize_detail_items(payload: Any, legacy: Any, *, fallback_extractor: Any | None = None) -> tuple[list[dict[str, Any]], RecoveryStats]:
    products = _collect_products(payload, legacy)
    if not products:
        if callable(fallback_extractor):
            rows = [dict(row) for row in fallback_extractor(payload) if isinstance(row, Mapping)]
            nested_rows = 0
            line_id_rows = 0
            for row in rows:
                nested, line_id = _recover_identity({}, row, legacy)
                nested_rows += int(nested)
                line_id_rows += int(line_id)
            return rows, RecoveryStats(
                sku_rows=len(rows),
                direct_complete_rows=len(rows),
                nested_identity_rows=nested_rows,
                line_id_fallback_rows=line_id_rows,
            )
        return [], RecoveryStats()

    output: list[dict[str, Any]] = []
    direct_complete = inferred_to_stock = inferred_accepted = 0
    single_sku_parent = unresolved = conflicts = 0
    nested_identity_rows = line_id_fallback_rows = 0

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
            nested, line_id = _recover_identity(product, row, legacy)
            nested_identity_rows += int(nested)
            line_id_fallback_rows += int(line_id)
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
            if nested:
                row["_r81_identity_origin"] = "nested_sku"
            elif line_id:
                row["_r81_identity_origin"] = "generic_line_id_fallback"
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
        nested_identity_rows=nested_identity_rows,
        line_id_fallback_rows=line_id_fallback_rows,
    )
