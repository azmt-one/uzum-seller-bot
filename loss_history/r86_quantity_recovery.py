from __future__ import annotations

"""R86 recovery for live FBO invoice quantities.

The R85 live diagnostic for shop 41000 proved a very specific state:
Seller and manager sources both returned 2,839 accepted invoice lines, source
scans were complete, invoice identity mapping had zero unmapped lines and zero
invalid quantity lines, yet the movement ledger contained zero shipped SKUs and
zero shipped units.

That can only happen when every normalized line reaches R75 with a zero shipment
baseline. Two existing behaviours can create that state without any source
error:

* R73 treats a literal child zero as final even when the parent invoice-product
  total is positive and mathematically identifies that one zero as a placeholder;
* R80 unions equal-size Seller/cabinet invoice wrappers by keeping one whole
  wrapper. It therefore discards complementary quantity values from the other
  source when both endpoints return the same SKU lines.

R86 fixes both at the source boundary, before movement accounting:

1. a single zero child is recovered from an exact positive parent residual;
2. duplicate Seller/cabinet invoices are merged SKU-by-SKU;
3. a positive quantity wins over a zero/missing representation of the same
   semantic field;
4. conflicting positive values are never guessed: the line is marked so the
   R85 quantity boundary fails it closed.

No Market Plus quantities are used by this module.
"""

from collections import Counter
from collections.abc import Mapping
from dataclasses import replace
from decimal import Decimal, InvalidOperation
from typing import Any

from . import r73_invoice_quantity_recovery as _r73
from . import r79_hybrid_invoice_source as _r79

FORMULA_VERSION = 21
MAPPING_STRATEGY = "r86_dual_source_quantity_recovery"

_TO_STOCK_ALIASES = (
    "quantityToStock",
    "toStock",
    "quantity",
    "plannedQuantity",
    "quantityPlanned",
    "quantityDeclared",
)
_ACCEPTED_ALIASES = (
    "quantityAccepted",
    "acceptedQuantity",
    "accepted",
    "acceptedAmount",
)

_ORIGINAL_INFER_DIMENSION = _r73._infer_dimension
_ORIGINAL_MERGE_SNAPSHOTS = _r79._merge_snapshots
_INSTALLED = False


def _parse_nonnegative_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        return None
    return int(number)


def _direct_quantity(source: Mapping[str, Any], aliases: tuple[str, ...]) -> int | None:
    folded = {str(key).casefold(): value for key, value in source.items()}
    for alias in aliases:
        if alias.casefold() not in folded:
            continue
        parsed = _parse_nonnegative_int(folded[alias.casefold()])
        if parsed is not None:
            return parsed
    return None


def _infer_dimension_r86(
    values: list[int | None],
    parent_total: int | None,
) -> tuple[list[int | None], int, bool]:
    """Recover one zero placeholder when the parent residual is exact.

    Existing None-based recovery remains unchanged. A literal zero is only
    reinterpreted when all other children plus that zero are strictly below a
    positive parent total and there is exactly one zero candidate. This is the
    same mathematical uniqueness requirement already used for one None child.
    """

    recovered, inferred, conflict = _ORIGINAL_INFER_DIMENSION(values, parent_total)
    if parent_total is None or inferred or not conflict:
        return recovered, inferred, conflict
    if int(parent_total) <= 0 or any(value is None for value in values):
        return recovered, inferred, conflict

    known_sum = sum(int(value or 0) for value in values)
    if known_sum >= int(parent_total):
        return recovered, inferred, conflict
    zero_indexes = [index for index, value in enumerate(values) if int(value or 0) == 0]
    if len(zero_indexes) != 1:
        return recovered, inferred, conflict

    residual = int(parent_total) - known_sum
    if residual <= 0:
        return recovered, inferred, conflict
    patched = list(values)
    patched[zero_indexes[0]] = residual
    return patched, 1, False


def _identity(source: Mapping[str, Any]) -> tuple[str, ...]:
    def value(*names: str) -> str:
        raw = _r79._first_value(source, *names)
        return str(raw or "").strip().casefold()

    sku = value("skuId", "sku_id")
    if sku:
        return ("sku", sku)
    barcode = value("barcode", "barCode", "ean")
    if barcode:
        return ("barcode", barcode)
    seller_code = value("sellerItemCode", "seller_item_code", "article", "vendorCode")
    if seller_code:
        return ("seller", seller_code)
    product = value("productId", "product_id")
    title = value("skuFullTitle", "sku_full_title", "skuTitle", "sku_title", "title")
    if product and title:
        return ("product_title", product, title)
    return ()


def _merge_quantity(
    target: dict[str, Any],
    secondary: Mapping[str, Any],
    *,
    canonical: str,
    aliases: tuple[str, ...],
) -> None:
    left = _direct_quantity(target, aliases)
    right = _direct_quantity(secondary, aliases)

    if left is None and right is None:
        return
    if left is None:
        target[canonical] = int(right or 0)
        target.setdefault("_r86_quantity_recovered_from_peer", []).append(canonical)
        return
    if right is None:
        target[canonical] = int(left)
        return
    if left == right:
        target[canonical] = int(left)
        return

    # Zero is a common empty/default representation in one of the two APIs.
    # Prefer the independently observed positive value, never the zero.
    if left == 0 < right:
        target[canonical] = int(right)
        target.setdefault("_r86_quantity_recovered_from_peer", []).append(canonical)
        return
    if right == 0 < left:
        target[canonical] = int(left)
        return

    # Two different positive values are a real source disagreement. Preserve
    # the primary value for diagnostics but make R85 reject the semantic field.
    conflicts = target.setdefault("_r86_quantity_conflicts", [])
    if canonical not in conflicts:
        conflicts.append(canonical)
    target.setdefault("_r86_quantity_peer_values", {})[canonical] = [int(left), int(right)]


def _merge_item(primary: Mapping[str, Any], secondary: Mapping[str, Any]) -> dict[str, Any]:
    row = dict(primary)
    for key, value in secondary.items():
        if key.startswith("_r"):
            continue
        if row.get(key) in (None, "") and value not in (None, ""):
            row[key] = value

    _merge_quantity(row, secondary, canonical="quantityToStock", aliases=_TO_STOCK_ALIASES)
    _merge_quantity(row, secondary, canonical="quantityAccepted", aliases=_ACCEPTED_ALIASES)
    return row


def _merge_wrapper(primary: Mapping[str, Any], secondary: Mapping[str, Any]) -> dict[str, Any]:
    left_items = [dict(row) for row in primary.get("_r70_items", []) if isinstance(row, Mapping)]
    right_items = [dict(row) for row in secondary.get("_r70_items", []) if isinstance(row, Mapping)]

    left_ids = [_identity(row) for row in left_items]
    right_ids = [_identity(row) for row in right_items]
    left_counts = Counter(identity for identity in left_ids if identity)
    right_counts = Counter(identity for identity in right_ids if identity)
    right_by_id = {
        identity: row
        for identity, row in zip(right_ids, right_items, strict=True)
        if identity and right_counts[identity] == 1
    }

    merged_items: list[dict[str, Any]] = []
    seen: set[tuple[str, ...]] = set()
    for identity, row in zip(left_ids, left_items, strict=True):
        if identity and left_counts[identity] == 1 and identity in right_by_id:
            merged_items.append(_merge_item(row, right_by_id[identity]))
            seen.add(identity)
        else:
            merged_items.append(row)
            if identity:
                seen.add(identity)

    # Keep a SKU that exists only in the secondary source instead of letting an
    # equal wrapper line count decide which complete source wins.
    for identity, row in zip(right_ids, right_items, strict=True):
        if identity and identity in seen:
            continue
        merged_items.append(row)
        if identity:
            seen.add(identity)

    wrapper = dict(primary)
    wrapper["_r70_items"] = merged_items
    return wrapper


def _merge_snapshots_r86(primary: Any, secondary: Any) -> Any:
    """Union duplicate invoices and merge complementary SKU quantities."""

    # Start from the proven R80 union so all snapshot completeness/pagination
    # accounting remains untouched.
    union = _ORIGINAL_MERGE_SNAPSHOTS(primary, secondary)

    left = {
        _r79._invoice_id(wrapper): dict(wrapper)
        for wrapper in getattr(primary, "invoices", ())
        if isinstance(wrapper, Mapping) and _r79._invoice_id(wrapper)
    }
    right = {
        _r79._invoice_id(wrapper): dict(wrapper)
        for wrapper in getattr(secondary, "invoices", ())
        if isinstance(wrapper, Mapping) and _r79._invoice_id(wrapper)
    }

    rebuilt: list[dict[str, Any]] = []
    for raw in getattr(union, "invoices", ()):
        if not isinstance(raw, Mapping):
            continue
        wrapper = dict(raw)
        invoice_id = _r79._invoice_id(wrapper)
        if invoice_id and invoice_id in left and invoice_id in right:
            # Match the old R80 choice of the richer wrapper as primary, then
            # merge the other source SKU-by-SKU even when line counts are equal.
            if _r79._item_count(right[invoice_id]) > _r79._item_count(left[invoice_id]):
                wrapper = _merge_wrapper(right[invoice_id], left[invoice_id])
            else:
                wrapper = _merge_wrapper(left[invoice_id], right[invoice_id])
        rebuilt.append(wrapper)

    return replace(
        union,
        invoices=tuple(rebuilt),
        accepted_records=len(rebuilt),
        accepted_lines=sum(_r79._item_count(wrapper) for wrapper in rebuilt),
    )


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _r73._infer_dimension = _infer_dimension_r86
    _r79._merge_snapshots = _merge_snapshots_r86
    _INSTALLED = True


__all__ = ["FORMULA_VERSION", "MAPPING_STRATEGY", "install"]
