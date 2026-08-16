from __future__ import annotations

"""R85 quantity boundary for normalized FBO invoice SKU lines.

R84 live diagnostics for shop 41000 proved that invoice history was present
(2839 Seller lines and 2839 cabinet lines), yet the movement reconciler built
zero shipped SKUs while reporting zero unmapped invoice identities.  That
combination means rows were discarded before SKU mapping, at the quantity
stage.

R73/R81 already normalizes a SKU line by writing canonical top-level
``quantityToStock`` and ``quantityAccepted`` values.  The old R75 adapter then
fed that normalized line back into a recursive quantity scanner.  A nested
product/SKU DTO carrying the same field name with a parent/aggregate value could
therefore conflict with the canonical child value and invalidate the whole
line.  Generic nested quantity-like fields must not override a normalized SKU
line either.

This module makes the semantic boundary explicit: a usable top-level alias is
authoritative.  Recursive recovery is used only when the normalized line has no
usable direct alias at all.  The conservative fallback is preserved for older
embedded DTOs that were never normalized.
"""

from collections.abc import Mapping
from decimal import Decimal, InvalidOperation
from typing import Any, Callable

FORMULA_VERSION = 20
MAPPING_STRATEGY = "r85_normalized_invoice_line_quantity_precedence"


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


def _direct_alias_value(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
) -> tuple[int | None, bool, int]:
    """Read ordered aliases from this SKU-line mapping only, never nested DTOs."""

    folded: dict[str, list[Any]] = {}
    for key, raw in source.items():
        folded.setdefault(str(key).casefold(), []).append(raw)

    hits = 0
    for alias in aliases:
        values: set[int] = set()
        for raw in folded.get(str(alias).casefold(), []):
            parsed = _parse_nonnegative_int(raw)
            if parsed is None:
                continue
            hits += 1
            values.add(parsed)
        if not values:
            continue
        if len(values) > 1:
            return None, True, hits
        return next(iter(values)), False, hits
    return None, False, hits


def quantity_from_normalized_line(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
    *,
    fallback: Callable[[Mapping[str, Any], tuple[str, ...]], tuple[int | None, bool, int]],
) -> tuple[int | None, bool, int]:
    """Prefer canonical direct SKU quantities; recurse only for legacy shapes."""

    value, conflict, hits = _direct_alias_value(source, aliases)
    if value is not None or conflict:
        return value, conflict, hits
    return fallback(source, aliases)


__all__ = [
    "FORMULA_VERSION",
    "MAPPING_STRATEGY",
    "quantity_from_normalized_line",
]
