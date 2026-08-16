from __future__ import annotations

"""Quantity precedence boundary for invoice DTOs.

Uzum payloads can carry parent/product/SKU mappings with quantity-like fields at
several nesting levels.  R73/R81 normalizes an invoice SKU line by writing the
canonical child ``quantityToStock`` and ``quantityAccepted`` at the top level.
Those normalized child values must win over nested parent/aggregate values.

R85 therefore applies two stages:

1. a usable top-level alias on the normalized SKU line is authoritative;
2. recursive alias recovery is used only when no usable direct alias exists.

The fallback keeps compatibility with older embedded DTO shapes, while nested
parent totals can no longer invalidate an already-normalized child line.
"""

import logging
from collections.abc import Iterable, Mapping
from decimal import Decimal, InvalidOperation
from typing import Any

from .r85_invoice_line_quantities import quantity_from_normalized_line

LOGGER = logging.getLogger("loss_history.r85")


def _walk_mappings(value: Any, *, max_depth: int = 3) -> Iterable[Mapping[str, Any]]:
    queue: list[tuple[Any, int]] = [(value, 0)]
    seen: set[int] = set()
    while queue:
        current, depth = queue.pop(0)
        if not isinstance(current, Mapping):
            continue
        marker = id(current)
        if marker in seen:
            continue
        seen.add(marker)
        yield current
        if depth >= max_depth:
            continue
        for nested in current.values():
            if isinstance(nested, Mapping):
                queue.append((nested, depth + 1))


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


def _recursive_quantity_from_tree(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
) -> tuple[int | None, bool, int]:
    """Legacy recursive recovery, used only when no direct SKU alias exists."""

    inspected_hits = 0
    mappings = list(_walk_mappings(source))
    for alias in aliases:
        normalized = str(alias).casefold()
        values: set[int] = set()
        alias_hits = 0
        for mapping in mappings:
            for key, raw in mapping.items():
                if str(key).casefold() != normalized:
                    continue
                parsed = _parse_nonnegative_int(raw)
                if parsed is None:
                    continue
                alias_hits += 1
                values.add(parsed)
        inspected_hits += alias_hits
        if not values:
            continue
        if len(values) > 1:
            return None, True, inspected_hits
        return next(iter(values)), False, inspected_hits
    return None, False, inspected_hits


def quantity_from_tree(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
) -> tuple[int | None, bool, int]:
    """Prefer normalized child quantities and recurse only for legacy shapes."""

    return quantity_from_normalized_line(
        source,
        aliases,
        fallback=_recursive_quantity_from_tree,
    )


LOGGER.info(
    "LOSS_RECONCILIATION_R85_QUANTITY_BOUNDARY_LOADED: "
    "normalized_top_level_first=True nested_parent_conflict_blocked=True "
    "legacy_recursive_fallback=True"
)
