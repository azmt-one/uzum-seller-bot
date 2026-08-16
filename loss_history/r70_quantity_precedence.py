from __future__ import annotations

"""Quantity precedence boundary for R70 invoice DTOs.

Uzum payloads can carry generic quantity-like fields alongside the documented
invoice fields.  Treat aliases as an ordered fallback chain: the first alias
that is actually present is authoritative.  Conflicting values for that same
alias still fail closed, but a lower-priority generic field cannot invalidate a
valid documented quantity.
"""

from collections.abc import Iterable, Mapping
from decimal import Decimal, InvalidOperation
from typing import Any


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


def quantity_from_tree(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
) -> tuple[int | None, bool, int]:
    """Return the first present alias, rejecting only same-alias conflicts."""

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
