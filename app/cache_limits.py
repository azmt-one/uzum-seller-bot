from __future__ import annotations

from collections.abc import Callable, MutableMapping
from typing import TypeVar

K = TypeVar("K")
V = TypeVar("V")


def prune_mapping(
    values: MutableMapping[K, V],
    max_entries: int,
    *,
    keep: K | None = None,
    can_remove: Callable[[V], bool] | None = None,
) -> None:
    """Bound a process cache without removing a protected or active entry."""

    target = max(1, int(max_entries))
    for key in list(values):
        if len(values) < target:
            break
        if key == keep:
            continue
        value = values[key]
        if can_remove is not None and not can_remove(value):
            continue
        values.pop(key, None)
