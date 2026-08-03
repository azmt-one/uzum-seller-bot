from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any

MISSING_QUANTITY_FIELDS = (
    "quantityMissing",
    "missingQuantity",
    "shortageQuantity",
    "quantityLost",
    "lostQuantity",
)

DEFECTED_QUANTITY_FIELDS = (
    "quantityDefected",
    "defectedQuantity",
    "defectiveQuantity",
    "damagedQuantity",
)


@dataclass(frozen=True)
class LossQuantityObservation:
    missing: float | None
    defected: float | None
    missing_available: bool
    defected_available: bool


def _numeric_field(
    source: Mapping[str, Any],
    names: tuple[str, ...],
) -> tuple[float | None, bool]:
    lower_keys = {str(key).casefold(): key for key in source}
    for name in names:
        actual = name if name in source else lower_keys.get(name.casefold())
        if actual is None:
            continue
        value = source.get(actual)
        if value is None or isinstance(value, bool):
            return None, True
        try:
            return float(str(value).strip().replace(" ", "").replace(",", ".")), True
        except (TypeError, ValueError):
            return None, True
    return None, False


def observe_loss_quantities(source: Any) -> LossQuantityObservation:
    if not isinstance(source, Mapping):
        return LossQuantityObservation(None, None, False, False)
    missing, missing_available = _numeric_field(source, MISSING_QUANTITY_FIELDS)
    defected, defected_available = _numeric_field(
        source,
        DEFECTED_QUANTITY_FIELDS,
    )
    return LossQuantityObservation(
        missing=missing,
        defected=defected,
        missing_available=missing_available,
        defected_available=defected_available,
    )


def preserve_unavailable_quantities(
    previous: Mapping[str, Mapping[str, Any]],
    current: Mapping[str, Mapping[str, Any]],
    *,
    missing_available: bool,
    defected_available: bool,
) -> dict[str, dict[str, Any]]:
    """Keep the last known counters when Uzum omits a deprecated field."""

    result: dict[str, dict[str, Any]] = {}
    for key, source in current.items():
        item = dict(source)
        old = previous.get(key) or {}
        if not missing_available:
            item["missing_qty"] = max(0, int(old.get("missing_qty") or 0))
        if not defected_available:
            item["defected_qty"] = max(0, int(old.get("defected_qty") or 0))
        result[str(key)] = item
    return result
