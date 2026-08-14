from __future__ import annotations

from collections.abc import Mapping
from typing import Any


def finance_reverse_units(
    legacy: Any,
    item: Mapping[str, Any],
) -> tuple[int, int, int]:
    """Return effective reverse, cancelled and buyer-return units.

    Uzum documents ``cancelled`` and ``amountReturns`` as separate quantities.
    They therefore add when different units of one order line followed different
    reverse paths. The sum is capped by ``amount`` so malformed/overlapping
    counters can never put more units in reverse transit than existed in the
    line. For a fully CANCELED row whose historical DTO omitted ``cancelled``,
    ``amount`` is the conservative cancellation fallback.
    """

    status = legacy._status_code(
        legacy._first(item, "status", "state", "orderStatus")
    )
    amount = int(legacy._quantity(item, "amount", "quantity") or 0)
    buyer_returns = max(
        0,
        int(legacy._quantity(item, "amountReturns", "returnAmount") or 0),
    )
    cancelled = max(
        0,
        int(
            legacy._quantity(
                item,
                "cancelled",
                "canceled",
                "cancelledAmount",
            )
            or 0
        ),
    )
    if status == "CANCELED" and cancelled <= 0 and amount > 0:
        cancelled = amount

    raw_reverse = cancelled + buyer_returns
    if amount > 0:
        effective = min(amount, raw_reverse)
    else:
        effective = raw_reverse
    return max(0, int(effective)), cancelled, buyer_returns
