from __future__ import annotations

"""Compatibility boundary for historical FBO invoice quantities.

R67 intentionally fails closed when an invoice line cannot be interpreted.
Real Uzum responses use both the documented names and older/manager-session
aliases. This adapter keeps the R67 event model intact while normalising only
quantity field names and harmless over-acceptance.
"""

from collections.abc import Mapping
from typing import Any

_ACCEPTED_ALIASES = (
    "quantityAccepted",
    "acceptedQuantity",
    "accepted",
)
_TO_STOCK_ALIASES = (
    "quantityToStock",
    "toStock",
    "quantity",
)


class QuantityCompatLegacy:
    """Proxy legacy helpers while making invoice quantities schema-tolerant."""

    def __init__(self, legacy: Any) -> None:
        self._legacy = legacy
        self.accepted_alias_hits = 0
        self.to_stock_alias_hits = 0
        self.overaccepted_normalized = 0
        self.missing_accepted = 0
        self.missing_to_stock = 0

    def __getattr__(self, name: str) -> Any:
        return getattr(self._legacy, name)

    def _quantity(self, source: Mapping[str, Any], *names: str) -> int | None:
        requested = {str(name).casefold() for name in names}
        asks_accepted = "quantityaccepted" in requested
        asks_to_stock = bool(
            requested.intersection(
                {"quantitytostock", "quantity_to_stock", "tostock"}
            )
        )

        if asks_accepted:
            exact = self._legacy._quantity(source, "quantityAccepted")
            if exact is not None:
                return exact
            value = self._legacy._quantity(source, *_ACCEPTED_ALIASES[1:])
            if value is None:
                self.missing_accepted += 1
                return None
            self.accepted_alias_hits += 1
            return value

        if asks_to_stock:
            exact = self._legacy._quantity(source, "quantityToStock")
            if exact is None:
                planned = self._legacy._quantity(source, *_TO_STOCK_ALIASES[1:])
                if planned is None:
                    self.missing_to_stock += 1
                    return None
                self.to_stock_alias_hits += 1
            else:
                planned = exact

            accepted = self._legacy._quantity(source, *_ACCEPTED_ALIASES)
            # Official OpenAPI describes both fields in the same unit. A line
            # accepted above the planned/to-stock amount is a surplus, not a
            # shortage. Normalising the planned amount up to accepted makes
            # the R67 shortfall exactly zero without inventing a loss.
            if (
                planned is not None
                and accepted is not None
                and planned >= 0
                and accepted >= 0
                and accepted > planned
            ):
                self.overaccepted_normalized += 1
                return accepted
            return planned

        return self._legacy._quantity(source, *names)

    def diagnostics(self) -> dict[str, int]:
        return {
            "history_invoice_accepted_alias_hits": self.accepted_alias_hits,
            "history_invoice_to_stock_alias_hits": self.to_stock_alias_hits,
            "history_invoice_overaccepted_normalized": self.overaccepted_normalized,
            "history_invoice_missing_accepted_quantity": self.missing_accepted,
            "history_invoice_missing_to_stock_quantity": self.missing_to_stock,
        }


async def merge_invoice_shortfall_report(
    r67: Any,
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
    cabinet_client: Any | None = None,
) -> list[str]:
    compat = QuantityCompatLegacy(legacy)
    remaining = await r67.merge_invoice_shortfall_report(
        compat,
        identity,
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=successful_filters,
        total_filters=total_filters,
        unavailable_filters=unavailable_filters,
        cabinet_client=cabinet_client,
    )
    diagnostics = compat.diagnostics()
    scan_status.update(diagnostics)
    if int(scan_status.get("history_formula_version") or 0) == 9:
        scan_status["history_formula_version"] = 10
        scan_status["history_mapping_strategy"] = (
            "r68_invoice_shortfall_quantity_compat"
        )
    legacy.LOGGER.info(
        "R68 invoice quantity compatibility shop=%s accepted_alias=%s "
        "to_stock_alias=%s overaccepted=%s missing_accepted=%s "
        "missing_to_stock=%s history_error=%s authoritative=%s",
        int(shop_id),
        diagnostics["history_invoice_accepted_alias_hits"],
        diagnostics["history_invoice_to_stock_alias_hits"],
        diagnostics["history_invoice_overaccepted_normalized"],
        diagnostics["history_invoice_missing_accepted_quantity"],
        diagnostics["history_invoice_missing_to_stock_quantity"],
        str(scan_status.get("history_error") or "none"),
        bool(scan_status.get("history_authoritative")),
    )
    return remaining
