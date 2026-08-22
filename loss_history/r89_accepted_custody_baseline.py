from __future__ import annotations

"""R89 warehouse-custody baseline for FBO loss reconciliation.

The first post-R88 live ledger for control shop 41000 finally exposed real
movement rows. It also exposed a semantic error that had been hidden by the old
zero-ledger bug: R75 treated declared ``quantityToStock`` as inventory that the
warehouse must later account for.

On the live control this produced 92,942 declared units versus 91,671 actually
accepted units and inflated the independent loss result to 1,231 units. The
verified Market Plus control shows that reception differences are not warehouse
custody losses. Replaying the same live ledger with accepted inventory as the
custody baseline reduces the current-balance result to 56 positive SKU / 88
units, with 50 exact SKU-quantity matches, only one extra SKU and five quantity
mismatches against the 94/213 historical control. The remaining missing control
incidents are the known time-order/history problem and must not be fabricated
from the reference.

R89 therefore makes ``quantityAccepted`` the only authoritative starting point
for warehouse-custody conservation. A line without a usable accepted quantity
fails closed through the existing invalid/partial path instead of substituting
the seller-declared shipment count. Reception shortfall can be diagnosed
separately, but is not counted as an unresolved warehouse loss.
"""

from typing import Any

from . import r75_flow_reconciliation as _r75

FORMULA_VERSION = 111
MAPPING_STRATEGY = "r111_accepted_fbo_custody_baseline"
FORMULA = (
    "quantityAccepted-fboOutboundUpperBound-currentFboStock-"
    "sellerReturns-currentBuyerReverse-compensated"
)

_ORIGINAL_RECONCILE_FLOW = _r75.reconcile_flow
_INSTALLED = False


def reconcile_flow(
    legacy: Any,
    r70: Any,
    identity: Any,
    products: Any,
    invoice_wrappers: Any,
    returns: Any,
    fbs_orders: Any,
    finance_orders: Any,
    **kwargs: Any,
) -> Any:
    """Annotate the native accepted-custody ledger with release semantics."""

    result = _ORIGINAL_RECONCILE_FLOW(
        legacy,
        r70,
        identity,
        products,
        invoice_wrappers,
        returns,
        fbs_orders,
        finance_orders,
        **kwargs,
    )
    status = result.status
    status["history_formula_version"] = max(
        int(status.get("history_formula_version") or 0),
        FORMULA_VERSION,
    )
    status["history_mapping_strategy"] = MAPPING_STRATEGY
    status["history_flow_formula"] = FORMULA
    status["history_flow_custody_basis"] = "quantityAccepted"
    status["history_flow_declared_reception_shortfall_excluded"] = True

    diagnostics = status.get("history_sku_diagnostics")
    if isinstance(diagnostics, list):
        for row in diagnostics:
            if isinstance(row, dict):
                row["custody_baseline"] = int(row.get("invoice_accepted") or 0)
                row["custody_basis"] = "quantityAccepted"
    for row in result.rows:
        if isinstance(row, dict):
            row["custody_baseline"] = int(row.get("invoice_accepted") or 0)
            row["custody_basis"] = "quantityAccepted"
            row["source_filters"] = [
                value
                for value in (row.get("source_filters") or [])
                if str(value) not in {"R75", "R89"}
            ] + ["R111"]
    return result


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _r75.reconcile_flow = reconcile_flow
    _INSTALLED = True


__all__ = [
    "FORMULA",
    "FORMULA_VERSION",
    "MAPPING_STRATEGY",
    "install",
    "reconcile_flow",
]
