from __future__ import annotations

"""R93 client-truth guard: estimates stay diagnostic, never exact losses.

R92 proves that some invoice-only candidates are mathematical lower bounds.
That proof is useful to an administrator, but the rows still carry
``confirmed_loss=False`` and ``claim_eligible=False``.  A lower bound is not an
exact current loss total, so it must not enter Telegram alerts or seller files.
"""

import logging
from collections.abc import Mapping
from typing import Any

from . import r79_hybrid_invoice_source as _r79
from .r92_invoice_only_lower_bound import LOWER_BOUND_SOURCE

POLICY_VERSION = 93
PUBLIC_POLICY = "confirmed_exact_rows_only"
LOGGER = logging.getLogger("loss_history.r93")

_ORIGINAL_MERGE_FLOW: Any = None
_INSTALLED = False


def _positive_int(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError, OverflowError):
        return 0


def _source(row: Mapping[str, Any]) -> str:
    return str(row.get("missing_source") or row.get("data_source") or "")


def _row_is_confirmed(row: Mapping[str, Any]) -> bool:
    source = _source(row)
    if source in {"seller_openapi", "manager_cabinet", "mixed"}:
        return _positive_int(row.get("missing")) > 0
    if source == "historical_fbo_reconciliation":
        return bool(
            _positive_int(row.get("missing")) > 0
            and row.get("reconciliation_complete")
            and row.get("claim_eligible")
            and row.get("confirmed_loss") is not False
        )
    return False


async def merge_flow_report(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    r75: Any,
    legacy: Any,
    identity: Any,
    seller_client: Any,
    cabinet_client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[Any, Any],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
) -> list[str]:
    if not callable(_ORIGINAL_MERGE_FLOW):  # pragma: no cover
        raise RuntimeError("R93 is not installed")

    remaining = await _ORIGINAL_MERGE_FLOW(
        r67,
        r70,
        r71,
        r72,
        r75,
        legacy,
        identity,
        seller_client,
        cabinet_client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=successful_filters,
        total_filters=total_filters,
        unavailable_filters=unavailable_filters,
    )

    diagnostic_rows: list[dict[str, Any]] = []
    for key, raw in list(merged.items()):
        if not isinstance(raw, Mapping):
            continue
        if _source(raw) != LOWER_BOUND_SOURCE:
            continue
        diagnostic_rows.append(dict(raw))
        merged.pop(key, None)

    direct_lower_bound_units = 0
    for raw in merged.values():
        if not isinstance(raw, Mapping):
            continue
        direct_lower_bound_units += _positive_int(
            raw.get("historical_lower_bound_missing")
        )

    scan_status["history_public_result_policy"] = PUBLIC_POLICY
    scan_status["history_verified_lower_bound_public"] = False
    scan_status["history_verified_lower_bound_diagnostic"] = bool(
        diagnostic_rows or direct_lower_bound_units
    )
    scan_status["history_verified_lower_bound_diagnostic_rows_data"] = diagnostic_rows
    scan_status["history_verified_lower_bound_diagnostic_rows"] = len(diagnostic_rows)
    scan_status["history_verified_lower_bound_diagnostic_units"] = sum(
        _positive_int(row.get("missing")) for row in diagnostic_rows
    ) + direct_lower_bound_units

    confirmed_positive = any(
        isinstance(raw, Mapping) and _row_is_confirmed(raw)
        for raw in merged.values()
    )
    if confirmed_positive:
        scan_status["missing_data_available"] = True
        confirmed_sources = {
            _source(raw)
            for raw in merged.values()
            if isinstance(raw, Mapping) and _row_is_confirmed(raw)
        }
        scan_status["missing_source"] = (
            next(iter(confirmed_sources))
            if len(confirmed_sources) == 1
            else "mixed"
        )
    elif scan_status.get("history_zero_authoritative"):
        # A complete historical ledger is allowed to prove zero; a lower bound
        # never is.  Keep that distinction explicit for the empty-report path.
        scan_status["missing_data_available"] = True
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    else:
        scan_status["missing_data_available"] = False
        scan_status["missing_source"] = "unavailable"

    if diagnostic_rows:
        LOGGER.warning(
            "R93 withheld non-exact lower bounds shop=%s rows=%s units=%s "
            "public_policy=%s",
            int(shop_id),
            len(diagnostic_rows),
            sum(_positive_int(row.get("missing")) for row in diagnostic_rows),
            PUBLIC_POLICY,
        )
    return list(remaining)


def install() -> None:
    global _INSTALLED, _ORIGINAL_MERGE_FLOW
    if _INSTALLED:
        return
    _ORIGINAL_MERGE_FLOW = _r79.merge_flow_report
    _r79.merge_flow_report = merge_flow_report
    _INSTALLED = True
    LOGGER.info(
        "LOSS_RECONCILIATION_R93_LOADED: public_policy=%s "
        "lower_bounds_diagnostic_only=True",
        PUBLIC_POLICY,
    )


__all__ = [
    "POLICY_VERSION",
    "PUBLIC_POLICY",
    "install",
    "merge_flow_report",
]
