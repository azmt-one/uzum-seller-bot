from __future__ import annotations

"""R92 monotone lower-bound publication for invoice-only uncertainty.

R90 correctly stopped globally incomplete historical reconciliations from being
published as exact losses. Live diagnostics then showed a narrower case on
shops such as 58524 and 82983: the only unresolved movements are accepted FBO
invoice rows, while every subtractive outbound movement (seller returns,
FBS/DBS and buyer reverse movements) is fully mapped.

With the R89 custody formula, every unresolved invoice-side quantity is an
additive, non-negative ``quantityAccepted`` term. Omitting such a term can only
leave an existing positive gap unchanged or make the true gap larger; it cannot
make an already calculated positive gap disappear. Therefore mapped positive
rows are mathematically verified *lower bounds* whenever all uncertainty is on
the invoice/additive side.

The same argument is NOT valid when an outbound movement is unmapped or
ambiguous: returns, FBS/DBS and buyer reverse movements are subtractive terms
and could reduce or eliminate a candidate. Those scopes remain blocked exactly
as in R90. Zero is never authoritative in lower-bound mode.

R92 changes publication policy only. It does not change quantities, mapping,
R89 custody semantics, R91 evidence, or the authoritative-zero contract.
"""

import logging
import sys
from collections.abc import Mapping
from typing import Any

from . import r79_hybrid_invoice_source as _r79

POLICY_VERSION = 92
LOWER_BOUND_SOURCE = "historical_fbo_verified_lower_bound"
PUBLIC_POLICY = "authoritative_or_safe_invoice_lower_bound"
LOGGER = logging.getLogger("loss_history.r92")

_ORIGINAL_MERGE_FLOW: Any = None
_INSTALLED = False

_DIRECT_SOURCES = {"seller_openapi", "manager_cabinet", "mixed"}


def _positive_int(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError, OverflowError):
        return 0


def _candidate_rows(status: Mapping[str, Any]) -> list[dict[str, Any]]:
    raw = status.get("history_partial_candidate_rows_data")
    if not isinstance(raw, list):
        return []
    rows: list[dict[str, Any]] = []
    for value in raw:
        if not isinstance(value, Mapping):
            continue
        row = dict(value)
        if _positive_int(row.get("missing")) > 0:
            rows.append(row)
    return rows


def invoice_only_lower_bound_safe(status: Mapping[str, Any]) -> bool:
    """True when every unresolved term is additive to the R89 custody baseline."""

    invoice_unmapped = _positive_int(status.get("history_flow_invoice_unmapped_lines"))
    invoice_ambiguous = _positive_int(status.get("history_flow_invoice_ambiguous_lines"))
    invoice_invalid = _positive_int(status.get("history_flow_invoice_invalid_lines"))
    invoice_fallback = _positive_int(
        status.get("history_flow_invoice_quantity_fallback_lines")
    )
    outbound_unmapped = _positive_int(status.get("history_flow_unmapped_outbound"))
    outbound_ambiguous = _positive_int(status.get("history_flow_ambiguous_outbound"))
    invoice_uncertainty = (
        invoice_unmapped + invoice_ambiguous + invoice_invalid + invoice_fallback
    )

    return bool(
        status.get("history_partial_verified")
        and not status.get("history_authoritative")
        and status.get("history_sources_loaded")
        and status.get("history_catalog_complete")
        and invoice_uncertainty > 0
        and outbound_unmapped == 0
        and outbound_ambiguous == 0
        and _positive_int(status.get("history_flow_incomplete_skus")) == 0
        and bool(_candidate_rows(status))
    )


def _publish_row(
    *,
    row: Mapping[str, Any],
    merged: dict[Any, Any],
    row_key: Any,
) -> bool:
    candidate = dict(row)
    candidate["missing_source"] = LOWER_BOUND_SOURCE
    candidate["data_source"] = LOWER_BOUND_SOURCE
    candidate["claim_eligible"] = False
    candidate["reconciliation_complete"] = False
    candidate["confirmed_loss"] = False
    candidate["evidence_level"] = "fbo_movement_verified_lower_bound_invoice_only"
    candidate["verified_lower_bound"] = True
    candidate["lower_bound_reason"] = "invoice_only_additive_uncertainty"
    filters = [str(value) for value in (candidate.get("source_filters") or [])]
    if "R92_LOWER_BOUND" not in filters:
        filters.append("R92_LOWER_BOUND")
    candidate["source_filters"] = filters

    key = row_key(candidate)
    current = merged.get(key)
    if isinstance(current, Mapping):
        current_source = str(
            current.get("missing_source") or current.get("data_source") or ""
        )
        if current_source in _DIRECT_SOURCES and _positive_int(current.get("missing")) > 0:
            # A direct positive Uzum quantity remains the primary public source.
            if isinstance(current, dict):
                current["historical_lower_bound_missing"] = max(
                    _positive_int(current.get("historical_lower_bound_missing")),
                    _positive_int(candidate.get("missing")),
                )
                current["historical_lower_bound_safe"] = True
            return False

        preserved_defected = _positive_int(current.get("defected"))
        preserved_defected_source = current.get("defected_source")
        if isinstance(current, dict):
            current.update(candidate)
            if preserved_defected > _positive_int(current.get("defected")):
                current["defected"] = preserved_defected
                current["defected_source"] = preserved_defected_source
            return True

    merged[key] = candidate
    return True


def _direct_positive_exists(merged: Mapping[Any, Any]) -> bool:
    for raw in merged.values():
        if not isinstance(raw, Mapping):
            continue
        source = str(raw.get("missing_source") or raw.get("data_source") or "")
        if source in _DIRECT_SOURCES and _positive_int(raw.get("missing")) > 0:
            return True
    return False


def _install_admin_lower_bound_guard() -> None:
    """Let admin diagnostics trust the positive minimum, never its zero."""

    admin = sys.modules.get("admin_loss_diagnostics")
    if admin is None:
        return

    original_trust = getattr(admin, "_trusted_positive_missing_source", None)
    if callable(original_trust) and not getattr(original_trust, "_r92_wrapped", False):
        def trusted_positive_missing_source(source: Any, status: Mapping[str, Any]) -> bool:
            if str(source or "") == LOWER_BOUND_SOURCE:
                return bool(
                    status.get("history_verified_lower_bound_public")
                    and status.get("history_partial_verified")
                    and not status.get("history_authoritative")
                    and not status.get("history_zero_authoritative")
                    and invoice_only_lower_bound_safe(status)
                )
            return bool(original_trust(source, status))

        trusted_positive_missing_source._r92_wrapped = True  # type: ignore[attr-defined]
        admin._trusted_positive_missing_source = trusted_positive_missing_source

    original_verdict = getattr(admin, "loss_diagnostic_verdict", None)
    if callable(original_verdict) and not getattr(original_verdict, "_r92_wrapped", False):
        def loss_diagnostic_verdict(
            *,
            lost_skus: int,
            status: Mapping[str, Any],
            unavailable_filters: Any,
        ):
            if int(lost_skus) > 0 and status.get("history_verified_lower_bound_public"):
                return (
                    "warning",
                    "Найден подтверждённый минимум потерь; точное количество может быть выше",
                )
            return original_verdict(
                lost_skus=lost_skus,
                status=status,
                unavailable_filters=unavailable_filters,
            )

        loss_diagnostic_verdict._r92_wrapped = True  # type: ignore[attr-defined]
        admin.loss_diagnostic_verdict = loss_diagnostic_verdict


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
    """Run R90, then restore only mathematically monotone positive lower bounds."""

    if not callable(_ORIGINAL_MERGE_FLOW):  # pragma: no cover - install contract
        raise RuntimeError("R92 is not installed")

    # Admin diagnostics may be imported after loss_history during startup. Patch
    # its trust/verdict boundary lazily as well as during install.
    _install_admin_lower_bound_guard()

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

    scan_status["history_public_result_policy"] = PUBLIC_POLICY
    if not invoice_only_lower_bound_safe(scan_status):
        return remaining

    candidates = _candidate_rows(scan_status)
    published = 0
    published_units = 0
    for row in candidates:
        if _publish_row(row=row, merged=merged, row_key=row_key):
            published += 1
            published_units += _positive_int(row.get("missing"))

    if not candidates:
        return remaining

    scan_status["history_available"] = True
    scan_status["history_zero_authoritative"] = False
    scan_status["history_verified_lower_bound_public"] = True
    scan_status["history_verified_lower_bound_reason"] = "invoice_only_additive_uncertainty"
    scan_status["history_verified_lower_bound_rows"] = len(candidates)
    scan_status["history_verified_lower_bound_units"] = sum(
        _positive_int(row.get("missing")) for row in candidates
    )
    scan_status["history_verified_lower_bound_rows_inserted"] = int(published)
    scan_status["history_verified_lower_bound_units_inserted"] = int(published_units)
    scan_status["history_authoritative_merge"] = "verified_lower_bound_invoice_only"
    scan_status["history_public_partial_rows_blocked"] = 0
    scan_status["missing_data_available"] = True
    scan_status["missing_source"] = (
        "mixed" if _direct_positive_exists(merged) else LOWER_BOUND_SOURCE
    )

    LOGGER.warning(
        "R92 published safe invoice-only lower bound shop=%s rows=%s units=%s "
        "invoice_unmapped=%s invoice_ambiguous=%s invoice_invalid=%s "
        "invoice_fallback=%s outbound_unmapped=0 outbound_ambiguous=0 "
        "zero_authoritative=False",
        int(shop_id),
        len(candidates),
        int(scan_status.get("history_verified_lower_bound_units") or 0),
        int(scan_status.get("history_flow_invoice_unmapped_lines") or 0),
        int(scan_status.get("history_flow_invoice_ambiguous_lines") or 0),
        int(scan_status.get("history_flow_invoice_invalid_lines") or 0),
        int(scan_status.get("history_flow_invoice_quantity_fallback_lines") or 0),
    )
    return remaining


def install() -> None:
    global _INSTALLED, _ORIGINAL_MERGE_FLOW
    if _INSTALLED:
        return
    _ORIGINAL_MERGE_FLOW = _r79.merge_flow_report
    _r79.merge_flow_report = merge_flow_report
    _install_admin_lower_bound_guard()
    _INSTALLED = True
    LOGGER.info(
        "LOSS_RECONCILIATION_R92_LOADED: policy=%s "
        "invoice_only_lower_bound_public=True outbound_gap_public=False "
        "lower_bound_zero_forbidden=True",
        PUBLIC_POLICY,
    )


__all__ = [
    "LOWER_BOUND_SOURCE",
    "POLICY_VERSION",
    "PUBLIC_POLICY",
    "install",
    "invoice_only_lower_bound_safe",
    "merge_flow_report",
]
