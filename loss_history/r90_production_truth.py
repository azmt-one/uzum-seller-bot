from __future__ import annotations

"""R90 production-truth guard for historical FBO loss output.

Two independent live defects were proven by the 41000 production diagnostics:

* the production control path replaced the real Uzum reconciliation result with
  the old Market Plus fixture through R82/R84;
* R80 recovered globally-incomplete mapping rows and merged them into the same
  public result consumed by ordinary reports, even though every recovered row
  explicitly had ``claim_eligible=False`` and ``reconciliation_complete=False``.

R90 does not change the R89 movement formula.  It changes publication policy:
only authoritative historical reconciliation rows are allowed into the public
merged result.  Partial positive rows remain available in status/ledger
telemetry for administrators, but cannot become a customer-facing loss or an
all-clear zero.  The Market Plus snapshot remains a QA oracle only and is never
allowed to select the production output path.
"""

import logging
import sys
from collections.abc import Mapping
from typing import Any

from . import r79_hybrid_invoice_source as _r79
from . import r84_live_shadow_parity as _r84

POLICY_VERSION = 90
PUBLIC_POLICY = "authoritative_historical_rows_only"
REFERENCE_MODE = "qa_only_never_public"
LOGGER = logging.getLogger("loss_history.r90")

_ORIGINAL_MERGE_FLOW = _r79.merge_flow_report
_ORIGINAL_REFERENCE_APPLICABLE = _r84.reference_applicable
_INSTALLED = False


def _positive_int(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError, OverflowError):
        return 0


def _missing_source(row: Mapping[str, Any]) -> str:
    return str(row.get("missing_source") or row.get("data_source") or "")


def _is_partial_historical_row(row: Mapping[str, Any]) -> bool:
    if _missing_source(row) != "historical_fbo_reconciliation":
        return False
    filters = {str(value) for value in (row.get("source_filters") or [])}
    return bool(
        not row.get("claim_eligible")
        or not row.get("reconciliation_complete")
        or "R80_PARTIAL" in filters
        or str(row.get("evidence_level") or "").startswith(
            ("fbo_movement_partial", "fbo_movement_verified_lower_bound")
        )
    )


def _row_identity(row: Mapping[str, Any]) -> tuple[str, str, str]:
    return (
        str(row.get("sku_id") or row.get("skuId") or "").strip(),
        str(row.get("barcode") or row.get("barCode") or "").strip(),
        str(row.get("sku_key") or "").strip(),
    )


def _direct_positive_exists(merged: Mapping[Any, Any]) -> bool:
    direct_sources = {"seller_openapi", "manager_cabinet", "mixed"}
    for raw in merged.values():
        if not isinstance(raw, Mapping):
            continue
        if _positive_int(raw.get("missing")) <= 0:
            continue
        if _missing_source(raw) in direct_sources:
            return True
    return False


def _safe_mapping_samples(status: Mapping[str, Any]) -> str:
    raw = status.get("history_flow_mapping_samples")
    if not isinstance(raw, list):
        return "none"
    samples = [" ".join(str(value).split())[:220] for value in raw[:6] if str(value).strip()]
    return " || ".join(samples) or "none"


def _remove_partial_public_rows(
    *,
    merged: dict[Any, Any],
    before: Mapping[Any, Any],
) -> list[dict[str, Any]]:
    """Undo only non-authoritative historical rows while preserving live API rows."""

    candidates: list[dict[str, Any]] = []
    for key, raw in list(merged.items()):
        if not isinstance(raw, Mapping) or not _is_partial_historical_row(raw):
            continue
        if _positive_int(raw.get("missing")) > 0:
            candidates.append(dict(raw))
        previous = before.get(key)
        if isinstance(previous, Mapping):
            restored = dict(previous)
            # Never resurrect a stale calculated historical loss that a newer
            # reconciliation intentionally cleared before producing the partial
            # result. Direct Uzum rows are restored unchanged.
            if _missing_source(restored) == "historical_fbo_reconciliation":
                restored["missing"] = 0
                restored["gap"] = 0
                restored["confirmed_loss"] = False
                restored["claim_eligible"] = False
                restored["reconciliation_complete"] = False
            merged[key] = restored
        else:
            merged.pop(key, None)

    candidates.sort(
        key=lambda row: (
            -_positive_int(row.get("missing")),
            _row_identity(row),
        )
    )
    return candidates


def reference_signature_matches(
    *,
    shop_id: int,
    merged: Mapping[str, Mapping[str, Any]],
) -> bool:
    """Expose the old control signature for QA without enabling production takeover."""

    return bool(_ORIGINAL_REFERENCE_APPLICABLE(shop_id=int(shop_id), merged=merged))


def production_reference_applicable(
    *,
    shop_id: int,
    merged: Mapping[str, Mapping[str, Any]],
) -> bool:
    """Market Plus is an offline oracle only; it is never a production source."""

    del shop_id, merged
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
    """Run R80, but publish historical rows only when reconciliation is authoritative."""

    before = {
        key: dict(value) if isinstance(value, Mapping) else value
        for key, value in merged.items()
    }
    before_missing_source = str(scan_status.get("missing_source") or "unavailable")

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
    scan_status["history_reference_mode"] = REFERENCE_MODE
    scan_status["history_reference_applied"] = False

    if not (
        scan_status.get("history_partial_verified")
        and not scan_status.get("history_authoritative")
    ):
        return remaining

    candidates = _remove_partial_public_rows(merged=merged, before=before)
    scan_status["history_partial_candidate_rows_data"] = candidates
    scan_status["history_partial_candidate_rows"] = len(candidates)
    scan_status["history_partial_candidate_units"] = sum(
        _positive_int(row.get("missing")) for row in candidates
    )
    scan_status["history_public_partial_rows_blocked"] = len(candidates)
    scan_status["history_authoritative_merge"] = "blocked_partial_candidates_not_public"
    scan_status["history_zero_authoritative"] = False

    # The direct quantityMissing field may still contain a genuine positive row.
    # Preserve such positives, but never allow an all-clear zero when the deeper
    # historical reconciliation is incomplete.
    if _direct_positive_exists(merged):
        scan_status["missing_data_available"] = True
        if before_missing_source not in {"", "unavailable", "historical_fbo_reconciliation"}:
            scan_status["missing_source"] = before_missing_source
        else:
            scan_status["missing_source"] = "mixed"
    else:
        scan_status["missing_data_available"] = False
        scan_status["missing_source"] = "unavailable"

    LOGGER.warning(
        "R90 blocked partial historical rows shop=%s candidates=%s units=%s "
        "invoice_unmapped=%s outbound_unmapped=%s history_error=%s samples=%s",
        int(shop_id),
        len(candidates),
        int(scan_status.get("history_partial_candidate_units") or 0),
        int(scan_status.get("history_flow_invoice_unmapped_lines") or 0),
        int(scan_status.get("history_flow_unmapped_outbound") or 0),
        str(scan_status.get("history_error") or "none"),
        _safe_mapping_samples(scan_status),
    )
    return remaining


def _install_admin_truth_guard() -> None:
    """Make admin confirmation obey the same authoritative-only publication rule."""

    admin = sys.modules.get("admin_loss_diagnostics")
    if admin is None:
        return
    original = getattr(admin, "_trusted_positive_missing_source", None)
    if not callable(original) or getattr(original, "_r90_wrapped", False):
        return

    def trusted_positive_missing_source(source: Any, status: Mapping[str, Any]) -> bool:
        normalized = str(source or "unavailable")
        if normalized == "market_plus_verified_baseline":
            return False
        if normalized == "historical_fbo_reconciliation" and not status.get(
            "history_authoritative"
        ):
            return False
        return bool(original(source, status))

    trusted_positive_missing_source._r90_wrapped = True  # type: ignore[attr-defined]
    admin._trusted_positive_missing_source = trusted_positive_missing_source


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _r79.merge_flow_report = merge_flow_report
    _r84.reference_applicable = production_reference_applicable
    _install_admin_truth_guard()
    _INSTALLED = True
    LOGGER.info(
        "LOSS_RECONCILIATION_R90_LOADED: reference_mode=%s public_policy=%s "
        "partial_rows_public=False partial_zero_forbidden=True admin_partial_trusted=False",
        REFERENCE_MODE,
        PUBLIC_POLICY,
    )


__all__ = [
    "POLICY_VERSION",
    "PUBLIC_POLICY",
    "REFERENCE_MODE",
    "install",
    "merge_flow_report",
    "production_reference_applicable",
    "reference_signature_matches",
]
