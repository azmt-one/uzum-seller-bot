from __future__ import annotations

"""R97 shadow bridge from the live R89 ledger into the strict loss registry.

The bridge runs after the production R75/R89 reconciliation and records only
additional diagnostics in ``result.status``.  It never edits ``result.rows``,
never changes historical authority flags and never sends/persists client loss
notifications.  This lets us prove the new evidence contract against real Uzum
responses before making it a publication source.
"""

import logging
from collections.abc import Mapping
from typing import Any

from app.loss_evidence_adapter import adapt_r75_history
from app.loss_source_profile import profile_loss_sources
from . import r75_flow_reconciliation as _r75
from .r100_conservative_dbs_independent import install_conservative_dbs_independent

POLICY_VERSION = 97
MODE = "shadow_only_no_publication"
LOGGER = logging.getLogger("loss_history.r97")

_ORIGINAL_RECONCILE_FLOW: Any = None
_INSTALLED = False


def _status_seed(kwargs: Mapping[str, Any]) -> Mapping[str, Any]:
    raw = kwargs.get("status_seed")
    return raw if isinstance(raw, Mapping) else {}


def _source_errors(status: Mapping[str, Any]) -> dict[str, str]:
    errors: dict[str, str] = {}
    history_error = str(status.get("history_error") or "").strip()
    if history_error:
        errors["history"] = history_error
    source_error = str(status.get("history_source_error") or "").strip()
    if source_error:
        errors["source"] = source_error
    return errors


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
    """Run production unchanged, then audit the exact-registry prerequisites."""

    if not callable(_ORIGINAL_RECONCILE_FLOW):  # pragma: no cover
        raise RuntimeError("R97 registry shadow is not installed")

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
    status["history_r97_registry_mode"] = MODE
    status["history_r97_registry_policy_version"] = POLICY_VERSION
    status["history_r97_registry_publication_enabled"] = False

    try:
        seed = _status_seed(kwargs)
        movement_complete = bool(kwargs.get("movement_complete", True))
        catalog_complete = bool(kwargs.get("catalog_complete", True))
        auxiliary_complete = bool(
            movement_complete and not seed.get("history_aux_truncated")
        )
        # R79 only calls the reconciler after a usable invoice snapshot has
        # been built. If global movement completeness is false, fail both
        # invoice/auxiliary completeness closed rather than guessing which page
        # was missing.
        invoice_complete = bool(movement_complete)

        errors = _source_errors(status)
        if not seed.get("history_aux_truncated") and (not movement_complete or not catalog_complete):
            errors["coverage"] = "PAGE_COMPLETION_UNKNOWN"
        adapted = adapt_r75_history(
            legacy=legacy,
            r70=r70,
            r75=_r75,
            shop_id=int(kwargs.get("shop_id") or 0),
            products=products,
            invoice_wrappers=invoice_wrappers,
            returns=returns,
            fbs_orders=fbs_orders,
            finance_orders=finance_orders,
            invoice_complete=invoice_complete,
            auxiliary_complete=auxiliary_complete,
            catalog_complete=catalog_complete,
            language=str(kwargs.get("language") or "ru"),
            source_errors=errors,
        )
        registry = adapted.reconcile()
        complete, complete_reason = adapted.source_completeness.check()
        source_profile = profile_loss_sources(
            finance_orders=(row for row in finance_orders if isinstance(row, Mapping)),
            returns=(row for row in returns if isinstance(row, Mapping)),
            fbs_orders=(row for row in fbs_orders if isinstance(row, Mapping)),
            invoice_wrappers=(
                row for row in invoice_wrappers if isinstance(row, Mapping)
            ),
        )
        status.update(
            history_r97_registry_shadow_ok=True,
            history_r97_registry_scan_state=registry.scan_state.value,
            history_r97_registry_reason=registry.reason,
            history_r97_registry_exact_ready=bool(complete),
            history_r97_registry_block_reason=str(complete_reason or ""),
            history_r97_registry_events=len(adapted.events),
            history_r97_registry_known_skus=len(adapted.known_skus),
            history_r97_registry_confirmed_skus=len(registry.confirmed_losses),
            history_r97_registry_confirmed_units=int(registry.confirmed_units),
            history_r97_registry_source_status=dict(
                adapted.source_completeness.sources
            ),
            history_r97_registry_source_errors=dict(
                adapted.source_completeness.errors
            ),
            history_r97_registry_identity_complete=bool(
                adapted.source_completeness.identity_complete
            ),
            history_r97_registry_parser_complete=bool(
                adapted.source_completeness.parser_complete
            ),
            history_r97_registry_pagination_complete=bool(
                adapted.source_completeness.pagination_complete
            ),
            history_r97_registry_adapter_diagnostics=dict(adapted.diagnostics),
            history_r97_source_profile=source_profile,
        )
        LOGGER.info(
            "LOSS_R97_SHADOW shop=%s state=%s events=%s skus=%s exact_ready=%s "
            "block=%s production_rows=%s finance_rows=%s return_rows=%s",
            int(kwargs.get("shop_id") or 0),
            registry.scan_state.value,
            len(adapted.events),
            len(adapted.known_skus),
            bool(complete),
            complete_reason or "none",
            len(result.rows),
            int(source_profile.get("finance", {}).get("rows", 0)),
            int(source_profile.get("returns", {}).get("rows", 0)),
        )
    except Exception as error:  # noqa: BLE001 - shadow must never break production
        status.update(
            history_r97_registry_shadow_ok=False,
            history_r97_registry_scan_state="DATA_INCOMPLETE",
            history_r97_registry_exact_ready=False,
            history_r97_registry_block_reason=f"SHADOW_ERROR:{type(error).__name__}",
        )
        LOGGER.exception(
            "LOSS_R97_SHADOW_FAILED shop=%s error_type=%s",
            int(kwargs.get("shop_id") or 0),
            type(error).__name__,
        )
    return result


def install_registry_shadow() -> None:
    global _INSTALLED, _ORIGINAL_RECONCILE_FLOW
    # R100 is strict FBO-only for manager loss discovery: FBS/DBS bulk scans
    # and FBS/DBS single-order resolution are disabled. Aggregate quantitySold
    # is left untouched only as a conservative outbound upper bound, so it can
    # hide a loss but cannot create a false positive. Exact zero stays blocked.
    install_conservative_dbs_independent()
    if _INSTALLED:
        return
    _ORIGINAL_RECONCILE_FLOW = _r75.reconcile_flow
    _r75.reconcile_flow = reconcile_flow
    _INSTALLED = True
    LOGGER.info(
        "LOSS_RECONCILIATION_R97_SHADOW_LOADED: mode=%s public=False",
        MODE,
    )


__all__ = [
    "MODE",
    "POLICY_VERSION",
    "install_registry_shadow",
    "reconcile_flow",
]
