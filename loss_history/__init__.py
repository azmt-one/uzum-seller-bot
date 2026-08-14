from __future__ import annotations

"""R75 FBO movement-conservation loss reconciliation package."""

import importlib.util
import math
import sys
from pathlib import Path
from types import SimpleNamespace

from . import r67_invoice_shortfall as _r67_invoice_shortfall
from . import r69_full_invoice_source as _r69_full_invoice_source
from . import r70_loss_reconciliation as _r70_loss_reconciliation
from . import r70_quantity_precedence as _r70_quantity_precedence
from . import r71_invoice_products_source as _r71_invoice_products_source
from . import r72_invoice_detail_cache as _r72_invoice_detail_cache
from . import r73_invoice_quantity_recovery as _r73_invoice_quantity_recovery
from . import r73_runtime as _r73_runtime
from . import r75_finance_reverse as _r75_finance_reverse
from . import r75_flow_reconciliation as _r75_flow_reconciliation
from .r66_identity import install_identity
from .r66_reconcile import install_reconciler

_LEGACY_NAME = "_sellerpro_loss_history_legacy_r66"
_LEGACY_PATH = Path(__file__).resolve().parents[1] / "loss_history.py"
_spec = importlib.util.spec_from_file_location(_LEGACY_NAME, _LEGACY_PATH)
if _spec is None or _spec.loader is None:  # pragma: no cover
    raise ImportError("Unable to load historical loss implementation")
_legacy = importlib.util.module_from_spec(_spec)
sys.modules[_LEGACY_NAME] = _legacy
_spec.loader.exec_module(_legacy)

_identity = install_identity(_legacy)
_reconcile_r66 = install_reconciler(_legacy, _identity)

# Documented quantity fields take precedence over generic aliases.
_r70_loss_reconciliation._quantity_from_tree = (
    _r70_quantity_precedence.quantity_from_tree
)

# Keep the parent/child DTO normalizer because R75 reuses R71 only as a source
# loader. R73's incident-summing reconciler is no longer the production loss
# quantity model.
_r73_runtime.install_detail_normalizer(
    _r71_invoice_products_source,
    _r73_invoice_quantity_recovery,
    _legacy,
)

# Finance exposes cancellation and return counts separately. R75 sums the two
# reverse paths, capped by the order-line amount, instead of silently dropping
# cancellations or taking only the larger counter.
_r75_flow_reconciliation._finance_reverse_units = (
    _r75_finance_reverse.finance_reverse_units
)

# R71 already filters the invoice snapshot to ACCEPTED headers. The first R75
# draft defensively revalidated that header through r70._status, whose helper
# expects the old r67 module. Isolate R75's pure conservation core from that
# obsolete revalidation without changing r70/r71 behaviour for legacy tests.
_r75_original_reconcile_flow = _r75_flow_reconciliation.reconcile_flow


def _r75_reconcile_accepted_snapshot(
    legacy,
    r70,
    identity,
    products,
    invoice_wrappers,
    returns,
    fbs_orders,
    finance_orders,
    **kwargs,
):
    quantity_view = SimpleNamespace(
        _quantity_from_tree=r70._quantity_from_tree,
        _TO_STOCK_KEYS=r70._TO_STOCK_KEYS,
        _ACCEPTED_KEYS=r70._ACCEPTED_KEYS,
    )
    return _r75_original_reconcile_flow(
        legacy,
        quantity_view,
        identity,
        products,
        invoice_wrappers,
        returns,
        fbs_orders,
        finance_orders,
        **kwargs,
    )


_r75_flow_reconciliation.reconcile_flow = _r75_reconcile_accepted_snapshot

# Preserve the R70 fail-closed contract for direct callers/regression tests.
_r70_original_load_full_invoice_losses = (
    _r70_loss_reconciliation.load_full_invoice_losses
)


async def _r70_guarded_load_full_invoice_losses(*args, **kwargs):
    result = await _r70_original_load_full_invoice_losses(*args, **kwargs)
    undated_reject_units = int(
        result.status.get("history_invoice_undated_reject_units") or 0
    )
    if undated_reject_units > 0:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_full_reject_date_missing",
            history_candidate_rows=0,
            history_candidate_units=0,
        )
    return result


_r70_loss_reconciliation.load_full_invoice_losses = (
    _r70_guarded_load_full_invoice_losses
)

for _name in dir(_legacy):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_legacy, _name)

# R66 remains available only for audit/backward compatibility. Production
# connected shops use R75 and the official Seller OpenAPI movement sources.
reconcile_historical_fbo = _reconcile_r66
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback


def clear_history_cache() -> None:
    """Clear report snapshots while preserving immutable invoice-detail cache."""

    _legacy.clear_history_cache()
    _r67_invoice_shortfall._CACHE.clear()
    _r67_invoice_shortfall._LOCKS.clear()
    _r69_full_invoice_source.clear_cache()
    _r70_loss_reconciliation.clear_cache()
    _r71_invoice_products_source.clear_cache()
    _r75_flow_reconciliation.clear_cache()


def _number(value, default: float = 0.0) -> float:
    try:
        result = float(
            str(value if value is not None else default)
            .strip()
            .replace(" ", "")
            .replace(",", ".")
        )
    except (TypeError, ValueError, OverflowError):
        return float(default)
    return result if math.isfinite(result) else float(default)


def _apply_compensation_pricing(merged) -> dict[str, int]:
    """Value R75 loss rows at current sale price net of Uzum commission."""

    priced = 0
    missing_commission = 0
    missing_price = 0
    accepted_sources = {
        "historical_fbo_reconciliation",
        "historical_fbo_verified_lower_bound",
    }
    for row in merged.values():
        if not isinstance(row, dict):
            continue
        if str(row.get("missing_source") or "") not in accepted_sources:
            continue
        filters = {str(value) for value in (row.get("source_filters") or [])}
        if not ({"FBO_FLOW", "INVOICE_SHORTFALL"} & filters):
            continue
        gross = max(0.0, _number(row.get("price")))
        if gross <= 0:
            missing_price += 1
            continue
        raw_commission = row.get("commission")
        if raw_commission in (None, "", "—"):
            missing_commission += 1
            row["sale_price"] = gross
            row["compensation_per_unit"] = gross
            continue
        commission = max(0.0, _number(raw_commission))
        rate = commission if 0 < commission <= 1 else commission / 100.0
        rate = min(1.0, max(0.0, rate))
        net = round(gross * (1.0 - rate), 2)
        row["sale_price"] = gross
        row["compensation_per_unit"] = net
        row["price"] = net
        priced += 1
    return {
        "history_compensation_priced_rows": priced,
        "history_compensation_missing_commission_rows": missing_commission,
        "history_compensation_missing_price_rows": missing_price,
    }


def _supports_r75_client(client) -> bool:
    """Return True only for the real Seller OpenAPI transport contract.

    Several regression suites intentionally use lightweight historical adapters
    that happen to expose similarly named methods. Production R75 is pinned to
    the actual Uzum transport shape as well as the complete movement API, so
    tests cannot accidentally masquerade as a live Seller client and live API
    failures can never silently downgrade the quantity model.
    """

    required = (
        "get_seller_invoices",
        "get_fbo_invoice_products",
        "get_seller_returns",
        "get_return",
        "get_fbs_orders",
        "get_finance_orders",
    )
    return bool(
        all(callable(getattr(client, name, None)) for name in required)
        and str(getattr(client, "base_url", "")).startswith(("http://", "https://"))
        and isinstance(getattr(client, "headers", None), dict)
        and callable(getattr(client, "_request", None))
    )


def _supports_legacy_full_adapter(client) -> bool:
    """Recognize the old complete in-memory movement adapter used by QA."""

    auxiliary = (
        "get_seller_returns",
        "get_return",
        "get_fbs_orders",
        "get_finance_orders",
    )
    return all(callable(getattr(client, name, None)) for name in auxiliary)


async def merge_historical_fbo_report(
    client,
    shop_id: int,
    products,
    scan_status,
    merged,
    row_key,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters,
    cabinet_client=None,
):
    """Use R75 official Seller OpenAPI movement-conservation reconciliation."""

    if not _supports_r75_client(client):
        # Legacy test adapters are isolated from the production route. An
        # adapter with the old complete movement contract exercises R65/R66;
        # invoice-only adapters continue exercising R71-R73. The real
        # UzumClient always matches _supports_r75_client and cannot downgrade.
        if _supports_legacy_full_adapter(client):
            return await _legacy.merge_historical_fbo_report(
                client,
                int(shop_id),
                products,
                scan_status,
                merged,
                row_key,
                successful_filters=successful_filters,
                total_filters=total_filters,
                unavailable_filters=unavailable_filters,
                cabinet_client=None,
            )
        return await _r73_runtime.merge_invoice_product_report(
            _r67_invoice_shortfall,
            _r70_loss_reconciliation,
            _r71_invoice_products_source,
            _r72_invoice_detail_cache,
            _legacy,
            _identity,
            client,
            int(shop_id),
            products,
            scan_status,
            merged,
            row_key,
            successful_filters=successful_filters,
            total_filters=total_filters,
            unavailable_filters=unavailable_filters,
        )

    # R75 deliberately does not require the manager session. The manager
    # connection can still power slots/reviews elsewhere, but lost-goods
    # quantities must be reproducible from the official Seller API alone.
    remaining = await _r75_flow_reconciliation.merge_flow_report(
        _r67_invoice_shortfall,
        _r70_loss_reconciliation,
        _r71_invoice_products_source,
        _r72_invoice_detail_cache,
        _legacy,
        _identity,
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=successful_filters,
        total_filters=total_filters,
        unavailable_filters=unavailable_filters,
    )
    if scan_status.get("history_available"):
        pricing = _apply_compensation_pricing(merged)
        scan_status.update(pricing)
        scan_status["history_compensation_pricing"] = "sale_price_minus_commission"
        scan_status["history_compensation_pricing_complete"] = bool(
            pricing["history_compensation_missing_commission_rows"] == 0
            and pricing["history_compensation_missing_price_rows"] == 0
        )
    return remaining


_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R75_LOADED: formula_version=16 "
    "production_source=fbo_movement_conservation "
    "shipment_baseline=max(quantityToStock,quantityAccepted) "
    "sales=quantitySold-minus-completed-FBS-DBS "
    "physical_stock=active+additional+photo+archive+defected+pending "
    "buyer_reverse=current-finance-cancelled-plus-returns-capped-by-order-amount "
    "seller_returns=packed-or-completed-return-invoices "
    "same_sku_resort_matching=False manager_required=False "
    "current_replenishment_cannot_erase_loss=True "
    "compensation_pricing=sale_price_minus_commission "
    "detail_cache=incremental_per_invoice r66_audit_preserved=True"
)

__all__ = [
    "HistoricalLossResult",
    "FBS_STATUSES",
    "HISTORY_FBS_PAGE_SIZE",
    "HISTORY_FINANCE_PAGE_SIZE",
    "HISTORY_INVOICE_PAGE_SIZE",
    "clear_history_cache",
    "load_historical_fbo_losses",
    "merge_historical_fbo_fallback",
    "merge_historical_fbo_report",
    "reconcile_historical_fbo",
]
