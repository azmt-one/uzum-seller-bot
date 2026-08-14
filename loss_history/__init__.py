from __future__ import annotations

"""R73 historical FBO loss reconciliation package."""

import importlib.util
import math
import sys
from pathlib import Path

from . import r67_invoice_shortfall as _r67_invoice_shortfall
from . import r69_full_invoice_source as _r69_full_invoice_source
from . import r70_loss_reconciliation as _r70_loss_reconciliation
from . import r70_quantity_precedence as _r70_quantity_precedence
from . import r71_invoice_products_source as _r71_invoice_products_source
from . import r72_invoice_detail_cache as _r72_invoice_detail_cache
from . import r73_invoice_quantity_recovery as _r73_invoice_quantity_recovery
from . import r73_runtime as _r73_runtime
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

# Keep documented invoice quantity fields ahead of generic aliases. This is an
# explicit compatibility boundary rather than a permissive parser: conflicts
# for the selected alias still fail closed.
_r70_loss_reconciliation._quantity_from_tree = (
    _r70_quantity_precedence.quantity_from_tree
)

# R73 preserves the ProductForInvoiceDto -> SkuForInvoiceDto relationship so
# missing optional historical SKU quantities can be recovered from exact
# parent totals instead of being dropped by flatten-first parsing.
_r73_runtime.install_detail_normalizer(
    _r71_invoice_products_source,
    _r73_invoice_quantity_recovery,
    _legacy,
)

# Preserve the R70 fail-closed contract for direct callers and regression
# coverage. Production R73 handles quantity-only dirtiness separately.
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

# R66 remains available for audit/backward compatibility. Fully connected
# shops use R73: Seller invoice headers + /invoice/products, R72 incremental
# detail cache, parent/child quantity recovery, and verified lower bounds when
# a small number of historical SKU quantity rows remain unreadable.
reconcile_historical_fbo = _reconcile_r66
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback


def clear_history_cache() -> None:
    """Clear report/snapshot caches while preserving completed invoice details."""

    _legacy.clear_history_cache()
    _r67_invoice_shortfall._CACHE.clear()
    _r67_invoice_shortfall._LOCKS.clear()
    _r69_full_invoice_source.clear_cache()
    _r70_loss_reconciliation.clear_cache()
    _r71_invoice_products_source.clear_cache()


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
    """Value invoice-shortfall loss rows at sale price net of Uzum commission."""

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
        if "INVOICE_SHORTFALL" not in filters:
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
    """Use R73 resilient Seller invoice-product reconciliation."""

    if cabinet_client is None:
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

    # Manager connection remains only the eligibility signal. Production loss
    # quantities come from Seller OpenAPI. R73 wraps R72/R71 with parent-child
    # quantity recovery and a verified-lower-bound fallback for quantity-only
    # dirty historical records.
    remaining = await _r73_runtime.merge_invoice_product_report(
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
    "LOSS_RECONCILIATION_R73_LOADED: formula_version=15 "
    "production_source=seller_openapi_invoice_headers_plus_products "
    "detail_endpoint=/v1/shop/{shop}/invoice/products "
    "detail_cache=incremental_per_accepted_invoice ttl=24h "
    "parent_child_quantity_recovery=True exact_residual_only=True "
    "dirty_quantity_rows=verified_lower_bound_not_global_zero "
    "invalid_quantity_samples=invoice+sku+reason "
    "manager_invoice_details=False pagination=probe_until_empty "
    "quantity_precedence=documented_then_aliases "
    "undated_full_rejects=fail_closed "
    "authoritative_merge=replace_nonofficial_not_max "
    "resort=forward_only_bounded_by_outstanding_rejects "
    "current_stock_cannot_erase_history=True "
    "compensation_pricing=sale_price_minus_commission r66_audit_preserved=True"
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
