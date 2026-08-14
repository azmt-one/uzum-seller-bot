from __future__ import annotations

"""R69 historical FBO loss reconciliation package."""

import importlib.util
import math
import sys
from pathlib import Path

from . import r67_invoice_shortfall as _r67_invoice_shortfall
from . import r68_invoice_quantities as _r68_invoice_quantities
from . import r69_full_invoice_source as _r69_full_invoice_source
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

for _name in dir(_legacy):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_legacy, _name)

# Keep the R66 pure reconciler/loader available for the existing audit suite.
# For fully connected shops production now reads the complete shop-scoped
# Seller OpenAPI invoice DTO directly. Manager invoice-product details are not
# used as quantity evidence because their response schema differs from the
# Seller invoice DTO used by the historical shortfall model.
reconcile_historical_fbo = _reconcile_r66
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback


def clear_history_cache() -> None:
    """Clear legacy and all invoice-event history caches."""

    _legacy.clear_history_cache()
    _r67_invoice_shortfall._CACHE.clear()
    _r67_invoice_shortfall._LOCKS.clear()
    _r69_full_invoice_source.clear_cache()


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


def _apply_compensation_pricing(merged) -> None:
    """Use the net seller value for invoice-shortfall loss valuation."""

    for row in merged.values():
        if not isinstance(row, dict):
            continue
        if str(row.get("missing_source") or "") != "historical_fbo_reconciliation":
            continue
        filters = {str(value) for value in (row.get("source_filters") or [])}
        if "INVOICE_SHORTFALL" not in filters:
            continue
        gross = max(0.0, _number(row.get("price")))
        commission = max(0.0, _number(row.get("commission")))
        if gross <= 0:
            continue
        rate = commission if 0 < commission <= 1 else commission / 100.0
        rate = min(1.0, max(0.0, rate))
        net = round(gross * (1.0 - rate), 2)
        row["sale_price"] = gross
        row["compensation_per_unit"] = net
        row["price"] = net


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
    """Use full Seller OpenAPI invoice DTOs for fully connected shops."""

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

    remaining = await _r69_full_invoice_source.merge_full_invoice_report(
        _r67_invoice_shortfall,
        _r68_invoice_quantities,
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
    if scan_status.get("history_authoritative"):
        _apply_compensation_pricing(merged)
        scan_status["history_compensation_pricing"] = "sale_price_minus_commission"
    return remaining


_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R69_LOADED: formula_version=11 "
    "production_source=seller_openapi_shop_invoice_full_dto "
    "manager_invoice_details=False page_size=50 manager_required_for_rollout=True "
    "resort_window_days=60 current_stock_cannot_erase_history=True "
    "compensation_pricing=sale_price_minus_commission "
    "force_refresh_clears_invoice_cache=True r66_audit_preserved=True"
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
