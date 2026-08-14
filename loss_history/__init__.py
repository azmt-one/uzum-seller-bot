from __future__ import annotations

"""R67 historical FBO loss reconciliation package."""

import importlib.util
import sys
from pathlib import Path

from .r66_identity import install_identity
from .r66_reconcile import install_reconciler
from .r67_invoice_shortfall import (
    load_invoice_shortfall_losses,
    merge_invoice_shortfall_fallback,
    merge_invoice_shortfall_report,
    reconcile_invoice_shortfalls,
)

_LEGACY_NAME = "_sellerpro_loss_history_legacy_r66"
_LEGACY_PATH = Path(__file__).resolve().parents[1] / "loss_history.py"
_spec = importlib.util.spec_from_file_location(_LEGACY_NAME, _LEGACY_PATH)
if _spec is None or _spec.loader is None:  # pragma: no cover
    raise ImportError("Unable to load historical loss implementation")
_legacy = importlib.util.module_from_spec(_spec)
sys.modules[_LEGACY_NAME] = _legacy
_spec.loader.exec_module(_legacy)

_identity = install_identity(_legacy)
# Keep the R66 pure reconciler import-compatible for old diagnostics/tests, but
# the production report below no longer uses its lifetime aggregate-gap model.
_reconcile_r66 = install_reconciler(_legacy, _identity)

for _name in dir(_legacy):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_legacy, _name)

HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
clear_history_cache = _legacy.clear_history_cache


def reconcile_historical_fbo(
    products,
    invoices,
    returns=(),
    *,
    shop_id: int,
    language: str = "ru",
    fbs_orders=(),
    finance_orders=(),
    movement_complete: bool = True,
    catalog_complete: bool = True,
    status_seed=None,
    now=None,
):
    """R67 compatibility entry point; returns invoice-event shortages."""

    del returns, fbs_orders, finance_orders, now
    return reconcile_invoice_shortfalls(
        _legacy,
        _identity,
        products,
        invoices,
        shop_id=int(shop_id),
        language=language,
        movement_complete=movement_complete,
        catalog_complete=catalog_complete,
        status_seed=status_seed,
    )


async def load_historical_fbo_losses(
    client,
    shop_id: int,
    products,
    *,
    max_pages: int = _legacy.HISTORY_MAX_PAGES,
    catalog_complete: bool = True,
    cabinet_client=None,
):
    return await load_invoice_shortfall_losses(
        _legacy,
        _identity,
        client,
        int(shop_id),
        products,
        max_pages=max_pages,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )


async def merge_historical_fbo_fallback(
    client,
    shop_id: int,
    products,
    scan_status,
    merged,
    row_key,
    *,
    catalog_complete: bool = True,
    cabinet_client=None,
):
    return await merge_invoice_shortfall_fallback(
        _legacy,
        _identity,
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )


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
    return await merge_invoice_shortfall_report(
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
        cabinet_client=cabinet_client,
    )


_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R67_LOADED: formula_version=9 "
    "source=fbo_invoice_shortfalls resort_window_days=60 "
    "current_stock_cannot_erase_history=True"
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
