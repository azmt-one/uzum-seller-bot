from __future__ import annotations

"""R67 historical FBO loss reconciliation package."""

import importlib.util
import sys
from collections.abc import Callable, Iterable
from pathlib import Path
from typing import Any

from .r66_identity import install_identity
from .r66_reconcile import install_reconciler
from .r67_floor import stabilize_historical_losses

_LEGACY_NAME = "_sellerpro_loss_history_legacy_r66"
_LEGACY_PATH = Path(__file__).resolve().parents[1] / "loss_history.py"
_spec = importlib.util.spec_from_file_location(_LEGACY_NAME, _LEGACY_PATH)
if _spec is None or _spec.loader is None:  # pragma: no cover
    raise ImportError("Unable to load historical loss implementation")
_legacy = importlib.util.module_from_spec(_spec)
sys.modules[_LEGACY_NAME] = _legacy
_spec.loader.exec_module(_legacy)

_identity = install_identity(_legacy)
_reconcile = install_reconciler(_legacy, _identity)

for _name in dir(_legacy):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_legacy, _name)

reconcile_historical_fbo = _reconcile
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
clear_history_cache = _legacy.clear_history_cache
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
_legacy_merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback
_legacy_merge_historical_fbo_report = _legacy.merge_historical_fbo_report


async def merge_historical_fbo_fallback(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
    *,
    catalog_complete: bool = True,
    cabinet_client: Any | None = None,
) -> Any:
    """Run R66 reconciliation and then protect already observed R67 losses."""

    result = await _legacy_merge_historical_fbo_fallback(
        client,
        shop_id,
        products,
        scan_status,
        merged,
        row_key,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )
    stabilize_historical_losses(
        shop_id=int(shop_id),
        merged=merged,
        scan_status=scan_status,
        row_key=row_key,
    )
    return result


async def merge_historical_fbo_report(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Iterable[str],
    cabinet_client: Any | None = None,
) -> list[str]:
    """Run the production report and apply the durable unresolved-loss floor."""

    remaining = await _legacy_merge_historical_fbo_report(
        client,
        shop_id,
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=successful_filters,
        total_filters=total_filters,
        unavailable_filters=unavailable_filters,
        cabinet_client=cabinet_client,
    )
    stabilize_historical_losses(
        shop_id=int(shop_id),
        merged=merged,
        scan_status=scan_status,
        row_key=row_key,
    )
    return remaining


_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R67_LOADED: formula_version=9 "
    "historical_loss_floor=durable ordinary_stock_changes_cannot_reduce=True "
    "automatic_resolution=compensation_delta_only"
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
    "stabilize_historical_losses",
]
