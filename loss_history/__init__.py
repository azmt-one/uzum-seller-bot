from __future__ import annotations

"""R66 historical FBO loss reconciliation package."""

import importlib.util
import sys
from pathlib import Path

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
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback
merge_historical_fbo_report = _legacy.merge_historical_fbo_report

_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R66_LOADED: formula_version=8 "
    "inbound_unmatched=positive_lower_bound outbound_unmatched=fail_closed "
    "zero_requires_full_invoice_mapping=True"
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
