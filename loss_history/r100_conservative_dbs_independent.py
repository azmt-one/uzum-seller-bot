from __future__ import annotations

"""R100 strict FBO-only manager loss scope.

Warehouse loss is an FBO custody problem. FBS and DBS are outside Uzum FBO
warehouse custody and therefore must not be queried or used as loss evidence.

R100 removes both FBS and DBS from manager-loss bulk order scans and bypasses
R98 single-order FBS/DBS resolution entirely. Known FBS/DBS finance rows are
also excluded before the movement ledger is built.

The product-level ``quantitySold`` counter is aggregate in the current manager
product payload. Without querying non-FBO orders, R100 cannot split that counter
exactly. It deliberately leaves the aggregate sold counter untouched. This is
conservative for loss discovery: non-FBO sales can only increase accounted
outbound units and therefore reduce the calculated missing amount; they cannot
manufacture a positive FBO loss. Any positive row is consequently a lower bound
and an empty result is never authoritative under this policy.

Finance reverse rows with an explicit FBS/DBS scheme are ignored. Rows with an
explicit FBO scheme are retained. Rows without a scheme are retained only as a
conservative safety subtraction: this may hide a real FBO loss, but cannot
create a false positive. No FBS/DBS endpoint is called to classify them.

Shared cabinet code, order watchers, seller/hybrid paths and the R75 arithmetic
remain unchanged.
"""

import logging
from collections.abc import Iterator, Mapping
from dataclasses import replace
from typing import Any

from . import r75_flow_reconciliation as _r75
from . import r96_manager_fbs_contract as _r96
from . import r99_fbo_only_order_scope as _r99

POLICY_VERSION = 100
SOURCE_MODE = "manager_strict_fbo_only_no_fbs_dbs_order_dependency"
BULK_SCHEMES: tuple[str, ...] = ()
VALID_SCHEMES = frozenset({"FBS", "DBS"})
NON_FBO_SCHEMES = frozenset({"FBS", "DBS"})
LOGGER = logging.getLogger("loss_history.r100")

# Capture the R96 loader itself, not the R98 wrapper. With an empty iterable
# DOCUMENTED_SCHEMES it loads returns + finance only and performs zero FBS/DBS
# order-list requests.
_ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT = _r96.load_manager_auxiliary_snapshot
_INSTALLED = False
_LOGGED = False


class _NoBulkSchemeScope:
    """Validate documented scheme names while yielding no bulk order scopes."""

    def __contains__(self, value: object) -> bool:
        return str(value).strip().upper() in VALID_SCHEMES

    def __iter__(self) -> Iterator[str]:
        return iter(BULK_SCHEMES)

    def __len__(self) -> int:
        return 0


def _finance_scheme(legacy: Any, row: Mapping[str, Any]) -> str:
    for name in (
        "scheme",
        "fulfillmentScheme",
        "fulfilmentScheme",
        "fulfillmentType",
        "fulfilmentType",
        "deliveryScheme",
        "logisticsScheme",
    ):
        value = legacy._status_code(legacy._first(row, name))
        if value in {"FBO", "FBS", "DBS"}:
            return value
    return ""


def _fbo_safe_finance_rows(
    legacy: Any,
    rows: Any,
) -> tuple[tuple[dict[str, Any], ...], int, int, int]:
    kept: list[dict[str, Any]] = []
    explicit_fbo = 0
    ignored_non_fbo = 0
    unknown_scheme = 0
    for raw in rows or ():
        if not isinstance(raw, Mapping):
            continue
        row = dict(raw)
        scheme = _finance_scheme(legacy, row)
        if scheme in NON_FBO_SCHEMES:
            ignored_non_fbo += 1
            continue
        if scheme == "FBO":
            explicit_fbo += 1
        else:
            # Unknown scheme remains only as a conservative reverse subtraction.
            # We never query FBS/DBS endpoints to classify it.
            unknown_scheme += 1
        kept.append(row)
    return tuple(kept), explicit_fbo, ignored_non_fbo, unknown_scheme


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Load FBO-relevant auxiliary data with zero FBS/DBS order requests."""

    snapshot, cache_hit = await _ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT(
        r75,
        legacy,
        client,
        int(shop_id),
    )
    finance_rows, explicit_fbo, ignored_non_fbo, unknown_scheme = (
        _fbo_safe_finance_rows(legacy, snapshot.finance_orders)
    )
    status = dict(snapshot.status or {})
    status.update(
        {
            "history_non_fbo_sales_policy_version": POLICY_VERSION,
            "history_non_fbo_sales_policy": SOURCE_MODE,
            "history_fbo_only_loss_scope": True,
            "history_non_fbo_bulk_schemes": [],
            "history_fbs_bulk_required": False,
            "history_dbs_bulk_required": False,
            "history_fbs_dbs_order_requests": 0,
            "history_fbs_dbs_single_order_resolution": False,
            "history_non_fbo_sales_exact": False,
            "history_conservative_sales_lower_bound": True,
            "history_quantity_sold_scope": "aggregate_conservative_outbound_upper_bound",
            "history_finance_explicit_fbo_rows": int(explicit_fbo),
            "history_finance_non_fbo_ignored_rows": int(ignored_non_fbo),
            "history_finance_unknown_scheme_rows": int(unknown_scheme),
            "history_finance_unknown_scheme_policy": "conservative_reverse_subtraction_only",
            "history_zero_authoritative": False,
            "history_aux_truncated": True,
            "history_fbs_pages": 0,
            "history_fbs_orders": 0,
            "history_fbs_source_mode": "disabled_for_fbo_loss",
        }
    )
    downgraded = replace(
        snapshot,
        fbs_orders=(),
        finance_orders=finance_rows,
        complete=False,
        status=status,
    )

    # Never leave a pre-R100 complete snapshot cached under the same key.
    proxy = _r96.ManagerLossFbsClient(client)
    key = r75._cache_key(legacy, proxy, int(shop_id))
    r75._AUX_CACHE.pop(key, None)

    LOGGER.info(
        "LOSS_R100_STRICT_FBO_ONLY shop=%s fbs_dbs_order_requests=0 "
        "finance_fbo=%s finance_non_fbo_ignored=%s finance_unknown=%s "
        "returns=%s lower_bound=True zero_authoritative=False",
        int(shop_id),
        int(explicit_fbo),
        int(ignored_non_fbo),
        int(unknown_scheme),
        len(getattr(downgraded, "returns", ()) or ()),
    )
    return downgraded, bool(cache_hit)


def install_conservative_dbs_independent() -> None:
    """Install strict manager-loss FBO-only policy without changing shared APIs."""

    global _INSTALLED, _LOGGED

    # Keep R99's documented-status validation hardening, then remove every
    # non-FBO bulk scheme from this manager-loss route.
    _r99.install_fbo_only_order_scope()
    _r96.DOCUMENTED_SCHEMES = _NoBulkSchemeScope()
    _r96.load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _r96.POLICY_VERSION = POLICY_VERSION
    _r96.SOURCE_MODE = SOURCE_MODE
    _r96.install_manager_fbs_contract()
    _r75.clear_cache()

    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R100_LOADED: scope=FBO_ONLY "
            "bulk_schemes=none fbs=False dbs=False single_order_non_fbo=False "
            "positive_lower_bound=True zero_authoritative=False "
            "shared_cabinet_unchanged=True"
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and tuple(_r96.DOCUMENTED_SCHEMES) == BULK_SCHEMES
        and _r96.load_manager_auxiliary_snapshot
        is load_manager_auxiliary_snapshot
        and _r96.manager_fbs_hook_active()
    )


__all__ = [
    "BULK_SCHEMES",
    "POLICY_VERSION",
    "SOURCE_MODE",
    "install_conservative_dbs_independent",
    "installed",
    "load_manager_auxiliary_snapshot",
]
