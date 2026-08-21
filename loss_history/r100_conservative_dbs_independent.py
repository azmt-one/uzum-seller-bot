from __future__ import annotations

"""R100 conservative FBO loss path independent of DBS list availability.

DBS is seller-delivered and cannot itself be an Uzum warehouse loss source.
The manager loss pipeline previously made the whole FBO ledger depend on
``DBS:COMPLETED`` only to refine product-level sold quantities.  On shops where
that list scope returns HTTP 400, the reconciler never reached the FBO ledger.

R100 removes DBS from mandatory bulk order scans.  It keeps only
``FBS:COMPLETED`` as a non-FBO sales correction and deliberately treats any
unresolved DBS sales as if they were FBO sales.  That can only increase the
accounted sold quantity and therefore *decrease* the calculated missing amount.
A positive gap remains a mathematically safe lower bound; zero is never
accepted as authoritative under this policy.

R98 still resolves current reverse movements from Finance plus single-order
detail when needed.  Shared cabinet code, order watchers, seller/hybrid paths
and the R75 arithmetic are unchanged.
"""

from collections.abc import Iterator
from dataclasses import replace
from typing import Any
import logging

from . import r75_flow_reconciliation as _r75
from . import r96_manager_fbs_contract as _r96
from . import r98_dbs_status_scope as _r98
from . import r99_fbo_only_order_scope as _r99

POLICY_VERSION = 100
SOURCE_MODE = "manager_fbo_conservative_lower_bound_no_dbs_bulk_dependency"
BULK_SCHEMES = ("FBS",)
VALID_SCHEMES = frozenset({"FBS", "DBS"})
LOGGER = logging.getLogger("loss_history.r100")

_ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT = _r98.load_manager_auxiliary_snapshot
_INSTALLED = False
_LOGGED = False


class _BulkSchemeScope:
    """Iterate only FBS for bulk accounting while validating FBS/DBS point calls."""

    def __contains__(self, value: object) -> bool:
        return str(value).strip().upper() in VALID_SCHEMES

    def __iter__(self) -> Iterator[str]:
        return iter(BULK_SCHEMES)

    def __len__(self) -> int:
        return len(BULK_SCHEMES)


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Load manager auxiliary data without a mandatory DBS list scan.

    The returned snapshot is intentionally incomplete even when every queried
    source succeeds.  R80 will still reconcile and recover positive SKU gaps,
    but cannot authorize an all-clear.  Because omitted DBS completed sales are
    conservatively counted inside ``quantitySold`` as though they were FBO,
    any positive gap is a lower bound, never an overstatement.
    """

    snapshot, cache_hit = await _ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT(
        r75,
        legacy,
        client,
        int(shop_id),
    )
    status = dict(snapshot.status or {})
    status.update(
        {
            "history_non_fbo_sales_policy_version": POLICY_VERSION,
            "history_non_fbo_sales_policy": SOURCE_MODE,
            "history_non_fbo_bulk_schemes": list(BULK_SCHEMES),
            "history_dbs_bulk_required": False,
            "history_dbs_sales_exact": False,
            "history_conservative_sales_lower_bound": True,
            "history_zero_authoritative": False,
            "history_aux_truncated": True,
        }
    )
    downgraded = replace(
        snapshot,
        complete=False,
        status=status,
    )

    # Never leave a pre-R100 complete snapshot cached under the same key.
    proxy = _r96.ManagerLossFbsClient(client)
    key = r75._cache_key(legacy, proxy, int(shop_id))
    r75._AUX_CACHE.pop(key, None)

    LOGGER.info(
        "LOSS_R100_CONSERVATIVE_DBS_INDEPENDENT shop=%s bulk_schemes=%s "
        "fbs_orders=%s finance_rows=%s returns=%s lower_bound=True "
        "zero_authoritative=False",
        int(shop_id),
        ",".join(BULK_SCHEMES),
        len(getattr(downgraded, "fbs_orders", ()) or ()),
        len(getattr(downgraded, "finance_orders", ()) or ()),
        len(getattr(downgraded, "returns", ()) or ()),
    )
    return downgraded, bool(cache_hit)


def install_conservative_dbs_independent() -> None:
    """Install the manager-only conservative lower-bound policy."""

    global _INSTALLED, _LOGGED
    _r99.install_fbo_only_order_scope()

    # R96 builds bulk source scopes by iterating DOCUMENTED_SCHEMES, but its
    # point-call validator also uses membership against the same object.
    _r96.DOCUMENTED_SCHEMES = _BulkSchemeScope()
    _r96.load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _r96.POLICY_VERSION = POLICY_VERSION
    _r96.SOURCE_MODE = SOURCE_MODE
    _r96.install_manager_fbs_contract()
    _r75.clear_cache()

    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R100_LOADED: bulk_schemes=FBS "
            "bulk_statuses=COMPLETED dbs_bulk_required=False "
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
