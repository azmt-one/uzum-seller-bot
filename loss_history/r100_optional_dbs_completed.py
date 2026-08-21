from __future__ import annotations

"""R100 manager-loss fallback for ``DBS + COMPLETED`` HTTP 400.

R99 correctly narrowed warehouse-loss accounting to completed non-FBO sales,
but the manager cabinet can still reject the ``DBS + COMPLETED`` list scope
with HTTP 400.  That transport failure must not abort the entire FBO movement
ledger: FBO warehouse loss is still useful as a partial positive-candidate
calculation.

R100 therefore absorbs only the live-rejected ``DBS + COMPLETED`` HTTP 400,
keeps FBS completed sales plus R98 reverse-order evidence, and marks the
auxiliary snapshot incomplete.  Incomplete means fail-closed: positive FBO
candidates may still be surfaced by the existing R80 partial recovery, but an
empty result is never authoritative and no exact all-clear can be claimed.

Any non-400 error, any FBS failure, and all unrelated source failures keep their
existing fail-closed behavior.  Shared ``UzumCabinetClient``, order watchers,
seller/hybrid history and notification publication are unchanged.
"""

import logging
from dataclasses import replace
from typing import Any

from . import r75_flow_reconciliation as _r75
from . import r96_manager_fbs_contract as _r96
from . import r98_dbs_status_scope as _r98
from . import r99_fbo_only_order_scope as _r99

POLICY_VERSION = 100
SOURCE_MODE = "manager_fbo_completed_optional_dbs_partial_on_400"
DBS_COMPLETED_SCOPE = ("DBS", "COMPLETED")
DBS_UNAVAILABLE_MODE = "manager_dbs_completed_http_400_partial_fbo"
LOGGER = logging.getLogger("loss_history.r100")

_ORIGINAL_LOAD_MANAGER_FBS_SCOPE = _r96._load_manager_fbs_scope
_R98_LOAD_MANAGER_AUXILIARY_SNAPSHOT = _r98.load_manager_auxiliary_snapshot
_DBS_UNAVAILABLE_SHOPS: set[int] = set()
_INSTALLED = False
_LOGGED = False


def _normalized_scope(scheme: str, status: str) -> tuple[str, str]:
    return str(scheme or "").strip().upper(), str(status or "").strip().upper()


async def load_manager_fbs_scope(
    legacy: Any,
    proxy: Any,
    shop_id: int,
    *,
    scheme: str,
    status: str,
) -> tuple[list[dict[str, Any]], bool, int, str]:
    """Turn only ``DBS:COMPLETED`` HTTP 400 into a partial-data marker."""

    scope = _normalized_scope(scheme, status)
    try:
        result = await _ORIGINAL_LOAD_MANAGER_FBS_SCOPE(
            legacy,
            proxy,
            int(shop_id),
            scheme=scheme,
            status=status,
        )
    except Exception as error:  # noqa: BLE001 - external contract boundary
        if scope != DBS_COMPLETED_SCOPE or _r96._error_status(error) != 400:
            raise
        _DBS_UNAVAILABLE_SHOPS.add(int(shop_id))
        LOGGER.warning(
            "LOSS_R100_DBS_COMPLETED_OPTIONAL shop=%s status=400 "
            "action=continue_partial_fbo exact_zero=False",
            int(shop_id),
        )
        return [], False, 0, DBS_UNAVAILABLE_MODE

    if scope == DBS_COMPLETED_SCOPE:
        # A later successful live read clears a previous transient 400 marker.
        _DBS_UNAVAILABLE_SHOPS.discard(int(shop_id))
    return result


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Run R98/R99 evidence loading, then downgrade DBS-400 to partial only."""

    snapshot, cache_hit = await _R98_LOAD_MANAGER_AUXILIARY_SNAPSHOT(
        r75,
        legacy,
        client,
        int(shop_id),
    )
    status = dict(snapshot.status or {})
    dbs_unavailable = bool(int(shop_id) in _DBS_UNAVAILABLE_SHOPS)
    complete = bool(snapshot.complete and not dbs_unavailable)

    status.update(
        {
            "history_fbs_contract_version": POLICY_VERSION,
            "history_fbs_scope_policy": SOURCE_MODE,
            "history_r100_dbs_completed_optional": True,
            "history_r100_dbs_completed_unavailable": dbs_unavailable,
            "history_r100_dbs_completed_http_status": 400 if dbs_unavailable else 0,
            "history_r100_partial_fbo_allowed": bool(dbs_unavailable),
            "history_r100_exact_zero_allowed": bool(complete),
            "history_r100_fail_closed": bool(dbs_unavailable),
            # The existing movement pipeline uses this flag to prevent an
            # incomplete auxiliary source from authorizing an exact zero while
            # still allowing positive partial candidates to be recovered.
            "history_aux_truncated": not complete,
        }
    )
    if dbs_unavailable:
        status["history_fbs_source_mode"] = DBS_UNAVAILABLE_MODE

    upgraded = replace(snapshot, complete=complete, status=status)

    proxy = _r96.ManagerLossFbsClient(client)
    key = r75._cache_key(legacy, proxy, int(shop_id))
    if complete:
        r75._cache_put(key, upgraded)
    else:
        # R96/R98 may have cached the transport-placeholder snapshot before the
        # R100 authority downgrade. Never reuse that snapshot as complete.
        r75._AUX_CACHE.pop(key, None)

    LOGGER.info(
        "LOSS_R100_AUX shop=%s dbs_completed_unavailable=%s complete=%s "
        "partial_fbo=%s exact_zero=%s cache_hit=%s",
        int(shop_id),
        dbs_unavailable,
        complete,
        dbs_unavailable,
        complete,
        bool(cache_hit),
    )
    return upgraded, bool(cache_hit)


def install_optional_dbs_completed() -> None:
    """Install R100 on top of the manager-loss-only R99/R98 policy stack."""

    global _INSTALLED, _LOGGED
    _r99.install_fbo_only_order_scope()
    _r96._load_manager_fbs_scope = load_manager_fbs_scope
    _r96.load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _r96.POLICY_VERSION = POLICY_VERSION
    _r96.SOURCE_MODE = SOURCE_MODE
    _r96.install_manager_fbs_contract()

    # Do not let a long-lived worker retain a pre-R100 authoritative snapshot.
    _r75.clear_cache()

    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R100_OPTIONAL_DBS_LOADED: "
            "scope=DBS:COMPLETED http400=partial_fbo exact_zero=False "
            "public=False shared_cabinet_unchanged=True"
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and _r96._load_manager_fbs_scope is load_manager_fbs_scope
        and _r96.load_manager_auxiliary_snapshot is load_manager_auxiliary_snapshot
        and _r96.manager_fbs_hook_active()
    )


__all__ = [
    "DBS_COMPLETED_SCOPE",
    "DBS_UNAVAILABLE_MODE",
    "POLICY_VERSION",
    "SOURCE_MODE",
    "install_optional_dbs_completed",
    "installed",
    "load_manager_auxiliary_snapshot",
    "load_manager_fbs_scope",
]
