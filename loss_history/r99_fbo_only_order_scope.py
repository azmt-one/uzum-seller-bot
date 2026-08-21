from __future__ import annotations

"""R99 FBO-only order scope for manager loss reconciliation.

Warehouse loss is an FBO custody problem. FBS/DBS orders are not candidate
warehouse losses; they are needed only for two accounting corrections:

1. subtract completed FBS/DBS sales from the product-level ``quantitySold``
   counter so R75 derives true FBO sales;
2. keep current FBS/DBS buyer reverse movements out of the FBO reverse bucket.

The first need requires only ``COMPLETED`` list scopes. The second is already
closed by R98 from recent finance rows plus the single-order detail endpoint.
Scanning every lifecycle status for both FBS and DBS is therefore unnecessary,
slow, and can make a valid FBO loss ledger unavailable because of a transport
filter that has nothing to do with Uzum warehouse custody.

This layer changes only manager historical loss reconciliation. Shared cabinet,
order watchers, seller/hybrid history and R75 arithmetic remain unchanged.
"""

import logging
from collections.abc import Iterator

from . import r75_flow_reconciliation as _r75
from . import r96_manager_fbs_contract as _r96
from . import r98_dbs_status_scope as _r98

POLICY_VERSION = 99
SOURCE_MODE = "manager_fbo_only_completed_non_fbo_sales_plus_reverse_detail"
ACCOUNTING_LIST_STATUSES = ("COMPLETED",)
DOCUMENTED_VALIDATION_STATUSES = (
    "CREATED",
    "PACKING",
    "PENDING_DELIVERY",
    "DELIVERING",
    "DELIVERED",
    "ACCEPTED_AT_DP",
    "DELIVERED_TO_CUSTOMER_DELIVERY_POINT",
    "COMPLETED",
    "CANCELED",
    "PENDING_CANCELLATION",
    "RETURNED",
)
_DOCUMENTED_VALIDATION_SET = frozenset(DOCUMENTED_VALIDATION_STATUSES)
LOGGER = logging.getLogger("loss_history.r99")

_INSTALLED = False
_LOGGED = False


class _AccountingStatusScope(tuple[str, ...]):
    """Iterate only accounting-relevant statuses, validate all documented ones."""

    def __new__(cls) -> "_AccountingStatusScope":
        return super().__new__(cls, ACCOUNTING_LIST_STATUSES)

    def __contains__(self, value: object) -> bool:
        return str(value).strip().upper() in _DOCUMENTED_VALIDATION_SET

    def __iter__(self) -> Iterator[str]:
        return super().__iter__()


def install_fbo_only_order_scope() -> None:
    """Install R98 evidence resolution, then narrow bulk list scans to sales."""

    global _INSTALLED, _LOGGED
    _r98.install_dbs_status_scope()

    # R96 builds its list scopes by iterating this global at runtime, while
    # _single_status also uses membership against it. The custom tuple keeps
    # validation compatible with every documented status but iteration yields
    # only COMPLETED, which is all R75 needs for non-FBO sold quantities.
    _r96.DOCUMENTED_FBS_STATUSES = _AccountingStatusScope()
    _r96.ManagerLossFbsClient.history_fbs_statuses = ACCOUNTING_LIST_STATUSES
    _r96.POLICY_VERSION = POLICY_VERSION
    _r96.SOURCE_MODE = SOURCE_MODE
    _r96.install_manager_fbs_contract()

    # A long-lived process may still contain a pre-R99 auxiliary snapshot whose
    # cache key does not encode the status scope. Never reuse it after changing
    # the evidence contract.
    _r75.clear_cache()

    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R99_FBO_ONLY_SCOPE_LOADED: list_statuses=%s "
            "reverse_resolution=r98 finance=True public=False "
            "shared_cabinet_unchanged=True",
            ",".join(ACCOUNTING_LIST_STATUSES),
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and tuple(_r96.DOCUMENTED_FBS_STATUSES) == ACCOUNTING_LIST_STATUSES
        and tuple(_r96.ManagerLossFbsClient.history_fbs_statuses)
        == ACCOUNTING_LIST_STATUSES
        and _r96.manager_fbs_hook_active()
    )


def accounting_scopes() -> tuple[tuple[str, str], ...]:
    return tuple(
        (scheme, status)
        for scheme in sorted(_r96.DOCUMENTED_SCHEMES)
        for status in _r96.DOCUMENTED_FBS_STATUSES
    )


__all__ = [
    "ACCOUNTING_LIST_STATUSES",
    "DOCUMENTED_VALIDATION_STATUSES",
    "POLICY_VERSION",
    "SOURCE_MODE",
    "accounting_scopes",
    "install_fbo_only_order_scope",
    "installed",
]
