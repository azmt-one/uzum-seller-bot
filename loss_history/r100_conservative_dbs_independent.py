from __future__ import annotations

"""R100 strict FBO-only manager loss scope.

Warehouse loss is an FBO custody problem. FBS and DBS are outside Uzum FBO
warehouse custody and therefore must not be queried or used as loss evidence.

R100 installs a manager-loss-only auxiliary loader that reads seller returns and
finance movement data but performs zero FBS/DBS order-list requests and zero
FBS/DBS single-order resolution requests. Known FBS/DBS finance rows are also
removed before the FBO movement ledger is built.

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

The R100 hook is installed only in R79's manager-history route. Shared cabinet
code, order watchers, seller/hybrid paths, R96's documented scheme validation
and the R75 arithmetic remain unchanged.
"""

import asyncio
import logging
from collections.abc import Mapping
from typing import Any

from . import r75_flow_reconciliation as _r75
from . import r79_hybrid_invoice_source as _r79

POLICY_VERSION = 100
SOURCE_MODE = "manager_strict_fbo_only_no_fbs_dbs_order_dependency"
BULK_SCHEMES: tuple[str, ...] = ()
NON_FBO_SCHEMES = frozenset({"FBS", "DBS"})
LOGGER = logging.getLogger("loss_history.r100")

_INSTALLED = False
_LOGGED = False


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
    """Load manager returns/finance with zero FBS/DBS order API calls."""

    async def load_return_pages() -> tuple[list[dict[str, Any]], bool, int]:
        return await legacy._load_pages(
            lambda *, page, size: client.get_seller_returns(
                int(shop_id), page=page, size=size
            ),
            page_size=int(legacy.HISTORY_RETURN_PAGE_SIZE),
            max_pages=int(legacy.HISTORY_MAX_PAGES),
        )

    async def load_finance_pages() -> tuple[list[dict[str, Any]], bool, int]:
        return await legacy._load_pages(
            lambda *, page, size: client.get_finance_orders(
                shop_id=int(shop_id), page=page, size=size, group=False
            ),
            page_size=int(legacy.HISTORY_FINANCE_PAGE_SIZE),
            max_pages=int(legacy.HISTORY_FINANCE_MAX_PAGES),
        )

    loaded = await asyncio.gather(
        legacy._load_source("returns", load_return_pages),
        legacy._load_source("finance", load_finance_pages),
    )
    return_headers, returns_truncated, return_pages = loaded[0]
    finance, finance_truncated, finance_pages = loaded[1]

    active_return_headers = [
        dict(row)
        for row in return_headers
        if isinstance(row, Mapping)
        and not legacy._is_canceled(row)
        and legacy._status_code(legacy._first(row, "type", "returnType"))
        in legacy.RETURN_TYPES
    ]
    semaphore = asyncio.Semaphore(int(legacy.HISTORY_DETAIL_CONCURRENCY))
    return_details, detail_requests = await legacy._load_details(
        active_return_headers,
        lambda return_id: client.get_return(int(shop_id), int(return_id)),
        id_names=("id", "returnId"),
        semaphore=semaphore,
    )

    finance_rows, explicit_fbo, ignored_non_fbo, unknown_scheme = (
        _fbo_safe_finance_rows(legacy, finance)
    )
    source_truncated = bool(returns_truncated or finance_truncated)
    snapshot = r75.AuxiliarySnapshot(
        returns=tuple(return_details),
        fbs_orders=(),
        finance_orders=finance_rows,
        # Exact authority is intentionally disabled because quantitySold is an
        # aggregate counter and non-FBO orders are never queried in R100.
        complete=False,
        status={
            "history_return_pages": int(return_pages),
            "history_return_detail_requests": int(detail_requests),
            "history_returns": len(return_headers),
            "history_finance_pages": int(finance_pages),
            "history_finance_orders": len(finance),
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
            "history_source_transport_truncated": source_truncated,
            "history_zero_authoritative": False,
            "history_aux_truncated": True,
            "history_fbs_pages": 0,
            "history_fbs_orders": 0,
            "history_fbs_status_scope": [],
            "history_fbs_source_mode": "disabled_for_fbo_loss",
        },
    )
    LOGGER.info(
        "LOSS_R100_STRICT_FBO_ONLY shop=%s fbs_dbs_order_requests=0 "
        "finance_fbo=%s finance_non_fbo_ignored=%s finance_unknown=%s "
        "returns=%s source_truncated=%s lower_bound=True zero_authoritative=False",
        int(shop_id),
        int(explicit_fbo),
        int(ignored_non_fbo),
        int(unknown_scheme),
        len(snapshot.returns),
        source_truncated,
    )
    return snapshot, False


def install_conservative_dbs_independent() -> None:
    """Install the strict FBO-only loader only in manager historical losses."""

    global _INSTALLED, _LOGGED
    _r79._load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _r75.clear_cache()
    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R100_LOADED: scope=FBO_ONLY "
            "bulk_schemes=none fbs=False dbs=False single_order_non_fbo=False "
            "positive_lower_bound=True zero_authoritative=False "
            "shared_cabinet_unchanged=True seller_hybrid_unchanged=True"
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and _r79._load_manager_auxiliary_snapshot
        is load_manager_auxiliary_snapshot
    )


async def merge_manager_historical_fbo_report(
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[Any, Any],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
    cabinet_client: Any | None = None,
) -> list[str]:
    """Run manager history through the strict FBO-only R100 auxiliary hook."""

    del cabinet_client
    install_conservative_dbs_independent()
    hook_active = installed()
    scan_status.update(
        {
            "history_manager_contract_version": POLICY_VERSION,
            "history_manager_fbs_contract": SOURCE_MODE,
            "history_manager_loss_contract": SOURCE_MODE,
            "history_manager_fbs_hook_active": hook_active,
            "history_manager_fbo_only": True,
        }
    )
    if not hook_active:  # pragma: no cover
        raise RuntimeError("manager_fbo_only_hook_not_active")

    import loss_history as root

    remaining = await _r79.merge_flow_report(
        root._r67_invoice_shortfall,
        root._r70_loss_reconciliation,
        root._r71_invoice_products_source,
        root._r72_invoice_detail_cache,
        root._r75_flow_reconciliation,
        root._legacy,
        root._identity,
        client,
        None,
        int(shop_id),
        list(products),
        scan_status,
        merged,
        row_key,
        successful_filters=int(successful_filters),
        total_filters=int(total_filters),
        unavailable_filters=list(unavailable_filters),
    )
    scan_status["history_manager_contract_version"] = POLICY_VERSION
    scan_status["history_manager_fbs_contract"] = SOURCE_MODE
    scan_status["history_manager_loss_contract"] = SOURCE_MODE
    scan_status["history_manager_fbs_hook_active"] = installed()
    scan_status["history_manager_fbo_only"] = True
    return list(remaining)


__all__ = [
    "BULK_SCHEMES",
    "POLICY_VERSION",
    "SOURCE_MODE",
    "install_conservative_dbs_independent",
    "installed",
    "load_manager_auxiliary_snapshot",
    "merge_manager_historical_fbo_report",
]
