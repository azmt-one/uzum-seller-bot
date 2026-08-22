from __future__ import annotations

"""R101 strict FBO-only policy for every historical loss route.

Warehouse loss is an FBO custody problem. FBS and DBS are outside Uzum FBO
warehouse custody and therefore must not be queried or used as loss evidence.

R100 originally installed the FBO-only auxiliary loader only for manager loss
diagnostics. Live production logs proved that the background loss watcher still
reached R75's legacy Seller auxiliary loader and scanned FBS/DBS statuses. R101
closes that second route as well: both Seller and manager historical loss scans
use the same returns + finance auxiliary loader and perform zero FBS/DBS order
list requests and zero FBS/DBS single-order resolution requests.

Known FBS/DBS finance rows are removed before the FBO movement ledger. Finance
rows with no explicit scheme are retained only as a conservative reverse
subtraction. They can hide a real loss but cannot create a false positive and
are never treated as positive FBO loss evidence.

The product-level ``quantitySold`` counter is aggregate in the current product
payload. Without querying non-FBO orders, it cannot be split exactly. R101
therefore leaves it untouched as a conservative outbound upper bound. Non-FBO
sales can only increase accounted outbound units and reduce calculated missing;
they cannot manufacture a positive FBO loss. Positive rows are lower bounds.

R101 also fails closed on empty historical results. If history was attempted but
no positive evidence exists and an authoritative zero was not proven, the
history route returns ``HISTORY_INCOMPLETE``. This prevents downstream truth
normalization from turning an unavailable reconciliation into SUCCESS_EMPTY=0.

Only loss-history module hooks are changed. Shared Uzum clients, FBS/DBS order
watchers, sales notifications, reviews, slots, subscriptions and other bot
features remain untouched.
"""

import asyncio
import logging
from collections.abc import Mapping
from typing import Any

from . import r75_flow_reconciliation as _r75
from . import r79_hybrid_invoice_source as _r79
from . import r110_official_left_out as _r110

POLICY_VERSION = 101
SOURCE_MODE = "strict_fbo_only_all_loss_routes_no_fbs_dbs_order_dependency"
BULK_SCHEMES: tuple[str, ...] = ()
NON_FBO_SCHEMES = frozenset({"FBS", "DBS"})
HISTORY_INCOMPLETE_FILTER = "HISTORY_INCOMPLETE"
LOGGER = logging.getLogger("loss_history.r101")

_ORIGINAL_R75_LOAD_AUXILIARY_SNAPSHOT = _r75.load_auxiliary_snapshot
_ORIGINAL_R79_MERGE_FLOW_REPORT = _r79.merge_flow_report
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
            # Unknown scheme is not FBO evidence. It is retained only as a
            # conservative reverse subtraction so an unknown non-FBO movement
            # cannot manufacture a positive warehouse-loss candidate.
            unknown_scheme += 1
        kept.append(row)
    return tuple(kept), explicit_fbo, ignored_non_fbo, unknown_scheme


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Load loss auxiliary data with zero FBS/DBS order API calls."""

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
        # Exact zero authority is intentionally disabled because quantitySold
        # is aggregate and R101 never queries non-FBO orders to split it.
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
            "history_fbo_only_all_loss_routes": True,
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
        "LOSS_R101_STRICT_FBO_ONLY shop=%s fbs_dbs_order_requests=0 "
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


async def load_seller_auxiliary_snapshot(
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """R75-compatible Seller loss loader using the same FBO-only policy."""

    return await load_manager_auxiliary_snapshot(
        _r75,
        legacy,
        client,
        int(shop_id),
    )


def _zero_not_proven(scan_status: Mapping[str, Any]) -> bool:
    if not bool(scan_status.get("history_attempted")):
        return False
    positive_available = bool(
        scan_status.get("missing_data_available")
        or int(scan_status.get("history_candidate_rows") or 0) > 0
        or int(scan_status.get("history_candidate_units") or 0) > 0
    )
    authoritative_zero = bool(
        scan_status.get("history_authoritative")
        and scan_status.get("history_zero_authoritative")
    )
    return bool(not positive_available and not authoritative_zero)


async def merge_flow_report(*args: Any, **kwargs: Any) -> list[str]:
    """Fail closed when historical FBO reconciliation cannot prove an empty set."""

    remaining = await _ORIGINAL_R79_MERGE_FLOW_REPORT(*args, **kwargs)
    scan_status: dict[str, Any] | None = None
    if len(args) > 11 and isinstance(args[11], dict):
        scan_status = args[11]
    elif isinstance(kwargs.get("scan_status"), dict):
        scan_status = kwargs["scan_status"]

    result = [str(value) for value in (remaining or [])]
    if scan_status is not None and _zero_not_proven(scan_status):
        if HISTORY_INCOMPLETE_FILTER not in result:
            result.append(HISTORY_INCOMPLETE_FILTER)
        scan_status["history_incomplete_blocks_zero"] = True
        scan_status["history_zero_authoritative"] = False
        scan_status["history_r101_fail_closed"] = True
        LOGGER.warning(
            "LOSS_R101_ZERO_BLOCKED shop=%s history_error=%s candidates=%s units=%s",
            int(args[9] if len(args) > 9 else kwargs.get("shop_id") or 0),
            str(scan_status.get("history_error") or "unavailable"),
            int(scan_status.get("history_candidate_rows") or 0),
            int(scan_status.get("history_candidate_units") or 0),
        )
    return result


def install_conservative_dbs_independent() -> None:
    """Install strict FBO-only hooks across every historical loss route."""

    global _INSTALLED, _LOGGED
    _r79._load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _r75.load_auxiliary_snapshot = load_seller_auxiliary_snapshot
    _r79.merge_flow_report = merge_flow_report
    _r75.clear_cache()
    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R101_LOADED: scope=FBO_ONLY all_loss_routes=True "
            "bulk_schemes=none fbs=False dbs=False single_order_non_fbo=False "
            "false_zero_block=True positive_lower_bound=True zero_authoritative=False "
            "shared_clients_unchanged=True order_watch_unchanged=True "
            "sales_watch_unchanged=True"
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and _r79._load_manager_auxiliary_snapshot
        is load_manager_auxiliary_snapshot
        and _r75.load_auxiliary_snapshot is load_seller_auxiliary_snapshot
        and _r79.merge_flow_report is merge_flow_report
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
    """Run manager history through the strict FBO-only R101 hooks."""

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
            "history_fbo_only_all_loss_routes": True,
        }
    )
    if not hook_active:  # pragma: no cover
        raise RuntimeError("manager_fbo_only_hook_not_active")

    import loss_history as root

    original_filters = [str(value) for value in (unavailable_filters or [])]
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
        unavailable_filters=list(original_filters),
    )
    root._capture_r111_movement_layer(scan_status, remaining)

    handled, left_out_result = await _r110.try_merge_official_left_out(
        client,
        int(shop_id),
        scan_status=scan_status,
        merged=merged,
        row_key=row_key,
    )
    if handled:
        scan_status["history_truth_result_layer"] = "official_confirmed"
        remaining = _r110.result_filters(original_filters, left_out_result)
    else:
        scan_status["history_truth_result_layer"] = (
            "movement_gap"
            if int(scan_status.get("history_movement_candidate_rows") or 0) > 0
            else "incomplete"
        )
    scan_status["history_manager_contract_version"] = POLICY_VERSION
    scan_status["history_manager_fbs_contract"] = SOURCE_MODE
    scan_status["history_manager_loss_contract"] = SOURCE_MODE
    scan_status["history_manager_fbs_hook_active"] = installed()
    scan_status["history_manager_fbo_only"] = True
    scan_status["history_fbo_only_all_loss_routes"] = True
    return list(remaining)


__all__ = [
    "BULK_SCHEMES",
    "HISTORY_INCOMPLETE_FILTER",
    "POLICY_VERSION",
    "SOURCE_MODE",
    "install_conservative_dbs_independent",
    "installed",
    "load_manager_auxiliary_snapshot",
    "load_seller_auxiliary_snapshot",
    "merge_flow_report",
    "merge_manager_historical_fbo_report",
]
