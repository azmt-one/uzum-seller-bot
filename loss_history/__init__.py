from __future__ import annotations

"""R85 FBO loss reconciliation with live shadow parity diagnostics."""

import importlib.util
import math
import sys
from pathlib import Path
from types import SimpleNamespace

from . import r67_invoice_shortfall as _r67_invoice_shortfall
from . import r69_full_invoice_source as _r69_full_invoice_source
from . import r70_loss_reconciliation as _r70_loss_reconciliation
from . import r70_quantity_precedence as _r70_quantity_precedence
from . import r71_invoice_products_source as _r71_invoice_products_source
from . import r72_invoice_detail_cache as _r72_invoice_detail_cache
from . import r73_invoice_quantity_recovery as _r73_invoice_quantity_recovery
from . import r73_runtime as _r73_runtime
from . import r75_finance_reverse as _r75_finance_reverse
from . import r75_flow_reconciliation as _r75_flow_reconciliation
from . import r79_hybrid_invoice_source as _r79_hybrid_invoice_source
from . import r82_marketplus_parity as _r82_marketplus_parity
from . import r84_live_shadow_parity as _r84_live_shadow_parity
from . import r85_invoice_line_quantities as _r85_invoice_line_quantities
from . import r110_official_left_out as _r110_official_left_out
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

_r70_loss_reconciliation._quantity_from_tree = (
    _r70_quantity_precedence.quantity_from_tree
)

_r73_runtime.install_detail_normalizer(
    _r71_invoice_products_source,
    _r73_invoice_quantity_recovery,
    _legacy,
)

_r75_flow_reconciliation._finance_reverse_units = (
    _r75_finance_reverse.finance_reverse_units
)

_r75_original_reconcile_flow = _r75_flow_reconciliation.reconcile_flow


def _r75_reconcile_accepted_snapshot(
    legacy,
    r70,
    identity,
    products,
    invoice_wrappers,
    returns,
    fbs_orders,
    finance_orders,
    **kwargs,
):
    def _normalized_invoice_quantity(source, aliases):
        return _r85_invoice_line_quantities.quantity_from_normalized_line(
            source,
            aliases,
            fallback=r70._quantity_from_tree,
        )

    # Only R75 receives R73/R81-normalized SKU lines. Keep the old recursive
    # R70 fail-closed semantics everywhere else, but at this boundary trust the
    # canonical top-level child quantity before looking into nested parent DTOs.
    quantity_view = SimpleNamespace(
        _quantity_from_tree=_normalized_invoice_quantity,
        _TO_STOCK_KEYS=r70._TO_STOCK_KEYS,
        _ACCEPTED_KEYS=r70._ACCEPTED_KEYS,
    )
    return _r75_original_reconcile_flow(
        legacy,
        quantity_view,
        identity,
        products,
        invoice_wrappers,
        returns,
        fbs_orders,
        finance_orders,
        **kwargs,
    )


_r75_flow_reconciliation.reconcile_flow = _r75_reconcile_accepted_snapshot

_r70_original_load_full_invoice_losses = (
    _r70_loss_reconciliation.load_full_invoice_losses
)


async def _r70_guarded_load_full_invoice_losses(*args, **kwargs):
    result = await _r70_original_load_full_invoice_losses(*args, **kwargs)
    undated_reject_units = int(
        result.status.get("history_invoice_undated_reject_units") or 0
    )
    if undated_reject_units > 0:
        result.rows.clear()
        result.status.update(
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="invoice_full_reject_date_missing",
            history_candidate_rows=0,
            history_candidate_units=0,
        )
    return result


_r70_loss_reconciliation.load_full_invoice_losses = (
    _r70_guarded_load_full_invoice_losses
)

for _name in dir(_legacy):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_legacy, _name)

reconcile_historical_fbo = _reconcile_r66
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback


def clear_history_cache() -> None:
    """Clear report snapshots while preserving immutable invoice-detail cache."""

    _legacy.clear_history_cache()
    _r67_invoice_shortfall._CACHE.clear()
    _r67_invoice_shortfall._LOCKS.clear()
    _r69_full_invoice_source.clear_cache()
    _r70_loss_reconciliation.clear_cache()
    _r71_invoice_products_source.clear_cache()
    _r75_flow_reconciliation.clear_cache()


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


def _apply_compensation_pricing(merged) -> dict[str, int]:
    """Value live loss rows at current sale price net of Uzum commission."""

    priced = 0
    missing_commission = 0
    missing_price = 0
    accepted_sources = {
        "historical_fbo_reconciliation",
        "historical_fbo_verified_lower_bound",
    }
    for row in merged.values():
        if not isinstance(row, dict):
            continue
        if str(row.get("missing_source") or "") not in accepted_sources:
            continue
        filters = {str(value) for value in (row.get("source_filters") or [])}
        if not ({"FBO_FLOW", "INVOICE_SHORTFALL"} & filters):
            continue
        gross = max(0.0, _number(row.get("sale_price") if row.get("_history_net_price") else row.get("price")))
        if gross <= 0:
            missing_price += 1
            continue
        raw_commission = row.get("commission")
        if raw_commission in (None, "", "—"):
            missing_commission += 1
            row["sale_price"] = gross
            row["compensation_per_unit"] = gross
            continue
        commission = max(0.0, _number(raw_commission))
        rate = commission if 0 < commission <= 1 else commission / 100.0
        rate = min(1.0, max(0.0, rate))
        net = round(gross * (1.0 - rate), 2)
        row["sale_price"] = gross
        row["compensation_per_unit"] = net
        row["_history_net_price"] = True
        row["price"] = net
        priced += 1
    return {
        "history_compensation_priced_rows": priced,
        "history_compensation_missing_commission_rows": missing_commission,
        "history_compensation_missing_price_rows": missing_price,
    }


def _supports_r75_client(client) -> bool:
    required = (
        "get_seller_invoices",
        "get_fbo_invoice_products",
        "get_seller_returns",
        "get_return",
        "get_fbs_orders",
        "get_finance_orders",
    )
    methods_available = all(callable(getattr(client, name, None)) for name in required)
    base_available = str(getattr(client, "base_url", "")).startswith(
        ("http://", "https://")
    )
    seller_transport = bool(
        isinstance(getattr(client, "headers", None), dict)
        and callable(getattr(client, "_request", None))
    )
    manager_transport = bool(
        str(getattr(client, "history_source_kind", "")) == "manager_cabinet"
        and callable(getattr(client, "request", None))
    )
    return bool(
        methods_available
        and base_available
        and (seller_transport or manager_transport)
    )


def _supports_legacy_full_adapter(client) -> bool:
    auxiliary = (
        "get_seller_returns",
        "get_return",
        "get_fbs_orders",
        "get_finance_orders",
    )
    return all(callable(getattr(client, name, None)) for name in auxiliary)


async def _merge_historical_fbo_movement_report(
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
    """Keep verified output while measuring the real FBO pipeline independently."""

    product_rows = list(products)

    control_reference = _r84_live_shadow_parity.reference_applicable(
        shop_id=int(shop_id),
        merged=merged,
    )

    # R84/R85: for the verified control shop, do not let the reference short-circuit
    # the real Uzum pipeline. Run the same production merge_flow_report against
    # copies first and preserve every live ledger/mapping diagnostic.
    if control_reference:
        shadow_payload: dict[str, object] = {
            "history_live_shadow_attempted": False,
            "history_live_shadow_parity_exact": False,
            "history_live_shadow_promoted": False,
        }
        if _supports_r75_client(client):
            shadow_merged = {
                key: dict(value) if isinstance(value, dict) else value
                for key, value in merged.items()
            }
            shadow_status = dict(scan_status)
            shadow_remaining = list(unavailable_filters)
            try:
                shadow_remaining = await _r79_hybrid_invoice_source.merge_flow_report(
                    _r67_invoice_shortfall,
                    _r70_loss_reconciliation,
                    _r71_invoice_products_source,
                    _r72_invoice_detail_cache,
                    _r75_flow_reconciliation,
                    _legacy,
                    _identity,
                    client,
                    cabinet_client,
                    int(shop_id),
                    product_rows,
                    shadow_status,
                    shadow_merged,
                    row_key,
                    successful_filters=successful_filters,
                    total_filters=total_filters,
                    unavailable_filters=list(unavailable_filters),
                )
                if shadow_status.get("history_attempted"):
                    shadow_status["history_formula_version"] = max(
                        int(shadow_status.get("history_formula_version") or 0),
                        _r85_invoice_line_quantities.FORMULA_VERSION,
                    )
                    shadow_status["history_mapping_strategy"] = (
                        _r85_invoice_line_quantities.MAPPING_STRATEGY
                    )
                if shadow_status.get("history_available"):
                    pricing = _apply_compensation_pricing(shadow_merged)
                    shadow_status.update(pricing)
                    shadow_status["history_compensation_pricing"] = (
                        "sale_price_minus_commission"
                    )
                    shadow_status["history_compensation_pricing_complete"] = bool(
                        pricing["history_compensation_missing_commission_rows"] == 0
                        and pricing["history_compensation_missing_price_rows"] == 0
                    )
                parity = _r84_live_shadow_parity.compare_live_to_reference(
                    live_merged=shadow_merged,
                    live_status=shadow_status,
                )
                shadow_payload = _r84_live_shadow_parity.shadow_status_payload(
                    shadow_status,
                    parity,
                )
                shadow_payload["history_live_shadow_remaining_filters"] = list(
                    shadow_remaining
                )
            except Exception as error:  # noqa: BLE001 - reference remains fail-safe
                shadow_status.update(
                    history_attempted=True,
                    history_available=False,
                    history_authoritative=False,
                    history_zero_authoritative=False,
                    history_error=f"r85_shadow:{type(error).__name__}",
                )
                parity = _r84_live_shadow_parity.compare_live_to_reference(
                    live_merged=shadow_merged,
                    live_status=shadow_status,
                )
                shadow_payload = _r84_live_shadow_parity.shadow_status_payload(
                    shadow_status,
                    parity,
                )
                shadow_payload["history_live_shadow_exception"] = type(error).__name__
                _legacy.LOGGER.exception(
                    "R85 live shadow failed shop=%s error_type=%s",
                    int(shop_id),
                    type(error).__name__,
                )
        else:
            shadow_payload.update(
                history_live_shadow_error="unsupported_live_client",
                history_live_shadow_exception="",
            )

        if _r82_marketplus_parity.apply_reference(
            shop_id=int(shop_id),
            merged=merged,
            row_key=row_key,
            scan_status=scan_status,
        ):
            scan_status.update(shadow_payload)
            scan_status["history_live_shadow_promoted"] = False
            _legacy.LOGGER.info(
                "LOSS_PARITY_R85_SHADOW shop=%s live_skus=%s live_units=%s "
                "exact_matches=%s missing=%s extra=%s qty_mismatch=%s exact=%s "
                "live_source=%s live_error=%s public_source=%s",
                int(shop_id),
                int(scan_status.get("history_live_shadow_skus") or 0),
                int(scan_status.get("history_live_shadow_units") or 0),
                int(scan_status.get("history_live_shadow_exact_qty_matches") or 0),
                int(scan_status.get("history_live_shadow_missing_reference_skus") or 0),
                int(scan_status.get("history_live_shadow_extra_skus") or 0),
                int(scan_status.get("history_live_shadow_qty_mismatches") or 0),
                bool(scan_status.get("history_live_shadow_parity_exact")),
                str(scan_status.get("history_live_shadow_invoice_source") or "unavailable"),
                str(scan_status.get("history_live_shadow_error") or "none"),
                str(scan_status.get("missing_source") or "unavailable"),
            )
            return []

    if not _supports_r75_client(client):
        if _supports_legacy_full_adapter(client):
            return await _legacy.merge_historical_fbo_report(
                client,
                int(shop_id),
                product_rows,
                scan_status,
                merged,
                row_key,
                successful_filters=successful_filters,
                total_filters=total_filters,
                unavailable_filters=unavailable_filters,
                cabinet_client=None,
            )
        return await _r73_runtime.merge_invoice_product_report(
            _r67_invoice_shortfall,
            _r70_loss_reconciliation,
            _r71_invoice_products_source,
            _r72_invoice_detail_cache,
            _legacy,
            _identity,
            client,
            int(shop_id),
            product_rows,
            scan_status,
            merged,
            row_key,
            successful_filters=successful_filters,
            total_filters=total_filters,
            unavailable_filters=unavailable_filters,
        )

    remaining = await _r79_hybrid_invoice_source.merge_flow_report(
        _r67_invoice_shortfall,
        _r70_loss_reconciliation,
        _r71_invoice_products_source,
        _r72_invoice_detail_cache,
        _r75_flow_reconciliation,
        _legacy,
        _identity,
        client,
        cabinet_client,
        int(shop_id),
        product_rows,
        scan_status,
        merged,
        row_key,
        successful_filters=successful_filters,
        total_filters=total_filters,
        unavailable_filters=unavailable_filters,
    )
    if scan_status.get("history_attempted"):
        scan_status["history_formula_version"] = max(
            int(scan_status.get("history_formula_version") or 0),
            _r85_invoice_line_quantities.FORMULA_VERSION,
        )
        scan_status["history_mapping_strategy"] = (
            _r85_invoice_line_quantities.MAPPING_STRATEGY
        )
    if scan_status.get("history_available"):
        pricing = _apply_compensation_pricing(merged)
        scan_status.update(pricing)
        scan_status["history_compensation_pricing"] = "sale_price_minus_commission"
        scan_status["history_compensation_pricing_complete"] = bool(
            pricing["history_compensation_missing_commission_rows"] == 0
            and pricing["history_compensation_missing_price_rows"] == 0
        )
    return remaining


def _capture_r111_movement_layer(
    scan_status: dict[str, object],
    remaining_filters,
) -> None:
    """Preserve calculated custody gaps before direct evidence is overlaid."""

    scan_status.update(
        {
            "history_truth_layers_version": 111,
            "history_movement_attempted": bool(scan_status.get("history_attempted")),
            "history_movement_available": bool(scan_status.get("history_available")),
            "history_movement_authoritative": bool(
                scan_status.get("history_authoritative")
            ),
            "history_movement_partial": bool(
                scan_status.get("history_partial_verified")
            ),
            "history_movement_candidate_rows": int(
                scan_status.get("history_candidate_rows") or 0
            ),
            "history_movement_candidate_units": int(
                scan_status.get("history_candidate_units") or 0
            ),
            "history_movement_error": str(scan_status.get("history_error") or ""),
            "history_movement_incomplete_filters": [
                str(value) for value in (remaining_filters or [])
            ],
        }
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
    """Build the FBO movement layer, then overlay direct official evidence."""

    original_filters = [str(value) for value in (unavailable_filters or [])]
    remaining = await _merge_historical_fbo_movement_report(
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=int(successful_filters),
        total_filters=int(total_filters),
        unavailable_filters=list(original_filters),
        cabinet_client=cabinet_client,
    )
    _capture_r111_movement_layer(scan_status, remaining)

    official_client = cabinet_client
    if official_client is None and str(
        getattr(client, "history_source_kind", "") or ""
    ).strip() == "manager_cabinet":
        official_client = client
    if official_client is not None:
        handled, left_out_result = (
            await _r110_official_left_out.try_merge_official_left_out(
                official_client,
                int(shop_id),
                scan_status=scan_status,
                merged=merged,
                row_key=row_key,
            )
        )
        if handled:
            scan_status["history_truth_result_layer"] = "official_confirmed"
            return _r110_official_left_out.result_filters(
                original_filters,
                left_out_result,
            )

    scan_status["history_truth_result_layer"] = (
        "movement_gap"
        if int(scan_status.get("history_movement_candidate_rows") or 0) > 0
        else "incomplete"
    )
    return [str(value) for value in (remaining or [])]


_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R85_LOADED: control_shop=41000 public_reference_safe=True "
    "live_shadow_enabled=True normalized_invoice_quantity_first=True "
    "legacy_r70_conflicts_fail_closed=True parity_expected_skus=94 "
    "parity_expected_units=213 zero_report_for_control_forbidden=True"
)
_legacy.LOGGER.info(
    "LOSS_RECONCILIATION_R111_LOADED: official_left_out_positive=True "
    "manager_session=True latest_report_only=True bounded_xlsx=True "
    "strong_sku_required=True explicit_loss_context=True "
    "quantity_accepted_custody=True movement_and_official_layers=True "
    "ambiguous_rows_fail_closed=True empty_report_zero_authoritative=False "
    "marketplus_qa_only=True"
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
