from __future__ import annotations

"""R79 hybrid FBO invoice source recovery.

Seller OpenAPI remains the primary source. Some live shops return invoice
headers but no usable SKU detail rows from the Seller invoice-products route.
When that exact failure happens and a manager session is already connected,
R79 reads only the immutable FBO supply headers/details from the authenticated
cabinet API, while sales, returns and finance movement stay on Seller OpenAPI.

This is deliberately not a silent quantity fallback: the selected source and
coverage are written to diagnostics, and a zero remains non-authoritative when
neither source yields a complete invoice ledger.
"""

from typing import Any

FORMULA_VERSION = 17
MAPPING_STRATEGY = "r79_hybrid_fbo_invoice_source"


def _usable(snapshot: Any) -> bool:
    """Trust an invoice source only when its pagination/detail scan is complete."""

    return bool(
        snapshot is not None
        and bool(getattr(snapshot, "complete", False))
        and int(getattr(snapshot, "accepted_records", 0) or 0) > 0
        and int(getattr(snapshot, "accepted_lines", 0) or 0) > 0
    )


async def _invoice_snapshot(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    legacy: Any,
    seller_client: Any,
    cabinet_client: Any,
    shop_id: int,
    language: str,
) -> tuple[Any, Any, str, bool, dict[str, Any]]:
    """Return (snapshot, detail_proxy, source, cache_hit, diagnostics)."""

    seller_proxy = r72.CachedInvoiceDetailClient(legacy, seller_client, int(shop_id))
    seller_snapshot = None
    seller_cache_hit = False
    seller_error = ""
    try:
        seller_snapshot, seller_cache_hit = await r71.load_snapshot(
            r67,
            r70,
            legacy,
            seller_proxy,
            int(shop_id),
            max_pages=int(getattr(legacy, "HISTORY_MAX_PAGES", 100)),
            language=language,
        )
    except Exception as error:  # noqa: BLE001 - recovery source selection
        seller_error = type(error).__name__

    diagnostics = {
        "history_r79_seller_invoice_error": seller_error,
        "history_r79_seller_invoice_records": int(
            getattr(seller_snapshot, "accepted_records", 0) or 0
        ),
        "history_r79_seller_invoice_lines": int(
            getattr(seller_snapshot, "accepted_lines", 0) or 0
        ),
        "history_r79_seller_invoice_complete": bool(
            getattr(seller_snapshot, "complete", False)
        ),
        "history_r79_cabinet_attempted": False,
        "history_r79_cabinet_invoice_records": 0,
        "history_r79_cabinet_invoice_lines": 0,
        "history_r79_cabinet_invoice_complete": False,
        "history_r79_cabinet_error": "",
    }
    if _usable(seller_snapshot):
        return (
            seller_snapshot,
            seller_proxy,
            "seller_openapi_invoice_products",
            bool(seller_cache_hit),
            diagnostics,
        )

    if cabinet_client is None:
        return (
            seller_snapshot,
            seller_proxy,
            "seller_openapi_invoice_products_unusable",
            bool(seller_cache_hit),
            diagnostics,
        )

    diagnostics["history_r79_cabinet_attempted"] = True
    cabinet_proxy = r72.CachedInvoiceDetailClient(legacy, cabinet_client, int(shop_id))
    try:
        cabinet_snapshot, cabinet_cache_hit = await r71.load_snapshot(
            r67,
            r70,
            legacy,
            cabinet_proxy,
            int(shop_id),
            max_pages=int(getattr(legacy, "HISTORY_MAX_PAGES", 100)),
            language=language,
        )
    except Exception as error:  # noqa: BLE001 - fail closed below
        diagnostics["history_r79_cabinet_error"] = type(error).__name__
        return (
            seller_snapshot,
            seller_proxy,
            "seller_openapi_invoice_products_unusable",
            bool(seller_cache_hit),
            diagnostics,
        )

    diagnostics["history_r79_cabinet_invoice_records"] = int(
        getattr(cabinet_snapshot, "accepted_records", 0) or 0
    )
    diagnostics["history_r79_cabinet_invoice_lines"] = int(
        getattr(cabinet_snapshot, "accepted_lines", 0) or 0
    )
    diagnostics["history_r79_cabinet_invoice_complete"] = bool(
        getattr(cabinet_snapshot, "complete", False)
    )
    if _usable(cabinet_snapshot):
        return (
            cabinet_snapshot,
            cabinet_proxy,
            "manager_cabinet_invoice_products",
            bool(cabinet_cache_hit),
            diagnostics,
        )
    return (
        seller_snapshot,
        seller_proxy,
        "seller_and_cabinet_invoice_products_unusable",
        bool(seller_cache_hit),
        diagnostics,
    )


async def merge_flow_report(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    r75: Any,
    legacy: Any,
    identity: Any,
    seller_client: Any,
    cabinet_client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
) -> list[str]:
    product_rows = list(products)
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    language = str(getattr(seller_client, "language", "ru") or "ru")

    invoice_proxy = None
    try:
        (
            invoice_snapshot,
            invoice_proxy,
            invoice_source,
            invoice_cache_hit,
            r79_status,
        ) = await _invoice_snapshot(
            r67,
            r70,
            r71,
            r72,
            legacy,
            seller_client,
            cabinet_client,
            int(shop_id),
            language,
        )
        aux_snapshot, aux_cache_hit = await r75.load_auxiliary_snapshot(
            legacy, seller_client, int(shop_id)
        )
    except Exception as error:  # noqa: BLE001 - all source failures fail closed
        scan_status.update(
            history_attempted=True,
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error=f"r79_source:{type(error).__name__}",
            history_formula_version=FORMULA_VERSION,
            history_mapping_strategy=MAPPING_STRATEGY,
        )
        return [str(value) for value in unavailable_filters]
    finally:
        if invoice_proxy is not None:
            r72._apply_metrics(scan_status, invoice_proxy)

    if not _usable(invoice_snapshot):
        scan_status.update(r79_status)
        scan_status.update(
            history_attempted=True,
            history_available=False,
            history_authoritative=False,
            history_zero_authoritative=False,
            history_error="r79_invoice_lines_unavailable",
            history_formula_version=FORMULA_VERSION,
            history_mapping_strategy=MAPPING_STRATEGY,
            history_invoice_source=invoice_source,
            history_sku_diagnostics=[],
        )
        return [str(value) for value in unavailable_filters]

    seed = dict(aux_snapshot.status)
    seed.update(r79_status)
    seed.update(
        {
            "history_invoices": int(invoice_snapshot.accepted_records),
            "history_invoice_pages": int(invoice_snapshot.pages),
            "history_invoice_lines": int(invoice_snapshot.accepted_lines),
            "history_invoice_detail_calls": int(invoice_snapshot.detail_calls),
            "history_invoice_cache_hit": bool(invoice_cache_hit),
            "history_aux_cache_hit": bool(aux_cache_hit),
            "history_invoice_source": invoice_source,
        }
    )
    movement_complete = bool(invoice_snapshot.complete and aux_snapshot.complete)
    result = r75.reconcile_flow(
        legacy,
        r70,
        identity,
        product_rows,
        invoice_snapshot.invoices,
        aux_snapshot.returns,
        aux_snapshot.fbs_orders,
        aux_snapshot.finance_orders,
        shop_id=int(shop_id),
        language=language,
        movement_complete=movement_complete,
        catalog_complete=catalog_complete,
        status_seed=seed,
    )
    result.status["history_formula_version"] = FORMULA_VERSION
    result.status["history_mapping_strategy"] = MAPPING_STRATEGY
    result.status["history_invoice_source"] = invoice_source
    result.status.update(r79_status)
    scan_status.update(result.status)

    # Keep the full per-SKU ledger in diagnostics even when some unrelated
    # outbound rows fail identity mapping. Only the client-facing merge remains
    # fail-closed. This prevents another misleading empty admin workbook.
    can_merge = bool(
        result.status.get("history_authoritative")
        or (result.status.get("history_partial_verified") and result.rows)
    )
    if not can_merge:
        return [str(value) for value in unavailable_filters]

    cleared_rows, cleared_units = r70._clear_stale_calculated_missing(merged)
    r70._merge_authoritative_rows(result, merged, row_key)
    scan_status["history_stale_calculated_rows_cleared"] = int(cleared_rows)
    scan_status["history_stale_calculated_units_cleared"] = int(cleared_units)
    scan_status["history_authoritative_merge"] = "replace_nonofficial_not_max"
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = bool(
        invoice_source == "manager_cabinet_invoice_products"
    )
    legacy.LOGGER.info(
        "R79 FBO flow shop=%s invoice_source=%s invoices=%s lines=%s "
        "shipped_skus=%s shipped_units=%s ledger_rows=%s candidates=%s "
        "history_error=%s authoritative=%s",
        int(shop_id),
        invoice_source,
        int(invoice_snapshot.accepted_records),
        int(invoice_snapshot.accepted_lines),
        int(result.status.get("history_flow_shipped_skus") or 0),
        int(result.status.get("history_flow_shipped_units") or 0),
        int(result.status.get("history_diagnostic_rows") or 0),
        int(result.status.get("history_candidate_rows") or 0),
        str(result.status.get("history_error") or "none"),
        bool(result.status.get("history_authoritative")),
    )
    return []
