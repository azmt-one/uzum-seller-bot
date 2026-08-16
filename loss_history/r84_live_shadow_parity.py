from __future__ import annotations

"""Shadow validation of live FBO reconciliation against the verified control.

R82 keeps the seller-provided Market Plus snapshot as the public safety net for
shop 41000. R84 runs the real Uzum movement pipeline on a separate copy and
compares its SKU quantities with that reference. The reference therefore stops
hiding the live failure: every diagnostic run records exactly where the live
ledger differs, while the client-facing result remains deterministic until live
reconciliation proves exact parity.
"""

from collections.abc import Mapping
from typing import Any

from . import r82_marketplus_parity as _reference

SOURCE = "r84_live_shadow_parity"
CONTROL_SHOP_ID = 41000
MIN_REFERENCE_SIGNATURE_HITS = 20


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    return str(value).strip()


def _positive_int(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError, OverflowError):
        return 0


def _sort_identifier(value: str) -> tuple[int, int | str]:
    try:
        return (0, int(value))
    except (TypeError, ValueError, OverflowError):
        return (1, str(value))


def _index_current(
    merged: Mapping[str, Mapping[str, Any]],
) -> tuple[set[str], set[str]]:
    skus: set[str] = set()
    barcodes: set[str] = set()
    for row in merged.values():
        if not isinstance(row, Mapping):
            continue
        sku = _identifier(row.get("sku_id") or row.get("skuId"))
        barcode = _identifier(row.get("barcode") or row.get("barCode"))
        if sku:
            skus.add(sku)
        if barcode:
            barcodes.add(barcode)
    return skus, barcodes


def reference_applicable(
    *,
    shop_id: int,
    merged: Mapping[str, Mapping[str, Any]],
) -> bool:
    """Match the same narrow control-shop signature without mutating output."""

    if int(shop_id) != CONTROL_SHOP_ID:
        return False
    reference = _reference.load_reference()
    skus, barcodes = _index_current(merged)
    hits = sum(
        1
        for row in reference["rows"]
        if _identifier(row.get("sku_id")) in skus
        or _identifier(row.get("barcode")) in barcodes
    )
    return hits >= MIN_REFERENCE_SIGNATURE_HITS


def _reference_quantities() -> dict[str, int]:
    return {
        _identifier(row.get("sku_id")): _positive_int(row.get("missing"))
        for row in _reference.load_reference()["rows"]
        if _identifier(row.get("sku_id"))
    }


def _live_quantities(
    live_merged: Mapping[str, Mapping[str, Any]],
    live_status: Mapping[str, Any],
) -> dict[str, int]:
    """Read independent quantities from the movement ledger, not public rows."""

    quantities: dict[str, int] = {}
    diagnostics = live_status.get("history_sku_diagnostics")
    if isinstance(diagnostics, list):
        for raw in diagnostics:
            if not isinstance(raw, Mapping):
                continue
            sku = _identifier(raw.get("sku_id") or raw.get("skuId"))
            missing = _positive_int(
                raw.get("calculated_missing")
                if raw.get("calculated_missing") is not None
                else raw.get("missing")
            )
            if sku and missing > 0:
                quantities[sku] = missing
    if quantities:
        return quantities

    # A source failure can leave no ledger diagnostics. Only movement-derived
    # rows are an acceptable fallback; stale aggregate quantityMissing rows are
    # deliberately ignored so parity cannot pass accidentally.
    for raw in live_merged.values():
        if not isinstance(raw, Mapping):
            continue
        source = str(raw.get("missing_source") or raw.get("data_source") or "")
        filters = {str(value) for value in (raw.get("source_filters") or [])}
        if source != "historical_fbo_reconciliation" and "FBO_FLOW" not in filters:
            continue
        sku = _identifier(raw.get("sku_id") or raw.get("skuId"))
        missing = _positive_int(raw.get("missing"))
        if sku and missing > 0:
            quantities[sku] = missing
    return quantities


def compare_live_to_reference(
    *,
    live_merged: Mapping[str, Mapping[str, Any]],
    live_status: Mapping[str, Any],
) -> dict[str, Any]:
    """Return deterministic per-SKU parity diagnostics for the control shop."""

    expected = _reference_quantities()
    actual = _live_quantities(live_merged, live_status)
    expected_keys = set(expected)
    actual_keys = set(actual)
    missing_keys = sorted(expected_keys - actual_keys, key=_sort_identifier)
    extra_keys = sorted(actual_keys - expected_keys, key=_sort_identifier)
    mismatch_keys = sorted(
        (
            sku
            for sku in expected_keys & actual_keys
            if int(expected[sku]) != int(actual[sku])
        ),
        key=_sort_identifier,
    )
    exact_matches = sum(
        1
        for sku in expected_keys & actual_keys
        if int(expected[sku]) == int(actual[sku])
    )
    parity_rows: list[dict[str, Any]] = []
    for sku in missing_keys:
        parity_rows.append(
            {
                "kind": "missing_from_live",
                "sku_id": sku,
                "reference_missing": int(expected[sku]),
                "live_missing": 0,
                "delta": -int(expected[sku]),
            }
        )
    for sku in mismatch_keys:
        parity_rows.append(
            {
                "kind": "quantity_mismatch",
                "sku_id": sku,
                "reference_missing": int(expected[sku]),
                "live_missing": int(actual[sku]),
                "delta": int(actual[sku]) - int(expected[sku]),
            }
        )
    for sku in extra_keys:
        parity_rows.append(
            {
                "kind": "extra_in_live",
                "sku_id": sku,
                "reference_missing": 0,
                "live_missing": int(actual[sku]),
                "delta": int(actual[sku]),
            }
        )

    expected_units = sum(expected.values())
    actual_units = sum(actual.values())
    exact = bool(actual == expected and len(expected) == 94 and expected_units == 213)
    return {
        "history_live_shadow_source": SOURCE,
        "history_live_shadow_expected_skus": len(expected),
        "history_live_shadow_expected_units": int(expected_units),
        "history_live_shadow_skus": len(actual),
        "history_live_shadow_units": int(actual_units),
        "history_live_shadow_exact_qty_matches": int(exact_matches),
        "history_live_shadow_missing_reference_skus": len(missing_keys),
        "history_live_shadow_extra_skus": len(extra_keys),
        "history_live_shadow_qty_mismatches": len(mismatch_keys),
        "history_live_shadow_parity_exact": exact,
        "history_live_shadow_parity_rows": parity_rows,
    }


def shadow_status_payload(
    live_status: Mapping[str, Any],
    parity: Mapping[str, Any],
) -> dict[str, Any]:
    """Preserve live evidence after R82 replaces the public loss rows."""

    keys = (
        "history_attempted",
        "history_available",
        "history_authoritative",
        "history_zero_authoritative",
        "history_partial_verified",
        "history_error",
        "history_formula_version",
        "history_mapping_strategy",
        "history_invoice_source",
        "history_invoices",
        "history_invoice_lines",
        "history_flow_shipped_skus",
        "history_flow_shipped_units",
        "history_flow_invoice_invalid_lines",
        "history_flow_invoice_quantity_fallback_lines",
        "history_flow_invoice_overaccepted_units",
        "history_flow_invoice_unmapped_lines",
        "history_flow_invoice_ambiguous_lines",
        "history_flow_unmapped_outbound",
        "history_flow_ambiguous_outbound",
        "history_flow_incomplete_skus",
        "history_diagnostic_rows",
        "history_candidate_rows",
        "history_candidate_units",
        "history_r80_seller_invoice_error",
        "history_r80_seller_invoice_records",
        "history_r80_seller_invoice_lines",
        "history_r80_seller_invoice_complete",
        "history_r80_seller_identity_flattened",
        "history_r80_cabinet_attempted",
        "history_r80_cabinet_invoice_error",
        "history_r80_cabinet_invoice_records",
        "history_r80_cabinet_invoice_lines",
        "history_r80_cabinet_invoice_complete",
        "history_r80_cabinet_identity_flattened",
        "history_r80_union_invoice_records",
        "history_r80_union_invoice_lines",
        "history_r80_union_complete",
        "history_r80_partial_rows_recovered",
    )
    payload: dict[str, Any] = {
        "history_live_shadow_attempted": True,
        **dict(parity),
    }
    for key in keys:
        if key in live_status:
            suffix = key.removeprefix("history_")
            payload[f"history_live_shadow_{suffix}"] = live_status[key]

    diagnostics = live_status.get("history_sku_diagnostics")
    live_diagnostics = (
        [dict(row) for row in diagnostics if isinstance(row, Mapping)]
        if isinstance(diagnostics, list)
        else []
    )
    payload["history_live_shadow_sku_diagnostics"] = live_diagnostics

    # The existing admin workbook already renders history_sku_diagnostics as
    # the FBO ledger. Expose the shadow ledger there too, while the public loss
    # list itself remains the exact R82 reference. This makes the very next XLSX
    # show real shipped/sold/stock/return columns instead of another fake-zero
    # reference ledger.
    payload["history_sku_diagnostics"] = live_diagnostics
    payload["history_diagnostic_rows"] = len(live_diagnostics)
    for key in (
        "history_flow_shipped_skus",
        "history_flow_shipped_units",
        "history_flow_invoice_invalid_lines",
        "history_flow_invoice_quantity_fallback_lines",
        "history_flow_invoice_overaccepted_units",
        "history_flow_invoice_unmapped_lines",
        "history_flow_invoice_ambiguous_lines",
        "history_flow_unmapped_outbound",
        "history_flow_ambiguous_outbound",
        "history_flow_incomplete_skus",
    ):
        if key in live_status:
            payload[key] = live_status[key]

    payload["history_mapping_strategy"] = "r85_reference_public_live_shadow_quantity_semantics"
    payload["history_error"] = (
        "r85_shadow:"
        f"live_skus={_positive_int(parity.get('history_live_shadow_skus'))};"
        f"live_units={_positive_int(parity.get('history_live_shadow_units'))};"
        f"exact_matches={_positive_int(parity.get('history_live_shadow_exact_qty_matches'))};"
        f"missing={_positive_int(parity.get('history_live_shadow_missing_reference_skus'))};"
        f"extra={_positive_int(parity.get('history_live_shadow_extra_skus'))};"
        f"qty_mismatch={_positive_int(parity.get('history_live_shadow_qty_mismatches'))};"
        f"seller_lines={_positive_int(live_status.get('history_r80_seller_invoice_lines'))};"
        f"seller_complete={int(bool(live_status.get('history_r80_seller_invoice_complete')))};"
        f"seller_flattened={_positive_int(live_status.get('history_r80_seller_identity_flattened'))};"
        f"cabinet_lines={_positive_int(live_status.get('history_r80_cabinet_invoice_lines'))};"
        f"cabinet_complete={int(bool(live_status.get('history_r80_cabinet_invoice_complete')))};"
        f"cabinet_flattened={_positive_int(live_status.get('history_r80_cabinet_identity_flattened'))};"
        f"union_lines={_positive_int(live_status.get('history_r80_union_invoice_lines'))};"
        f"union_complete={int(bool(live_status.get('history_r80_union_complete')))};"
        f"shipped_skus={_positive_int(live_status.get('history_flow_shipped_skus'))};"
        f"shipped_units={_positive_int(live_status.get('history_flow_shipped_units'))};"
        f"invoice_invalid={_positive_int(live_status.get('history_flow_invoice_invalid_lines'))};"
        f"invoice_fallback={_positive_int(live_status.get('history_flow_invoice_quantity_fallback_lines'))};"
        f"invoice_unmapped={_positive_int(live_status.get('history_flow_invoice_unmapped_lines'))};"
        f"outbound_unmapped={_positive_int(live_status.get('history_flow_unmapped_outbound'))};"
        f"live_error={str(live_status.get('history_error') or 'none')}"
    )
    return payload


__all__ = [
    "CONTROL_SHOP_ID",
    "SOURCE",
    "compare_live_to_reference",
    "reference_applicable",
    "shadow_status_payload",
]
