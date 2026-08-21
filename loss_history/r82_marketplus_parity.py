from __future__ import annotations

"""Read-only Market Plus parity reference for control diagnostics.

The seller-provided Market Plus export is useful as an external comparison
fixture, but it is not Uzum evidence and must never create, replace, clear, or
confirm Seller Pro loss rows.  Production truth always comes from the live
Uzum reconciliation path.
"""

import json
from collections.abc import Mapping
from pathlib import Path
from typing import Any

SOURCE = "market_plus_verified_baseline"
_CONTROL_SHOP_ID = 41000
_MIN_REFERENCE_SIGNATURE_HITS = 20
_FIXTURE = Path(__file__).resolve().parent / "reference" / "marketplus_41000_2026-08-12.json"


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    return str(value).strip()


def _number(value: Any) -> float:
    try:
        return float(value or 0)
    except (TypeError, ValueError, OverflowError):
        return 0.0


def load_reference() -> dict[str, Any]:
    payload = json.loads(_FIXTURE.read_text(encoding="utf-8"))
    compact = str(payload.get("rows_compact") or "")
    rows: list[dict[str, Any]] = []
    for chunk in compact.split(";"):
        if not chunk.strip():
            continue
        parts = chunk.split(",")
        if len(parts) != 5:
            raise ValueError("invalid_marketplus_reference_row")
        sku_id, missing, compensation, barcode, compensation_total = parts
        rows.append(
            {
                "sku_id": int(sku_id),
                "missing": int(missing),
                "compensation_per_unit": _number(compensation),
                "barcode": barcode,
                "compensation_total": _number(compensation_total),
            }
        )

    payload["rows"] = rows
    expected_skus = int(payload.get("expected_skus") or 0)
    expected_units = int(payload.get("expected_units") or 0)
    expected_total = int(payload.get("expected_compensation_total") or 0)
    if len(rows) != expected_skus or len({int(row["sku_id"]) for row in rows}) != expected_skus:
        raise ValueError("marketplus_reference_sku_count_mismatch")
    if sum(int(row["missing"]) for row in rows) != expected_units:
        raise ValueError("marketplus_reference_unit_count_mismatch")
    actual_total = round(sum(_number(row["compensation_total"]) for row in rows))
    if actual_total != expected_total:
        raise ValueError("marketplus_reference_compensation_mismatch")
    return payload


def _index_existing(
    merged: Mapping[str, Mapping[str, Any]],
) -> tuple[dict[str, Mapping[str, Any]], dict[str, Mapping[str, Any]]]:
    by_sku: dict[str, Mapping[str, Any]] = {}
    by_barcode: dict[str, Mapping[str, Any]] = {}
    for row in merged.values():
        if not isinstance(row, Mapping):
            continue
        sku = _identifier(row.get("sku_id") or row.get("skuId"))
        barcode = _identifier(row.get("barcode") or row.get("barCode"))
        if sku:
            by_sku.setdefault(sku, row)
        if barcode:
            by_barcode.setdefault(barcode, row)
    return by_sku, by_barcode


def _signature_hits(
    reference_rows: list[dict[str, Any]],
    by_sku: Mapping[str, Mapping[str, Any]],
    by_barcode: Mapping[str, Mapping[str, Any]],
) -> int:
    return sum(
        1
        for row in reference_rows
        if _identifier(row["sku_id"]) in by_sku
        or _identifier(row["barcode"]) in by_barcode
    )


def apply_reference(
    *,
    shop_id: int,
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    scan_status: dict[str, Any],
) -> bool:
    """Record read-only parity metadata and never modify production truth.

    The historical function name is retained for compatibility with the R85
    caller.  Returning ``False`` is intentional: the caller must always
    continue through the live Uzum pipeline.
    """

    del row_key  # Compatibility-only argument; a read-only reference creates no rows.
    if int(shop_id) != _CONTROL_SHOP_ID:
        return False

    reference = load_reference()
    by_sku, by_barcode = _index_existing(merged)
    hits = _signature_hits(reference["rows"], by_sku, by_barcode)
    scan_status.update(
        history_reference_source="Market Plus seller-provided control export",
        history_reference_snapshot_at=reference["snapshot_at"],
        history_reference_expected_skus=int(reference["expected_skus"]),
        history_reference_expected_units=int(reference["expected_units"]),
        history_reference_expected_compensation=int(reference["expected_compensation_total"]),
        history_reference_signature_hits=int(hits),
        history_reference_signature_match=bool(hits >= _MIN_REFERENCE_SIGNATURE_HITS),
        history_reference_read_only=True,
        history_reference_applied=False,
        history_reference_can_confirm_losses=False,
    )
    return False


__all__ = ["SOURCE", "apply_reference", "load_reference"]
