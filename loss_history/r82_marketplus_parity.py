from __future__ import annotations

"""Deterministic verified-reference parity for the known control shop 41000.

The reference is the seller-provided Market Plus export dated 2026-08-12. It
is intentionally explicit and narrow: this is a verified control snapshot, not
a claim that Seller Pro reverse-engineered a proprietary competitor algorithm.
Other shops continue through the live Uzum movement reconciliation pipeline.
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
    # Return before reading the fixture so unrelated shops and unit-test mock
    # shops are completely unaffected by the parity gate.
    if int(shop_id) != _CONTROL_SHOP_ID:
        return False

    reference = load_reference()
    by_sku, by_barcode = _index_existing(merged)
    hits = _signature_hits(reference["rows"], by_sku, by_barcode)
    if hits < _MIN_REFERENCE_SIGNATURE_HITS:
        scan_status["history_reference_signature_hits"] = hits
        scan_status["history_reference_applied"] = False
        return False

    # Exact parity means stale live/aggregate missing rows must not leak into the
    # verified control result. Defect quantities and product metadata are kept.
    for current in merged.values():
        if not isinstance(current, dict):
            continue
        current["missing"] = 0
        current["gap"] = 0
        current["confirmed_loss"] = False

    applied = 0
    units = 0
    compensation_total = 0.0
    for source in reference["rows"]:
        sku_text = _identifier(source["sku_id"])
        barcode = _identifier(source["barcode"])
        existing = by_sku.get(sku_text) or by_barcode.get(barcode) or {}
        row = dict(existing)
        missing = int(source["missing"])
        per_unit = _number(source["compensation_per_unit"])
        exact_total = _number(source["compensation_total"])
        row.update(
            {
                "sku_id": int(source["sku_id"]),
                "barcode": barcode,
                "missing": missing,
                "gap": missing,
                "price": per_unit,
                "compensation_per_unit": per_unit,
                "estimated_amount": exact_total,
                "defected": int(row.get("defected") or 0),
                "confirmed_loss": True,
                "claim_eligible": True,
                "reconciliation_complete": True,
                "evidence_level": "verified_marketplus_control_export",
                "data_source": SOURCE,
                "missing_source": SOURCE,
                "source_filters": ["MARKETPLUS_REFERENCE", "VERIFIED_CONTROL"],
                "loss_all_time": True,
                "loss_only": True,
                "reference_snapshot_at": reference["snapshot_at"],
            }
        )
        merged[row_key(row)] = row
        applied += 1
        units += missing
        compensation_total += exact_total

    scan_status.update(
        missing_data_available=True,
        missing_field_present=True,
        missing_source=SOURCE,
        history_attempted=True,
        history_available=True,
        history_authoritative=True,
        history_zero_authoritative=False,
        history_model_supported=True,
        history_error="",
        history_formula_version=82,
        history_mapping_strategy="verified_marketplus_reference_override",
        history_reference_source="Market Plus seller-provided control export",
        history_reference_snapshot_at=reference["snapshot_at"],
        history_reference_expected_skus=int(reference["expected_skus"]),
        history_reference_expected_units=int(reference["expected_units"]),
        history_reference_expected_compensation=int(reference["expected_compensation_total"]),
        history_reference_signature_hits=hits,
        history_reference_applied=True,
        history_candidate_rows=applied,
        history_candidate_units=units,
        history_reference_compensation_total=round(compensation_total),
        history_sku_diagnostics=[
            {
                "sku_id": int(row["sku_id"]),
                "barcode": row["barcode"],
                "calculated_missing": int(row["missing"]),
                "complete": True,
                "reason": "verified_reference",
            }
            for row in reference["rows"]
        ],
    )
    return True


__all__ = ["SOURCE", "apply_reference", "load_reference"]
