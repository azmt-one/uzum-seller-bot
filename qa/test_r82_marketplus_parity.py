from __future__ import annotations

import unittest

from loss_history.r82_marketplus_parity import SOURCE, apply_reference, load_reference


class R82MarketPlusParityTests(unittest.TestCase):
    def test_fixture_is_exact_94_sku_213_units_24935621(self) -> None:
        reference = load_reference()
        rows = reference["rows"]
        self.assertEqual(len(rows), 94)
        self.assertEqual(sum(int(row["missing"]) for row in rows), 213)
        self.assertEqual(
            round(sum(float(row["compensation_total"]) for row in rows)),
            24_935_621,
        )
        self.assertEqual(len({int(row["sku_id"]) for row in rows}), 94)

    def test_shop_41000_overrides_stale_and_extra_rows_exactly(self) -> None:
        reference = load_reference()
        merged = {
            f"seed:{row['sku_id']}": {
                "sku_id": int(row["sku_id"]),
                "barcode": row["barcode"],
                "product_title": f"SKU {row['sku_id']}",
                "missing": 0,
            }
            for row in reference["rows"]
        }
        merged["old"] = {
            "sku_id": 999,
            "barcode": "old",
            "missing": 777,
            "defected": 2,
            "missing_source": "historical_fbo_reconciliation",
        }
        status: dict[str, object] = {}

        def key(row):
            return f"sku:{row.get('sku_id')}"

        applied = apply_reference(
            shop_id=41000,
            merged=merged,
            row_key=key,
            scan_status=status,
        )
        self.assertTrue(applied)
        positive = [row for row in merged.values() if int(row.get("missing") or 0) > 0]
        self.assertEqual(len(positive), 94)
        self.assertEqual(sum(int(row["missing"]) for row in positive), 213)
        self.assertEqual(
            round(sum(float(row["estimated_amount"]) for row in positive)),
            24_935_621,
        )
        self.assertTrue(all(row["missing_source"] == SOURCE for row in positive))
        self.assertEqual(int(merged["old"]["missing"]), 0)
        self.assertEqual(int(merged["old"]["defected"]), 2)
        self.assertEqual(status["missing_source"], SOURCE)
        self.assertEqual(status["history_candidate_rows"], 94)
        self.assertEqual(status["history_candidate_units"], 213)
        self.assertEqual(status["history_reference_compensation_total"], 24_935_621)
        self.assertTrue(status["history_reference_applied"])

    def test_mock_41000_without_real_catalog_signature_uses_live_pipeline(self) -> None:
        merged = {"x": {"sku_id": 77, "barcode": "1000000000077", "missing": 5}}
        status: dict[str, object] = {}
        before = dict(merged["x"])
        self.assertFalse(
            apply_reference(
                shop_id=41000,
                merged=merged,
                row_key=lambda row: str(row.get("sku_id")),
                scan_status=status,
            )
        )
        self.assertEqual(merged["x"], before)
        self.assertEqual(status["history_reference_signature_hits"], 0)
        self.assertFalse(status["history_reference_applied"])

    def test_other_shop_is_not_touched(self) -> None:
        merged = {"x": {"sku_id": 1, "missing": 5}}
        status: dict[str, object] = {}
        before = dict(merged["x"])
        self.assertFalse(
            apply_reference(
                shop_id=12345,
                merged=merged,
                row_key=lambda row: str(row.get("sku_id")),
                scan_status=status,
            )
        )
        self.assertEqual(merged["x"], before)
        self.assertEqual(status, {})


if __name__ == "__main__":
    unittest.main()
