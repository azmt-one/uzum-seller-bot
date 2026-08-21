from __future__ import annotations

import copy
import unittest

from loss_history.r82_marketplus_parity import apply_reference, load_reference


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

    def test_shop_41000_reference_is_read_only_even_with_full_signature(self) -> None:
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
            "confirmed_loss": False,
        }
        before = copy.deepcopy(merged)
        status: dict[str, object] = {}

        applied = apply_reference(
            shop_id=41000,
            merged=merged,
            row_key=lambda row: f"sku:{row.get('sku_id')}",
            scan_status=status,
        )

        self.assertFalse(applied)
        self.assertEqual(merged, before)
        self.assertEqual(status["history_reference_signature_hits"], 94)
        self.assertTrue(status["history_reference_signature_match"])
        self.assertTrue(status["history_reference_read_only"])
        self.assertFalse(status["history_reference_applied"])
        self.assertFalse(status["history_reference_can_confirm_losses"])
        self.assertEqual(status["history_reference_expected_skus"], 94)
        self.assertEqual(status["history_reference_expected_units"], 213)
        self.assertEqual(status["history_reference_expected_compensation"], 24_935_621)
        self.assertNotIn("missing_source", status)
        self.assertNotIn("history_authoritative", status)
        self.assertNotIn("history_candidate_rows", status)
        self.assertNotIn("history_candidate_units", status)

    def test_mock_41000_without_real_catalog_signature_is_read_only(self) -> None:
        merged = {"x": {"sku_id": 77, "barcode": "1000000000077", "missing": 5}}
        status: dict[str, object] = {}
        before = copy.deepcopy(merged)
        self.assertFalse(
            apply_reference(
                shop_id=41000,
                merged=merged,
                row_key=lambda row: str(row.get("sku_id")),
                scan_status=status,
            )
        )
        self.assertEqual(merged, before)
        self.assertEqual(status["history_reference_signature_hits"], 0)
        self.assertFalse(status["history_reference_signature_match"])
        self.assertTrue(status["history_reference_read_only"])
        self.assertFalse(status["history_reference_applied"])
        self.assertFalse(status["history_reference_can_confirm_losses"])

    def test_other_shop_is_not_touched(self) -> None:
        merged = {"x": {"sku_id": 1, "missing": 5}}
        status: dict[str, object] = {}
        before = copy.deepcopy(merged)
        self.assertFalse(
            apply_reference(
                shop_id=12345,
                merged=merged,
                row_key=lambda row: str(row.get("sku_id")),
                scan_status=status,
            )
        )
        self.assertEqual(merged, before)
        self.assertEqual(status, {})


if __name__ == "__main__":
    unittest.main()
