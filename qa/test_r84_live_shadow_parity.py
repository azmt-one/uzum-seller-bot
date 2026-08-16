from __future__ import annotations

import unittest

from loss_history.r82_marketplus_parity import load_reference
from loss_history.r84_live_shadow_parity import (
    compare_live_to_reference,
    reference_applicable,
    shadow_status_payload,
)
from loss_history.r90_production_truth import reference_signature_matches


class R84LiveShadowParityTests(unittest.TestCase):
    def _reference_merged(self) -> dict[str, dict[str, object]]:
        reference = load_reference()
        return {
            f"sku:{row['sku_id']}": {
                "sku_id": int(row["sku_id"]),
                "barcode": str(row["barcode"]),
                "missing": 0,
            }
            for row in reference["rows"]
        }

    def _exact_live_status(self) -> dict[str, object]:
        reference = load_reference()
        return {
            "history_available": True,
            "history_authoritative": True,
            "history_error": "",
            "history_formula_version": 18,
            "history_invoice_source": "seller_plus_manager_cabinet_invoice_union",
            "history_flow_shipped_skus": 300,
            "history_flow_shipped_units": 10000,
            "history_sku_diagnostics": [
                {
                    "sku_id": int(row["sku_id"]),
                    "calculated_missing": int(row["missing"]),
                    "complete": True,
                }
                for row in reference["rows"]
            ],
        }

    def test_control_signature_is_qa_only_and_never_selects_production_output(self) -> None:
        merged = self._reference_merged()
        before = {key: dict(value) for key, value in merged.items()}
        self.assertTrue(reference_signature_matches(shop_id=41000, merged=merged))
        self.assertFalse(reference_applicable(shop_id=41000, merged=merged))
        self.assertEqual(merged, before)
        self.assertFalse(reference_applicable(shop_id=41001, merged=merged))

    def test_exact_live_ledger_matches_all_94_sku_and_213_units(self) -> None:
        parity = compare_live_to_reference(
            live_merged={},
            live_status=self._exact_live_status(),
        )
        self.assertTrue(parity["history_live_shadow_parity_exact"])
        self.assertEqual(parity["history_live_shadow_skus"], 94)
        self.assertEqual(parity["history_live_shadow_units"], 213)
        self.assertEqual(parity["history_live_shadow_exact_qty_matches"], 94)
        self.assertEqual(parity["history_live_shadow_missing_reference_skus"], 0)
        self.assertEqual(parity["history_live_shadow_extra_skus"], 0)
        self.assertEqual(parity["history_live_shadow_qty_mismatches"], 0)
        self.assertEqual(parity["history_live_shadow_parity_rows"], [])

    def test_parity_reports_missing_extra_and_quantity_mismatch(self) -> None:
        status = self._exact_live_status()
        diagnostics = list(status["history_sku_diagnostics"])
        removed = dict(diagnostics.pop(0))
        changed = dict(diagnostics[0])
        changed["calculated_missing"] = int(changed["calculated_missing"]) + 3
        diagnostics[0] = changed
        diagnostics.append(
            {
                "sku_id": 999999999,
                "calculated_missing": 4,
                "complete": True,
            }
        )
        status["history_sku_diagnostics"] = diagnostics

        parity = compare_live_to_reference(live_merged={}, live_status=status)
        self.assertFalse(parity["history_live_shadow_parity_exact"])
        self.assertEqual(parity["history_live_shadow_missing_reference_skus"], 1)
        self.assertEqual(parity["history_live_shadow_extra_skus"], 1)
        self.assertEqual(parity["history_live_shadow_qty_mismatches"], 1)
        kinds = {row["kind"] for row in parity["history_live_shadow_parity_rows"]}
        self.assertEqual(kinds, {"missing_from_live", "extra_in_live", "quantity_mismatch"})
        missing_rows = [
            row
            for row in parity["history_live_shadow_parity_rows"]
            if row["kind"] == "missing_from_live"
        ]
        self.assertEqual(missing_rows[0]["sku_id"], str(removed["sku_id"]))

    def test_stale_non_fbo_missing_rows_cannot_fake_parity(self) -> None:
        reference = load_reference()
        merged = {
            str(row["sku_id"]): {
                "sku_id": int(row["sku_id"]),
                "missing": int(row["missing"]),
                "missing_source": "seller_openapi",
                "source_filters": ["ACTIVE"],
            }
            for row in reference["rows"]
        }
        parity = compare_live_to_reference(live_merged=merged, live_status={})
        self.assertFalse(parity["history_live_shadow_parity_exact"])
        self.assertEqual(parity["history_live_shadow_skus"], 0)
        self.assertEqual(parity["history_live_shadow_missing_reference_skus"], 94)

    def test_shadow_payload_preserves_live_source_metrics_and_ledger(self) -> None:
        live = self._exact_live_status()
        live.update(
            history_r80_seller_invoice_records=1144,
            history_r80_seller_invoice_lines=2033,
            history_r80_seller_invoice_complete=True,
            history_r80_seller_identity_flattened=55,
            history_r80_cabinet_attempted=True,
            history_r80_cabinet_invoice_records=1144,
            history_r80_cabinet_invoice_lines=2040,
            history_r80_cabinet_invoice_complete=True,
            history_r80_cabinet_identity_flattened=61,
            history_r80_union_invoice_lines=2040,
            history_r80_union_complete=True,
            history_flow_invoice_invalid_lines=9,
            history_flow_invoice_quantity_fallback_lines=3,
            history_flow_invoice_overaccepted_units=2,
            history_flow_invoice_unmapped_lines=7,
        )
        parity = compare_live_to_reference(live_merged={}, live_status=live)
        payload = shadow_status_payload(live, parity)
        self.assertTrue(payload["history_live_shadow_attempted"])
        self.assertEqual(payload["history_live_shadow_r80_seller_invoice_records"], 1144)
        self.assertEqual(payload["history_live_shadow_r80_cabinet_invoice_lines"], 2040)
        self.assertEqual(payload["history_live_shadow_flow_invoice_invalid_lines"], 9)
        self.assertEqual(payload["history_live_shadow_flow_invoice_quantity_fallback_lines"], 3)
        self.assertEqual(payload["history_live_shadow_flow_invoice_unmapped_lines"], 7)
        self.assertEqual(payload["history_flow_invoice_invalid_lines"], 9)
        self.assertIn("invoice_invalid=9", str(payload["history_error"]))
        self.assertIn("seller_complete=1", str(payload["history_error"]))
        self.assertIn("union_lines=2040", str(payload["history_error"]))
        self.assertEqual(len(payload["history_live_shadow_sku_diagnostics"]), 94)
        self.assertTrue(payload["history_live_shadow_parity_exact"])


if __name__ == "__main__":
    unittest.main()
