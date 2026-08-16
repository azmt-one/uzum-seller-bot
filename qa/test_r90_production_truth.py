from __future__ import annotations

import unittest

import admin_loss_diagnostics as admin_diagnostics
from loss_history import r90_production_truth as r90
from loss_history.r82_marketplus_parity import load_reference


class R90ProductionTruthTests(unittest.TestCase):
    def _reference_merged(self) -> dict[str, dict[str, object]]:
        return {
            f"sku:{row['sku_id']}": {
                "sku_id": int(row["sku_id"]),
                "barcode": str(row["barcode"]),
                "missing": 0,
            }
            for row in load_reference()["rows"]
        }

    def test_marketplus_signature_remains_qa_only_never_production_gate(self) -> None:
        merged = self._reference_merged()
        before = {key: dict(value) for key, value in merged.items()}
        self.assertTrue(r90.reference_signature_matches(shop_id=41000, merged=merged))
        self.assertFalse(
            r90.production_reference_applicable(shop_id=41000, merged=merged)
        )
        self.assertEqual(merged, before)

    def test_partial_historical_row_is_removed_and_direct_row_restored(self) -> None:
        before = {
            "sku:77": {
                "sku_id": 77,
                "barcode": "1000000000077",
                "missing": 0,
                "missing_source": "seller_openapi",
            }
        }
        merged = {
            "sku:77": {
                "sku_id": 77,
                "barcode": "1000000000077",
                "missing": 2,
                "missing_source": "historical_fbo_reconciliation",
                "claim_eligible": False,
                "reconciliation_complete": False,
                "evidence_level": "fbo_movement_partial_mapping",
                "source_filters": ["HISTORICAL_FBO", "FBO_FLOW", "R80_PARTIAL"],
            }
        }
        candidates = r90._remove_partial_public_rows(merged=merged, before=before)
        self.assertEqual(len(candidates), 1)
        self.assertEqual(candidates[0]["missing"], 2)
        self.assertEqual(merged["sku:77"]["missing"], 0)
        self.assertEqual(merged["sku:77"]["missing_source"], "seller_openapi")

    def test_admin_never_confirms_reference_or_partial_historical_rows(self) -> None:
        r90._install_admin_truth_guard()
        base = {
            "history_model_supported": True,
            "history_sources_loaded": True,
            "history_formula_version": 24,
            "history_available": True,
        }
        self.assertFalse(
            admin_diagnostics._trusted_positive_missing_source(
                "market_plus_verified_baseline",
                {**base, "history_authoritative": True, "history_reference_applied": True},
            )
        )
        self.assertFalse(
            admin_diagnostics._trusted_positive_missing_source(
                "historical_fbo_reconciliation",
                {
                    **base,
                    "history_authoritative": False,
                    "history_partial_verified": True,
                },
            )
        )
        self.assertTrue(
            admin_diagnostics._trusted_positive_missing_source(
                "historical_fbo_reconciliation",
                {
                    **base,
                    "history_authoritative": True,
                    "history_partial_verified": False,
                },
            )
        )


class R90MergeFlowTests(unittest.IsolatedAsyncioTestCase):
    async def _call(self, *, merged, status):
        return await r90.merge_flow_report(
            object(),
            object(),
            object(),
            object(),
            object(),
            object(),
            object(),
            object(),
            None,
            41000,
            [],
            status,
            merged,
            lambda row: str(row.get("sku_id")),
            successful_filters=3,
            total_filters=3,
            unavailable_filters=[],
        )

    async def test_partial_result_stays_in_diagnostics_but_not_public_rows(self) -> None:
        original = r90._ORIGINAL_MERGE_FLOW

        async def fake_original(*args, **kwargs):
            scan_status = args[11]
            merged = args[12]
            scan_status.update(
                history_available=True,
                history_authoritative=False,
                history_zero_authoritative=False,
                history_partial_verified=True,
                history_error="flow_mapping_incomplete_partial_rows",
                history_flow_invoice_unmapped_lines=2,
                history_flow_unmapped_outbound=43,
            )
            merged["sku:77"] = {
                "sku_id": 77,
                "barcode": "1000000000077",
                "missing": 2,
                "missing_source": "historical_fbo_reconciliation",
                "claim_eligible": False,
                "reconciliation_complete": False,
                "evidence_level": "fbo_movement_partial_mapping",
                "source_filters": ["HISTORICAL_FBO", "FBO_FLOW", "R80_PARTIAL"],
            }
            return []

        r90._ORIGINAL_MERGE_FLOW = fake_original
        try:
            merged = {
                "sku:77": {
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "missing": 0,
                    "missing_source": "seller_openapi",
                }
            }
            status = {
                "missing_data_available": True,
                "missing_source": "seller_openapi",
            }
            await self._call(merged=merged, status=status)
        finally:
            r90._ORIGINAL_MERGE_FLOW = original

        self.assertEqual(merged["sku:77"]["missing"], 0)
        self.assertEqual(status["history_partial_candidate_rows"], 1)
        self.assertEqual(status["history_partial_candidate_units"], 2)
        self.assertEqual(status["history_public_partial_rows_blocked"], 1)
        self.assertFalse(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "unavailable")
        self.assertFalse(status["history_reference_applied"])
        self.assertEqual(status["history_reference_mode"], r90.REFERENCE_MODE)

    async def test_direct_positive_survives_when_historical_scope_is_partial(self) -> None:
        original = r90._ORIGINAL_MERGE_FLOW

        async def fake_original(*args, **kwargs):
            scan_status = args[11]
            merged = args[12]
            scan_status.update(
                history_available=True,
                history_authoritative=False,
                history_zero_authoritative=False,
                history_partial_verified=True,
                history_error="flow_mapping_incomplete_partial_rows",
            )
            merged["sku:88"] = {
                "sku_id": 88,
                "missing": 3,
                "missing_source": "historical_fbo_reconciliation",
                "claim_eligible": False,
                "reconciliation_complete": False,
                "source_filters": ["R80_PARTIAL"],
            }
            return []

        r90._ORIGINAL_MERGE_FLOW = fake_original
        try:
            merged = {
                "sku:77": {
                    "sku_id": 77,
                    "missing": 1,
                    "missing_source": "seller_openapi",
                }
            }
            status = {
                "missing_data_available": True,
                "missing_source": "seller_openapi",
            }
            await self._call(merged=merged, status=status)
        finally:
            r90._ORIGINAL_MERGE_FLOW = original

        self.assertEqual(merged["sku:77"]["missing"], 1)
        self.assertNotIn("sku:88", merged)
        self.assertTrue(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "seller_openapi")

    async def test_authoritative_historical_result_remains_public(self) -> None:
        original = r90._ORIGINAL_MERGE_FLOW

        async def fake_original(*args, **kwargs):
            scan_status = args[11]
            merged = args[12]
            scan_status.update(
                history_available=True,
                history_authoritative=True,
                history_zero_authoritative=True,
                history_partial_verified=False,
                history_error="",
            )
            merged["sku:77"] = {
                "sku_id": 77,
                "missing": 2,
                "missing_source": "historical_fbo_reconciliation",
                "claim_eligible": True,
                "reconciliation_complete": True,
                "source_filters": ["FBO_FLOW", "R89"],
            }
            return []

        r90._ORIGINAL_MERGE_FLOW = fake_original
        try:
            merged: dict[str, dict[str, object]] = {}
            status: dict[str, object] = {}
            await self._call(merged=merged, status=status)
        finally:
            r90._ORIGINAL_MERGE_FLOW = original

        self.assertEqual(merged["sku:77"]["missing"], 2)
        self.assertTrue(status["history_authoritative"])
        self.assertEqual(status["history_public_result_policy"], r90.PUBLIC_POLICY)


if __name__ == "__main__":
    unittest.main()
