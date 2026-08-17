from __future__ import annotations

import unittest

import admin_loss_diagnostics as admin_diagnostics
from loss_history import r92_invoice_only_lower_bound as r92


class R92SafetyRuleTests(unittest.TestCase):
    def _status(self, **overrides):
        status = {
            "history_partial_verified": True,
            "history_authoritative": False,
            "history_sources_loaded": True,
            "history_catalog_complete": True,
            "history_error": "flow_mapping_incomplete_partial_rows",
            "history_flow_invoice_unmapped_lines": 6,
            "history_flow_invoice_ambiguous_lines": 0,
            "history_flow_unmapped_outbound": 0,
            "history_flow_ambiguous_outbound": 0,
            "history_flow_invoice_invalid_lines": 0,
            "history_flow_invoice_quantity_fallback_lines": 0,
            "history_flow_incomplete_skus": 0,
            "history_partial_candidate_rows_data": [
                {
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "missing": 2,
                    "missing_source": "historical_fbo_reconciliation",
                    "claim_eligible": False,
                    "reconciliation_complete": False,
                    "source_filters": ["HISTORICAL_FBO", "FBO_FLOW", "R80_PARTIAL"],
                }
            ],
        }
        status.update(overrides)
        return status

    def test_invoice_only_mapping_gap_is_monotone_lower_bound(self) -> None:
        self.assertTrue(r92.invoice_only_lower_bound_safe(self._status()))

    def test_unmapped_outbound_blocks_publication(self) -> None:
        self.assertFalse(
            r92.invoice_only_lower_bound_safe(
                self._status(history_flow_unmapped_outbound=1)
            )
        )

    def test_ambiguous_outbound_blocks_publication(self) -> None:
        self.assertFalse(
            r92.invoice_only_lower_bound_safe(
                self._status(history_flow_ambiguous_outbound=1)
            )
        )

    def test_invalid_invoice_quantity_is_still_additive_only(self) -> None:
        self.assertTrue(
            r92.invoice_only_lower_bound_safe(
                self._status(
                    history_flow_invoice_unmapped_lines=0,
                    history_flow_invoice_invalid_lines=1,
                )
            )
        )

    def test_invoice_quantity_fallback_is_still_additive_only(self) -> None:
        self.assertTrue(
            r92.invoice_only_lower_bound_safe(
                self._status(
                    history_flow_invoice_unmapped_lines=0,
                    history_flow_invoice_quantity_fallback_lines=1,
                )
            )
        )

    def test_incomplete_sku_balance_blocks_publication(self) -> None:
        self.assertFalse(
            r92.invoice_only_lower_bound_safe(
                self._status(history_flow_incomplete_skus=1)
            )
        )

    def test_incomplete_source_or_catalog_blocks_publication(self) -> None:
        self.assertFalse(
            r92.invoice_only_lower_bound_safe(
                self._status(history_sources_loaded=False)
            )
        )
        self.assertFalse(
            r92.invoice_only_lower_bound_safe(
                self._status(history_catalog_complete=False)
            )
        )


class R92MergeFlowTests(unittest.IsolatedAsyncioTestCase):
    def _status(self, *, outbound: int = 0):
        return {
            "history_partial_verified": True,
            "history_authoritative": False,
            "history_zero_authoritative": False,
            "history_sources_loaded": True,
            "history_catalog_complete": True,
            "history_error": "flow_mapping_incomplete_partial_rows",
            "history_flow_invoice_unmapped_lines": 6,
            "history_flow_invoice_ambiguous_lines": 0,
            "history_flow_unmapped_outbound": outbound,
            "history_flow_ambiguous_outbound": 0,
            "history_flow_invoice_invalid_lines": 0,
            "history_flow_invoice_quantity_fallback_lines": 0,
            "history_flow_incomplete_skus": 0,
            "history_partial_candidate_rows_data": [
                {
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "missing": 2,
                    "gap": 2,
                    "missing_source": "historical_fbo_reconciliation",
                    "data_source": "historical_fbo_reconciliation",
                    "claim_eligible": False,
                    "reconciliation_complete": False,
                    "source_filters": ["HISTORICAL_FBO", "FBO_FLOW", "R80_PARTIAL"],
                }
            ],
            "history_public_partial_rows_blocked": 1,
            "missing_data_available": False,
            "missing_source": "unavailable",
        }

    async def _call(self, status, merged):
        return await r92.merge_flow_report(
            object(),
            object(),
            object(),
            object(),
            object(),
            object(),
            object(),
            object(),
            None,
            58524,
            [],
            status,
            merged,
            lambda row: f"sku:{row.get('sku_id')}",
            successful_filters=3,
            total_filters=3,
            unavailable_filters=[],
        )

    async def test_invoice_only_partial_rows_are_published_as_minimum(self) -> None:
        original = r92._ORIGINAL_MERGE_FLOW

        async def fake_original(*args, **kwargs):
            return []

        r92._ORIGINAL_MERGE_FLOW = fake_original
        try:
            status = self._status()
            merged = {}
            await self._call(status, merged)
        finally:
            r92._ORIGINAL_MERGE_FLOW = original

        row = merged["sku:77"]
        self.assertEqual(row["missing"], 2)
        self.assertEqual(row["missing_source"], r92.LOWER_BOUND_SOURCE)
        self.assertTrue(row["verified_lower_bound"])
        self.assertFalse(row["claim_eligible"])
        self.assertFalse(row["reconciliation_complete"])
        self.assertTrue(status["missing_data_available"])
        self.assertEqual(status["missing_source"], r92.LOWER_BOUND_SOURCE)
        self.assertTrue(status["history_verified_lower_bound_public"])
        self.assertEqual(status["history_verified_lower_bound_rows"], 1)
        self.assertEqual(status["history_verified_lower_bound_units"], 2)
        self.assertFalse(status["history_zero_authoritative"])

    async def test_outbound_gap_remains_blocked(self) -> None:
        original = r92._ORIGINAL_MERGE_FLOW

        async def fake_original(*args, **kwargs):
            return []

        r92._ORIGINAL_MERGE_FLOW = fake_original
        try:
            status = self._status(outbound=3)
            merged = {}
            await self._call(status, merged)
        finally:
            r92._ORIGINAL_MERGE_FLOW = original

        self.assertEqual(merged, {})
        self.assertFalse(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "unavailable")
        self.assertNotIn("history_verified_lower_bound_public", status)

    async def test_direct_positive_is_not_overwritten(self) -> None:
        original = r92._ORIGINAL_MERGE_FLOW

        async def fake_original(*args, **kwargs):
            return []

        r92._ORIGINAL_MERGE_FLOW = fake_original
        try:
            status = self._status()
            merged = {
                "sku:77": {
                    "sku_id": 77,
                    "missing": 1,
                    "missing_source": "seller_openapi",
                }
            }
            await self._call(status, merged)
        finally:
            r92._ORIGINAL_MERGE_FLOW = original

        self.assertEqual(merged["sku:77"]["missing"], 1)
        self.assertEqual(merged["sku:77"]["missing_source"], "seller_openapi")
        self.assertEqual(merged["sku:77"]["historical_lower_bound_missing"], 2)
        self.assertEqual(status["missing_source"], "mixed")


class R92AdminTrustTests(unittest.TestCase):
    def test_admin_accepts_positive_minimum_as_warning_not_exact_success(self) -> None:
        r92._install_admin_lower_bound_guard()
        status = {
            "history_partial_verified": True,
            "history_authoritative": False,
            "history_zero_authoritative": False,
            "history_sources_loaded": True,
            "history_catalog_complete": True,
            "history_error": "flow_mapping_incomplete_partial_rows",
            "history_flow_invoice_unmapped_lines": 6,
            "history_flow_invoice_ambiguous_lines": 0,
            "history_flow_unmapped_outbound": 0,
            "history_flow_ambiguous_outbound": 0,
            "history_flow_invoice_invalid_lines": 0,
            "history_flow_invoice_quantity_fallback_lines": 0,
            "history_flow_incomplete_skus": 0,
            "history_partial_candidate_rows_data": [{"sku_id": 77, "missing": 2}],
            "history_verified_lower_bound_public": True,
            "missing_source": r92.LOWER_BOUND_SOURCE,
        }
        self.assertTrue(
            admin_diagnostics._trusted_positive_missing_source(
                r92.LOWER_BOUND_SOURCE,
                status,
            )
        )
        verdict = admin_diagnostics.loss_diagnostic_verdict(
            lost_skus=1,
            status=status,
            unavailable_filters=[],
        )
        self.assertEqual(verdict[0], "warning")
        self.assertIn("минимум", verdict[1].lower())


if __name__ == "__main__":
    unittest.main()
