from __future__ import annotations

import unittest

from loss_history import r93_data_truth_boundaries as r93  # noqa: F401 - installs R93 runtime guards
from seller_reports import LOWER_BOUND_SOURCE, prepare_compensation_rows


class R93LossReportTruthTests(unittest.TestCase):
    @staticmethod
    def _ledger_row(**overrides):
        row = {
            "product_id": 1,
            "product_title": "Product",
            "sku_id": 77,
            "barcode": "1000000000077",
            "price": 90_000,
            "sale_price": 100_000,
            "commission": 10,
            "missing": 1,
            "accepted": 2,
            "fbo_sold": 1,
            "current_stock": 0,
            "seller_returns": 0,
            "buyer_returns_in_transit": 0,
            "compensated": 0,
            "accounted": 1,
            "gap": 1,
        }
        row.update(overrides)
        return row

    def test_historical_compensation_deducts_commission_once(self) -> None:
        source = self._ledger_row(
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
            missing_source="historical_fbo_reconciliation",
            claim_eligible=True,
            reconciliation_complete=True,
            confirmed_loss=True,
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(summary["rows"], 1)
        self.assertEqual(rows[0]["compensation"], 90_000)
        self.assertEqual(rows[0]["total"], 90_000)

    def test_fractional_commission_matches_loss_ledger_semantics(self) -> None:
        source = self._ledger_row(
            price=90_000,
            sale_price=100_000,
            commission=0.10,
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
            missing_source="historical_fbo_reconciliation",
            claim_eligible=True,
            reconciliation_complete=True,
            confirmed_loss=True,
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(summary["rows"], 1)
        self.assertEqual(rows[0]["compensation"], 90_000)
        self.assertEqual(rows[0]["total"], 90_000)

    def test_verified_lower_bound_survives_preparation_as_minimum(self) -> None:
        source = self._ledger_row(
            missing=2,
            accepted=3,
            gap=2,
            verified_lower_bound=True,
            lower_bound_reason="invoice_only_additive_uncertainty",
            evidence_level="fbo_movement_verified_lower_bound_invoice_only",
            data_source=LOWER_BOUND_SOURCE,
            missing_source=LOWER_BOUND_SOURCE,
            claim_eligible=False,
            reconciliation_complete=False,
            confirmed_loss=False,
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["quantity"], 2)
        self.assertEqual(rows[0]["compensation"], 90_000)
        self.assertTrue(rows[0]["verified_lower_bound"])
        self.assertEqual(rows[0]["missing_source"], LOWER_BOUND_SOURCE)
        self.assertFalse(rows[0]["confirmed_loss"])
        self.assertFalse(rows[0]["reconciliation_complete"])
        self.assertEqual(summary["verified_lower_bound_rows"], 1)
        self.assertEqual(summary["verified_lower_bound_units"], 2)

    def test_unmarked_partial_row_remains_rejected(self) -> None:
        source = self._ledger_row(
            evidence_level="fbo_movement_verified_lower_bound_invoice_only",
            data_source=LOWER_BOUND_SOURCE,
            missing_source=LOWER_BOUND_SOURCE,
            claim_eligible=False,
            reconciliation_complete=False,
            confirmed_loss=False,
            verified_lower_bound=False,
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(rows, [])
        self.assertEqual(summary["rows"], 0)


if __name__ == "__main__":
    unittest.main()
