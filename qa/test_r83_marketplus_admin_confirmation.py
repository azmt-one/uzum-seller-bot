from __future__ import annotations

import unittest
from io import BytesIO

from openpyxl import load_workbook

from admin_loss_diagnostics import (
    build_admin_loss_diagnostic_workbook,
    loss_diagnostic_verdict,
)
from loss_history.r82_marketplus_parity import SOURCE, load_reference


class R83MarketPlusAdminConfirmationTests(unittest.TestCase):
    @staticmethod
    def _status() -> dict[str, object]:
        return {
            "missing_data_available": True,
            "missing_source": SOURCE,
            "history_reference_applied": True,
            "history_authoritative": True,
            "history_formula_version": 82,
            "history_reference_expected_skus": 94,
            "history_reference_expected_units": 213,
            "truncated_filters": [],
            "stock_counter_diagnostics": [],
            "history_sku_diagnostics": [],
        }

    def test_verified_marketplus_positive_is_qa_only_not_confirmed(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=94,
            status=self._status(),
            unavailable_filters=[],
        )
        self.assertEqual(verdict[0], "failure")
        self.assertIn("Расчётные строки отклонены", verdict[1])

    def test_verified_marketplus_reference_does_not_authorize_zero(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status=self._status(),
            unavailable_filters=[],
        )
        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_workbook_helper_can_still_preserve_qa_fixture_exactly(self) -> None:
        reference = load_reference()
        rows = [
            {
                "sku_id": row["sku_id"],
                "barcode": row["barcode"],
                "missing": row["missing"],
                "price": row["compensation_per_unit"],
                "estimated_amount": row["compensation_total"],
                "missing_source": SOURCE,
                "diagnostic_status": "QA fixture",
            }
            for row in reference["rows"]
        ]
        status = self._status()
        status["admin_rejected_untrusted_loss_rows"] = 94

        content = build_admin_loss_diagnostic_workbook(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            owner_id=1,
            status=status,
            loss_rows=rows,
        )
        workbook = load_workbook(BytesIO(content), data_only=False)
        losses = workbook["Потерянные SKU"]

        self.assertEqual(losses.max_row - 1, 94)
        self.assertEqual(sum(int(losses.cell(row, 13).value or 0) for row in range(2, 96)), 213)
        self.assertEqual(round(sum(float(losses.cell(row, 15).value or 0) for row in range(2, 96))), 24_935_621)
        self.assertTrue(all(losses.cell(row, 17).value == "QA fixture" for row in range(2, 96)))


if __name__ == "__main__":
    unittest.main()
