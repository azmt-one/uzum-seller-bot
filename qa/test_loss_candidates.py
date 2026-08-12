from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from seller_reports import (
    build_loss_candidate_workbook,
    loss_candidate_caption,
    prepare_compensation_rows,
    prepare_loss_candidate_rows,
)


class LossCandidateReportTests(unittest.TestCase):
    @staticmethod
    def _candidate(**overrides: object) -> dict[str, object]:
        row: dict[str, object] = {
            "sku_key": "sku_id:77",
            "product_id": 7,
            "product_title": "Universal product",
            "sku_title": "Blue / L",
            "sku_id": 77,
            "barcode": "1000000000077",
            "price": 125000,
            "commission": 17,
            "created": 12,
            "accounted": 10,
            "gap": 2,
            "confirmed_loss": False,
            "evidence_level": "calculated_fbo_balance",
            "data_source": "seller_openapi_stock_balance",
        }
        row.update(overrides)
        return row

    def test_candidate_report_keeps_balance_and_never_becomes_claim(self) -> None:
        candidate = self._candidate(missing=2, commission=17)
        rows, summary = prepare_loss_candidate_rows([candidate])
        self.assertEqual(summary["rows"], 1)
        self.assertEqual(summary["quantity"], 2)
        self.assertEqual(summary["known_estimated_value"], 207500)
        self.assertEqual(summary["missing_compensation"], 0)
        self.assertFalse(summary["claim_eligible"])
        self.assertEqual(rows[0]["created"], 12)
        self.assertEqual(rows[0]["accounted"], 10)
        self.assertEqual(rows[0]["estimated_compensation"], 103750)
        caption = loss_candidate_caption("ru", summary)
        self.assertIn("2 шт.", caption)
        self.assertIn("207 500 сум", caption)
        self.assertIn("не подтвердил", caption)

        claim_rows, claim_summary = prepare_compensation_rows(
            [candidate],
            kind="loss",
        )
        self.assertEqual(claim_rows, [])
        self.assertEqual(claim_summary["quantity"], 0)

    def test_invalid_or_untrusted_candidate_is_rejected(self) -> None:
        wrong_balance = self._candidate(gap=3)
        confirmed = self._candidate(confirmed_loss=True)
        wrong_source = self._candidate(data_source="unknown")
        rows, summary = prepare_loss_candidate_rows(
            [wrong_balance, confirmed, wrong_source]
        )
        self.assertEqual(rows, [])
        self.assertEqual(summary["quantity"], 0)

    def test_missing_commission_keeps_gap_without_inventing_value(self) -> None:
        rows, summary = prepare_loss_candidate_rows(
            [self._candidate(commission=None)]
        )
        self.assertEqual(len(rows), 1)
        self.assertIsNone(rows[0]["estimated_compensation"])
        self.assertIsNone(rows[0]["estimated_value"])
        self.assertEqual(summary["known_estimated_value"], 0)
        self.assertEqual(summary["missing_compensation"], 1)
        self.assertIn(
            "нет точной цены или комиссии",
            loss_candidate_caption("ru", summary),
        )

    def test_candidate_workbook_is_explicitly_non_claim(self) -> None:
        rows, _summary = prepare_loss_candidate_rows([self._candidate()])
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "candidates.xlsx"
            build_loss_candidate_workbook(rows, output, lang="ru")
            workbook = load_workbook(output, data_only=False)
            try:
                sheet = workbook.active
                self.assertEqual(sheet.title, "Расчётная недостача")
                self.assertIn("не подтверждённые Uzum потери", sheet["A1"].value)
                self.assertEqual(sheet["C4"].data_type, "s")
                self.assertEqual(sheet["C4"].number_format, "@")
                self.assertEqual(sheet["F4"].value, 2)
                self.assertEqual(sheet["H4"].value, 17)
                self.assertEqual(sheet["I4"].value, 103750)
                self.assertEqual(sheet["J4"].value, 207500)
                self.assertEqual(sheet["K4"].value, "Требует проверки")
                self.assertEqual(sheet["F5"].value, "=SUM(F4:F4)")
                self.assertEqual(sheet["J5"].value, "=SUM(J4:J4)")
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
