from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from seller_reports import (
    build_compensation_workbook,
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
        self.assertIn("Подробная сверка", caption)
        self.assertNotIn("не подтвержд", caption.casefold())

        claim_rows, claim_summary = prepare_compensation_rows(
            [candidate],
            kind="loss",
        )
        self.assertEqual(claim_rows, [])
        self.assertEqual(claim_summary["quantity"], 0)

    def test_complete_historical_reconciliation_becomes_claim_evidence(self) -> None:
        source = self._candidate(
            missing=2,
            accepted=12,
            accounted=10,
            fbo_sold=4,
            current_stock=6,
            seller_returns=0,
            buyer_returns_in_transit=0,
            compensated=0,
            confirmed_loss=False,
            claim_eligible=True,
            reconciliation_complete=True,
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(summary["quantity"], 2)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["accepted"], 12)
        self.assertEqual(rows[0]["accounted"], 10)
        self.assertEqual(
            rows[0]["evidence_level"], "historical_fbo_reconciliation"
        )

    def test_incomplete_historical_reconciliation_never_becomes_claim(self) -> None:
        source = self._candidate(
            missing=2,
            accepted=12,
            accounted=10,
            fbo_sold=4,
            current_stock=6,
            seller_returns=0,
            buyer_returns_in_transit=0,
            compensated=0,
            confirmed_loss=False,
            claim_eligible=True,
            reconciliation_complete=False,
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(rows, [])
        self.assertEqual(summary["quantity"], 0)

    def test_tampered_historical_arithmetic_never_becomes_claim(self) -> None:
        source = self._candidate(
            missing=2,
            accepted=12,
            accounted=9,
            fbo_sold=4,
            current_stock=5,
            seller_returns=0,
            buyer_returns_in_transit=0,
            compensated=0,
            confirmed_loss=False,
            claim_eligible=True,
            reconciliation_complete=True,
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
        )
        rows, summary = prepare_compensation_rows([source], kind="loss")
        self.assertEqual(rows, [])
        self.assertEqual(summary["quantity"], 0)

    def test_historical_claim_workbook_labels_its_calculated_source(self) -> None:
        source = self._candidate(
            missing=2,
            accepted=12,
            accounted=10,
            fbo_sold=4,
            current_stock=6,
            seller_returns=0,
            buyer_returns_in_transit=0,
            compensated=0,
            confirmed_loss=False,
            claim_eligible=True,
            reconciliation_complete=True,
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
        )
        rows, _summary = prepare_compensation_rows([source], kind="loss")
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "historical-loss.xlsx"
            build_compensation_workbook(rows, output, kind="loss", lang="ru")
            workbook = load_workbook(output, data_only=False)
            try:
                self.assertIn(
                    "полной истории FBO",
                    workbook.active.oddFooter.center.text,
                )
                self.assertEqual(workbook.active["D2"].value, 2)
                self.assertIn("FBO сверка", workbook.sheetnames)
                evidence = workbook["FBO сверка"]
                self.assertEqual(evidence["D2"].value, 12)
                self.assertEqual(evidence["J2"].value, 10)
                self.assertEqual(evidence["K2"].value, 2)
            finally:
                workbook.close()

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

    def test_candidate_workbook_uses_seller_pro_loss_design(self) -> None:
        rows, _summary = prepare_loss_candidate_rows([self._candidate()])
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "candidates.xlsx"
            build_loss_candidate_workbook(rows, output, lang="ru")
            workbook = load_workbook(output, data_only=False)
            try:
                sheet = workbook.active
                self.assertEqual(sheet.title, "Возможные потери FBO")
                self.assertEqual(
                    sheet["A1"].value,
                    "SELLER PRO  ·  ВОЗМОЖНЫЕ ПОТЕРИ FBO",
                )
                self.assertEqual(sheet["F3"].value, "Возможные потери")
                self.assertEqual(sheet["C4"].data_type, "s")
                self.assertEqual(sheet["C4"].number_format, "@")
                self.assertEqual(sheet["F4"].value, 2)
                self.assertEqual(sheet["H4"].value, 17)
                self.assertEqual(sheet["I4"].value, 103750)
                self.assertEqual(sheet["J4"].value, 207500)
                self.assertEqual(sheet["K4"].value, "Возможная потеря")
                self.assertEqual(sheet["F5"].value, 2)
                self.assertEqual(sheet["J5"].value, 207500)
                self.assertEqual(sheet["A1"].fill.fgColor.rgb, "001E3A5F")
                self.assertEqual(sheet["F4"].fill.fgColor.rgb, "00FFF1E6")
            finally:
                workbook.close()
            preview = load_workbook(output, data_only=True)
            try:
                self.assertEqual(preview.active["F5"].value, 2)
                self.assertEqual(preview.active["J5"].value, 207500)
            finally:
                preview.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
