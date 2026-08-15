from __future__ import annotations

import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

from admin_loss_diagnostics import build_admin_loss_diagnostic_workbook


ROOT = Path(__file__).resolve().parents[1]


class R78DiagnosticCandidateVisibilityTests(unittest.TestCase):
    def test_admin_snapshot_keeps_untrusted_positive_candidate_visible(self) -> None:
        status = {
            "missing_source": "historical_fbo_reconciliation",
            "missing_data_available": True,
            "history_model_supported": True,
            "history_sources_loaded": False,
            "history_available": True,
            "history_authoritative": False,
            "history_partial_verified": True,
            "history_formula_version": 16,
            "history_error": "movement_mapping_incomplete",
            "admin_candidate_loss_rows": 1,
            "admin_rejected_untrusted_loss_rows": 1,
            "stock_counter_diagnostics": [],
            "history_sku_diagnostics": [],
        }
        content = build_admin_loss_diagnostic_workbook(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            owner_id=123,
            status=status,
            loss_rows=[
                {
                    "product_id": 7,
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "product_title": "Candidate",
                    "missing": 3,
                    "price": 100_000,
                    "missing_source": "historical_fbo_reconciliation",
                    "diagnostic_status": "кандидат — источник неполный/недоверенный",
                }
            ],
        )

        workbook = load_workbook(BytesIO(content), data_only=False)
        sheet = workbook["Потерянные SKU"]
        self.assertEqual(sheet.max_row, 2)
        self.assertEqual(sheet["M2"].value, 3)
        self.assertEqual(sheet["P2"].value, "historical_fbo_reconciliation")
        self.assertIn("кандидат", str(sheet["Q2"].value))

        status_sheet = workbook["Статус"]
        values = {
            str(status_sheet.cell(row=row, column=1).value): status_sheet.cell(
                row=row, column=2
            ).value
            for row in range(1, status_sheet.max_row + 1)
        }
        self.assertEqual(values["Кандидатов потерь"], 1)
        self.assertEqual(values["Подтвержденных SKU"], 0)
        self.assertEqual(values["Отложено строгим фильтром"], 1)

    def test_runtime_snapshot_uses_candidate_rows_not_only_trusted_rows(self) -> None:
        source = (ROOT / "admin_loss_diagnostics.py").read_text(encoding="utf-8")
        self.assertIn("diagnostic_loss_rows", source)
        self.assertIn("loss_rows=diagnostic_loss_rows", source)
        self.assertNotIn("loss_rows=lost_rows,", source)
        self.assertIn("admin_candidates_visible=True", source)


if __name__ == "__main__":
    unittest.main()
