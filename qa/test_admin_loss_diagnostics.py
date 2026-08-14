from __future__ import annotations

import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

from admin_loss_diagnostics import (
    build_admin_loss_diagnostic_text,
    build_admin_loss_diagnostic_workbook,
    loss_diagnostic_verdict,
)


ROOT = Path(__file__).resolve().parents[1]


class AdminLossDiagnosticTextTests(unittest.TestCase):
    def test_found_losses_are_reported_with_control_totals(self) -> None:
        status = {
            "missing_data_available": True,
            "missing_field_present": True,
            "missing_source": "manager_cabinet",
            "history_model_supported": False,
            "history_sources_loaded": False,
            "history_formula_version": 0,
            "history_mapping_strategy": "diagnostic_only_no_loss_inference",
            "history_error": "historical_counter_semantics_unsupported",
            "history_current_skus": 409,
            "history_accepted_skus": 317,
            "history_complete_skus": 316,
            "history_skipped_skus": 1,
            "history_finance_fbo_rows": 23_000,
            "history_finance_fbs_excluded_rows": 791,
            "stock_balance_model_supported": False,
            "stock_balance_rows_scanned": 409,
            "stock_balance_complete_rows": 409,
            "stock_balance_inconsistent_rows": 317,
            "stock_balance_untrusted_gap_rows": 296,
            "stock_balance_untrusted_gap_units": 27780,
            "stock_balance_reason_counts": {
                "accounted_gt_created": 312,
                "balanced": 92,
                "returned_gt_sold": 5,
            },
            "stock_counter_diagnostics": [{} for _ in range(409)],
            "manager_connection_enabled": True,
        }

        text = build_admin_loss_diagnostic_text(
            shop_id=41000,
            shop_title="Test shop",
            owner_id=123456,
            owner_label="@seller",
            lost_skus=94,
            lost_units=213,
            merged_rows=94,
            status=status,
            unavailable_filters=[],
            elapsed_seconds=12.4,
        )

        self.assertIn("✅ <b>Потери найдены</b>", text)
        self.assertIn("Найдено в итоговом реестре: <b>94</b> SKU · <b>213</b> ед.", text)
        self.assertIn("quantityToStock", text)
        self.assertIn("quantityAccepted", text)
        self.assertIn("Текущие остатки", text)
        self.assertIn("переприёмкой", text)
        self.assertIn("Расчётные разрывы исключены из потерь", text)
        self.assertIn("<b>296</b> SKU · <b>27780</b> ед.", text)
        self.assertIn("accounted_gt_created=312", text)
        self.assertIn("SKU в приложенном Excel-аудите: <b>409</b>", text)
        self.assertNotIn("created − (sold − returned + stock)", text)
        self.assertIn("Клиенту сообщения не отправлялись", text)

    def test_finance_ledger_zero_is_not_trusted(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status={
                "missing_data_available": True,
                "missing_source": "historical_fbo_reconciliation",
                "history_zero_authoritative": True,
                "truncated_filters": [],
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_legacy_authoritative_zero_is_not_trusted(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status={
                "history_authoritative": True,
                "history_error": None,
                "history_current_skus": 409,
                "history_accepted_skus": 166,
                "history_complete_skus": 166,
                "history_scope_complete": True,
                "truncated_filters": [],
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_raw_gaps_are_visible_even_when_mapping_is_incomplete(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status={
                "history_authoritative": False,
                "history_error": "outbound_sku_mapping_incomplete",
                "history_diagnostic_rows": 94,
                "history_diagnostic_units": 213,
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("Точный реестр потерь недоступен", verdict[1])

    def test_incomplete_zero_is_never_presented_as_success(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status={
                "history_authoritative": False,
                "history_error": "invoices:UzumApiError:400",
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_partial_history_and_inconsistent_balance_cannot_claim_full_zero(
        self,
    ) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status={
                "history_authoritative": True,
                "history_error": None,
                "history_current_skus": 409,
                "history_complete_skus": 8,
                "stock_balance_rows_scanned": 409,
                "stock_balance_complete_rows": 409,
                "stock_balance_inconsistent_rows": 318,
                "stock_balance_duplicate_conflicts": 0,
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_main_registers_admin_command_button_state_and_retry(self) -> None:
        main_source = (ROOT / "main.py").read_text(encoding="utf-8")
        module_source = (ROOT / "admin_loss_diagnostics.py").read_text(
            encoding="utf-8"
        )

        self.assertIn("register_admin_loss_diagnostics(globals())", main_source)
        self.assertIn("🧪 Диагностика потерь", main_source)
        self.assertIn('Command("loss_diag")', module_source)
        self.assertIn(
            "AdminLossDiagnosticStates.waiting_for_shop_id",
            module_source,
        )
        self.assertIn(
            'F.data.startswith("admin_loss_diag:")',
            module_source,
        )

    def test_scan_runs_in_background_without_12_minute_cancellation(
        self,
    ) -> None:
        module_source = (ROOT / "admin_loss_diagnostics.py").read_text(
            encoding="utf-8"
        )

        self.assertIn("_ADMIN_LOSS_DIAG_TASKS", module_source)
        self.assertIn("asyncio.create_task", module_source)
        self.assertIn("_DIAGNOSTIC_TIMEOUT_SECONDS = 45 * 60", module_source)
        self.assertNotIn("_DIAGNOSTIC_TIMEOUT_SECONDS = 12 * 60", module_source)
        self.assertNotIn("не завершилась за 12 минут", module_source)
        self.assertNotIn("_PROGRESS_INTERVAL_SECONDS", module_source)
        self.assertNotIn("Admin loss diagnostic in progress", module_source)
        self.assertNotIn("продолжается уже", module_source)

    def test_untrusted_historical_positive_is_never_called_a_loss(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=295,
            status={
                "missing_data_available": True,
                "missing_source": "historical_fbo_reconciliation",
                "history_authoritative": True,
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("Расчётные строки отклонены", verdict[1])

    def test_complete_r65_historical_positive_is_trusted(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=94,
            status={
                "missing_data_available": True,
                "missing_source": "historical_fbo_reconciliation",
                "history_model_supported": True,
                "history_sources_loaded": True,
                "history_authoritative": True,
                "history_formula_version": 7,
            },
            unavailable_filters=[],
        )

        self.assertEqual(verdict, ("success", "Потери найдены"))

    def test_admin_workbook_contains_raw_sku_audit_without_formulas(self) -> None:
        content = build_admin_loss_diagnostic_workbook(
            shop_id=41000,
            shop_title="=unsafe title",
            owner_id=123,
            status={
                "missing_data_available": False,
                "stock_balance_model_supported": False,
                "history_model_supported": False,
                "history_scan_skipped_reason": "unsupported_counter_semantics",
                "history_error": "historical_counter_semantics_unsupported",
                "history_sku_diagnostics": [
                    {
                        "sku_key": "sku:77",
                        "sku_id": 77,
                        "barcode": "1000000000077",
                        "accepted": 10,
                        "total_sold": 2,
                        "terminal_fbs_dbs": 0,
                        "fbo_sold": 2,
                        "current_stock": 5,
                        "seller_returns": 0,
                        "buyer_returns_in_transit": 0,
                        "compensated": 0,
                        "accounted": 7,
                        "calculated_missing": 3,
                        "complete": True,
                        "reason": "complete",
                    }
                ],
                "stock_counter_diagnostics": [
                    {
                        "sku_key": "sku:77",
                        "sku_id": 77,
                        "barcode": "1000000000077",
                        "product_title": "=SUM(1,1)",
                        "created": 10,
                        "active": 9,
                        "audit_gap": 1,
                        "reason": "gap",
                        "source_filters": ["ALL"],
                    }
                ],
            },
            loss_rows=[
                {
                    "product_id": 7,
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "product_title": "=SUM(1,1)",
                    "accepted": 10,
                    "fbo_net_sold": 2,
                    "current_stock": 5,
                    "accounted": 7,
                    "missing": 3,
                    "price": 100_000,
                }
            ],
        )

        workbook = load_workbook(BytesIO(content), data_only=False)
        self.assertEqual(
            workbook.sheetnames,
            ["Потерянные SKU", "FBO ledger", "SKU audit", "Статус"],
        )
        loss_sheet = workbook["Потерянные SKU"]
        self.assertEqual(loss_sheet.max_row, 2)
        self.assertEqual(loss_sheet["M2"].value, 3)
        self.assertEqual(loss_sheet["O2"].value, 300_000)
        self.assertEqual(loss_sheet["E2"].data_type, "s")
        self.assertTrue(str(loss_sheet["E2"].value).startswith("'="))
        worksheet = workbook["SKU audit"]
        self.assertEqual(worksheet.max_row, 2)
        self.assertEqual(worksheet["C2"].value, 77)
        self.assertEqual(worksheet["D2"].value, "1000000000077")
        self.assertEqual(worksheet["F2"].data_type, "s")
        self.assertTrue(str(worksheet["F2"].value).startswith("'="))
        ledger = workbook["FBO ledger"]
        self.assertEqual(ledger.max_row, 2)
        self.assertEqual(ledger["C2"].value, 77)
        self.assertEqual(ledger["R2"].value, 3)
        self.assertEqual(ledger["R2"].data_type, "n")

        status_sheet = workbook["Статус"]
        important = {
            str(status_sheet.cell(row=row, column=1).value): str(
                status_sheet.cell(row=row, column=2).value
            )
            for row in range(1, status_sheet.max_row + 1)
        }
        self.assertIn("исторические недоприёмки", important["Важно"])
        self.assertNotIn("версии 7", important["Важно"])


if __name__ == "__main__":
    unittest.main()
