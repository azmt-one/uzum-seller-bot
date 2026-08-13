from __future__ import annotations

import unittest
from pathlib import Path

from admin_loss_diagnostics import (
    build_admin_loss_diagnostic_text,
    loss_diagnostic_verdict,
)


ROOT = Path(__file__).resolve().parents[1]


class AdminLossDiagnosticTextTests(unittest.TestCase):
    def test_found_losses_are_reported_with_control_totals(self) -> None:
        status = {
            "missing_data_available": False,
            "missing_source": "historical_fbo",
            "history_sources_loaded": True,
            "history_available": True,
            "history_authoritative": True,
            "history_error": None,
            "history_invoices": 1144,
            "history_returns": 49,
            "history_fbs_orders": 516,
            "history_finance_orders": 2014,
            "history_current_skus": 409,
            "history_accepted_skus": 166,
            "history_complete_skus": 409,
            "history_scope_complete": True,
            "history_missing_invoice_skus": 0,
            "history_orphan_invoice_skus": 1,
            "history_candidate_rows": 94,
            "history_candidate_units": 213,
            "history_diagnostic_rows": 94,
            "history_diagnostic_units": 213,
            "history_unmatched_outbound_rows": 0,
            "history_orphan_outbound_rows": 43,
            "stock_balance_rows_scanned": 409,
            "stock_balance_complete_rows": 94,
            "stock_balance_inconsistent_rows": 94,
            "stock_balance_formula_version": 5,
            "stock_balance_reason_counts": {"balanced": 315, "gap": 94},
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
        self.assertIn("Потерянных SKU: <b>94</b>", text)
        self.assertIn("Потерянных единиц: <b>213</b>", text)
        self.assertIn("Источники истории загружены ✅ да", text)
        self.assertIn("Текущий каталог: SKU <b>409</b>", text)
        self.assertIn("накладных без сопоставления: <b>0</b>", text)
        self.assertIn("накладных <b>1144</b>", text)
        self.assertIn("старых SKU пропущено <b>43</b>", text)
        self.assertIn("Баланс FBO: строк <b>409</b>", text)
        self.assertIn("created − (sold − returned + stock)", text)
        self.assertIn("balanced=315, gap=94", text)
        self.assertIn("старых удалённых SKU <b>1</b>", text)
        self.assertIn("Клиенту сообщения не отправлялись", text)

    def test_authoritative_zero_is_distinguished_from_failed_zero(self) -> None:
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

        self.assertEqual(
            verdict,
            ("success", "Полная проверка завершена: потери не обнаружены"),
        )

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

        self.assertEqual(verdict[0], "warning")
        self.assertIn("Расчётные расхождения найдены", verdict[1])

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
        self.assertIn("недостоверен", verdict[1])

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
        self.assertIn("не все SKU", verdict[1])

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

    def test_long_scan_runs_in_background_with_progress_and_extended_deadline(
        self,
    ) -> None:
        module_source = (ROOT / "admin_loss_diagnostics.py").read_text(
            encoding="utf-8"
        )

        self.assertIn("_ADMIN_LOSS_DIAG_TASKS", module_source)
        self.assertIn("asyncio.create_task", module_source)
        self.assertIn("_DIAGNOSTIC_TIMEOUT_SECONDS = 30 * 60", module_source)
        self.assertIn("_PROGRESS_INTERVAL_SECONDS = 2 * 60", module_source)
        self.assertIn("stage=full_fbo_history", module_source)
        self.assertNotIn("timeout=300", module_source)


if __name__ == "__main__":
    unittest.main()
