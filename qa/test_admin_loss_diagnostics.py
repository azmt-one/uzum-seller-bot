from __future__ import annotations

import asyncio
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import AsyncMock, patch

from openpyxl import load_workbook

import admin_loss_diagnostics as diagnostics
from admin_loss_diagnostics import (
    build_admin_loss_diagnostic_text,
    build_admin_loss_diagnostic_workbook,
    loss_diagnostic_verdict,
)


ROOT = Path(__file__).resolve().parents[1]


def r75_status(**overrides):
    value = {
        "missing_data_available": True,
        "missing_field_present": False,
        "missing_source": "historical_fbo_reconciliation",
        "history_model_supported": True,
        "history_sources_loaded": True,
        "history_available": True,
        "history_authoritative": True,
        "history_zero_authoritative": True,
        "history_partial_verified": False,
        "history_formula_version": 16,
        "history_mapping_strategy": "r75_fbo_movement_conservation",
        "history_flow_formula": (
            "max(quantityToStock,quantityAccepted)-fboSold-currentFboStock-"
            "sellerReturns-currentBuyerReverse-compensated"
        ),
        "history_flow_shipped_units": 2396,
        "history_flow_seller_return_units": 40,
        "history_flow_finance_reverse_units": 10,
        "history_flow_fbs_dbs_sold_units": 0,
        "history_error": "",
        "truncated_filters": [],
        "stock_counter_diagnostics": [],
        "history_sku_diagnostics": [],
    }
    value.update(overrides)
    return value


class AdminLossDiagnosticTextTests(unittest.TestCase):
    def test_found_losses_are_reported_with_r75_formula(self) -> None:
        text = build_admin_loss_diagnostic_text(
            shop_id=41000,
            shop_title="Test shop",
            owner_id=123456,
            owner_label="@seller",
            lost_skus=94,
            lost_units=213,
            merged_rows=94,
            status=r75_status(),
            unavailable_filters=[],
            elapsed_seconds=12.4,
        )

        self.assertIn("✅ <b>Потери найдены</b>", text)
        self.assertIn(
            "Подтверждено строгой проверкой: <b>94</b> SKU · <b>213</b> ед.",
            text,
        )
        self.assertIn("max(quantityToStock, quantityAccepted)", text)
        self.assertIn("продажи FBO", text)
        self.assertIn("физический остаток Uzum", text)
        self.assertIn("возвраты продавцу", text)
        self.assertIn("отмены/возвраты покупателей", text)
        self.assertIn("Формула истории: <b>v16</b>", text)
        self.assertNotIn("переприёмкой", text)
        self.assertIn("Клиенту сообщения не отправлялись", text)

    def test_partial_r75_positive_is_rejected_as_unconfirmed(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=3,
            status=r75_status(
                history_authoritative=False,
                history_zero_authoritative=False,
                history_partial_verified=True,
                history_error="flow_partial_quantity_baseline",
            ),
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("Расчётные строки отклонены", verdict[1])

    def test_partial_r75_zero_is_never_all_clear(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status=r75_status(
                history_authoritative=False,
                history_zero_authoritative=False,
                history_partial_verified=True,
            ),
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_incomplete_zero_is_never_presented_as_success(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status=r75_status(
                history_authoritative=False,
                history_zero_authoritative=False,
                history_sources_loaded=False,
                history_available=False,
                history_error="r75_source:UzumNetworkUnavailableError",
            ),
            unavailable_filters=["ALL"],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])

    def test_direct_official_zero_remains_trusted(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status={
                "missing_data_available": True,
                "missing_source": "seller_openapi",
                "truncated_filters": [],
            },
            unavailable_filters=[],
        )
        self.assertEqual(verdict[0], "success")

    def test_workbook_contains_status_and_ledger(self) -> None:
        status = r75_status(
            history_sku_diagnostics=[
                {
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "product_title": "Widget",
                    "sku_title": "Blue",
                    "shipped_to_stock": 10,
                    "invoice_accepted": 10,
                    "total_sold": 7,
                    "fbs_dbs_sold": 0,
                    "fbo_sold": 7,
                    "current_stock": 1,
                    "seller_returns": 0,
                    "buyer_reverse_in_transit": 0,
                    "compensated": 0,
                    "accounted": 8,
                    "calculated_missing": 2,
                    "surplus": 0,
                    "complete": True,
                    "reason": "gap",
                }
            ]
        )
        rows = [
            {
                "sku_id": 77,
                "barcode": "1000000000077",
                "product_title": "Widget",
                "sku_title": "Blue",
                "missing": 2,
                "estimated_amount": 1000,
                "missing_source": "historical_fbo_reconciliation",
                "diagnostic_status": "подтверждено",
            }
        ]
        content = build_admin_loss_diagnostic_workbook(
            shop_id=41000,
            shop_title="Test",
            owner_id=1,
            status=status,
            loss_rows=rows,
        )
        workbook = load_workbook(BytesIO(content), data_only=False)
        self.assertIn("Статус", workbook.sheetnames)
        self.assertIn("FBO ledger", workbook.sheetnames)
        self.assertGreaterEqual(workbook["FBO ledger"].max_row, 2)


class AdminLossDiagnosticRuntimeTests(unittest.IsolatedAsyncioTestCase):
    async def test_shop_lock_is_reused(self) -> None:
        lock_a = diagnostics._ADMIN_LOSS_DIAG_LOCKS.setdefault(41000, asyncio.Lock())
        lock_b = diagnostics._ADMIN_LOSS_DIAG_LOCKS.setdefault(41000, asyncio.Lock())
        self.assertIs(lock_a, lock_b)

    async def test_dispatcher_registration_is_idempotent(self) -> None:
        fake_dispatcher = object()
        runtime = {"dp": fake_dispatcher}
        before = set(diagnostics._REGISTERED_DISPATCHERS)
        try:
            diagnostics.register_admin_loss_diagnostics(runtime)
            diagnostics.register_admin_loss_diagnostics(runtime)
            self.assertLessEqual(len(diagnostics._REGISTERED_DISPATCHERS - before), 1)
        finally:
            diagnostics._REGISTERED_DISPATCHERS.clear()
            diagnostics._REGISTERED_DISPATCHERS.update(before)


if __name__ == "__main__":
    unittest.main()
