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
            "Подтверждено для точного контура: <b>94</b> SKU · <b>213</b> ед.",
            text,
        )
        self.assertIn("quantityAccepted", text)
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

    def test_calculated_candidates_are_warning_not_exact_zero(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status=r75_status(
                missing_data_available=False,
                missing_source="unavailable",
                history_authoritative=True,
                admin_candidate_loss_rows=2,
                admin_candidate_loss_units=5,
            ),
            unavailable_filters=[],
        )

        self.assertEqual(verdict[0], "warning")
        self.assertIn("Расчётные кандидаты найдены", verdict[1])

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

        self.assertEqual(
            verdict,
            ("success", "Полная проверка завершена: потери не обнаружены"),
        )

    def test_manager_only_text_explains_full_historical_formula(self) -> None:
        text = build_admin_loss_diagnostic_text(
            shop_id=41000,
            shop_title="Test shop",
            owner_id=123456,
            owner_label="@seller",
            lost_skus=1,
            lost_units=3,
            merged_rows=1,
            status=r75_status(
                manager_only_diagnostic=True,
                diagnostic_source_mode="manager_cabinet_historical",
                admin_candidate_loss_rows=1,
            ),
            unavailable_filters=[],
            elapsed_seconds=1.2,
        )

        self.assertIn("Полная историческая сверка", text)
        self.assertIn("Персональный Seller API не используется", text)
        self.assertIn("поставки, продажи, остатки, возвраты и компенсации", text)
        self.assertIn("R111 — баланс ответственности FBO", text)
        self.assertIn("Формула истории: <b>v16</b>", text)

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

    def test_admin_workbook_uses_real_r75_ledger_fields(self) -> None:
        content = build_admin_loss_diagnostic_workbook(
            shop_id=41000,
            shop_title="=unsafe title",
            owner_id=123,
            status=r75_status(
                history_sku_diagnostics=[
                    {
                        "sku_key": "sku:77",
                        "sku_id": 77,
                        "barcode": "1000000000077",
                        "shipped_to_stock": 10,
                        "invoice_accepted": 8,
                        "total_sold": 2,
                        "fbs_dbs_sold": 0,
                        "fbo_sold": 2,
                        "current_stock": 5,
                        "seller_returns": 0,
                        "buyer_reverse_in_transit": 0,
                        "compensated": 0,
                        "accounted": 7,
                        "calculated_missing": 3,
                        "surplus": 0,
                        "complete": True,
                        "reason": "gap",
                    }
                ],
                stock_counter_diagnostics=[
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
            ),
            loss_rows=[
                {
                    "product_id": 7,
                    "sku_id": 77,
                    "barcode": "1000000000077",
                    "product_title": "=SUM(1,1)",
                    "shipped_to_stock": 10,
                    "invoice_accepted": 8,
                    "fbo_sold": 2,
                    "current_stock": 5,
                    "seller_returns": 0,
                    "buyer_reverse_in_transit": 0,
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
        self.assertEqual(loss_sheet["G2"].value, 10)
        self.assertEqual(loss_sheet["H2"].value, 8)
        self.assertEqual(loss_sheet["I2"].value, 2)
        self.assertEqual(loss_sheet["M2"].value, 3)
        self.assertEqual(loss_sheet["O2"].value, 300_000)
        self.assertEqual(loss_sheet["E2"].data_type, "s")
        self.assertTrue(str(loss_sheet["E2"].value).startswith("'="))

        ledger = workbook["FBO ledger"]
        self.assertEqual(ledger.max_row, 2)
        self.assertEqual(ledger["H2"].value, 10)
        self.assertEqual(ledger["I2"].value, 8)
        self.assertEqual(ledger["K2"].value, 0)
        self.assertEqual(ledger["O2"].value, 0)
        self.assertEqual(ledger["R2"].value, 3)

        status_sheet = workbook["Статус"]
        important = {
            str(status_sheet.cell(row=row, column=1).value): str(
                status_sheet.cell(row=row, column=2).value
            )
            for row in range(1, status_sheet.max_row + 1)
        }
        self.assertIn("R111", important["Важно"])
        self.assertIn("LEFT_OUT_REPORT", important["Важно"])
        self.assertIn("Market Plus", important["Важно"])
        self.assertEqual(important["Версия исторической формулы"], "16")

    def test_non_finite_excel_number_is_not_written_as_numeric_nan(self) -> None:
        content = build_admin_loss_diagnostic_workbook(
            shop_id=41000,
            shop_title="safe",
            owner_id=1,
            status=r75_status(),
            loss_rows=[
                {
                    "sku_id": 77,
                    "missing": 1,
                    "price": float("inf"),
                }
            ],
        )
        workbook = load_workbook(BytesIO(content), data_only=False)
        self.assertEqual(workbook["Потерянные SKU"]["N2"].value, None)

    def test_main_registers_admin_command_button_state_and_retry(self) -> None:
        main_source = (ROOT / "main.py").read_text(encoding="utf-8")
        module_source = (ROOT / "admin_loss_diagnostics.py").read_text(
            encoding="utf-8"
        )

        self.assertIn("register_admin_loss_diagnostics(globals())", main_source)
        self.assertIn('Command("loss_diag")', module_source)
        self.assertIn('Command("loss_diag_manager")', module_source)
        self.assertIn("_load_manager_only_loss_rows", module_source)
        self.assertIn(
            "AdminLossDiagnosticStates.waiting_for_shop_id",
            module_source,
        )
        self.assertIn(
            'F.data.startswith("admin_loss_diag:")',
            module_source,
        )
        self.assertIn(
            'F.data.startswith("admin_loss_diag_manager:")',
            module_source,
        )

    def test_manager_retry_keeps_manager_source_mode(self) -> None:
        markup = diagnostics._retry_markup(
            41000,
            123456,
            source_mode="manager",
        )
        self.assertEqual(
            markup.inline_keyboard[0][0].callback_data,
            "admin_loss_diag_manager:41000:123456",
        )

    def test_deep_scan_is_low_priority_and_blocking_work_is_off_loop(self) -> None:
        module_source = (ROOT / "admin_loss_diagnostics.py").read_text(
            encoding="utf-8"
        )

        self.assertIn("_ADMIN_LOSS_DIAG_TASKS", module_source)
        self.assertIn("asyncio.create_task", module_source)
        self.assertIn('f"deep-loss-diagnostic:{normalized_mode}:', module_source)
        self.assertIn("asyncio.to_thread", module_source)
        self.assertIn("_DIAGNOSTIC_TIMEOUT_SECONDS = 45 * 60", module_source)
        self.assertNotIn("_DIAGNOSTIC_TIMEOUT_SECONDS = 12 * 60", module_source)


class PromptStateSafetyTests(unittest.IsolatedAsyncioTestCase):
    async def test_long_diagnostic_is_sent_in_complete_telegram_safe_chunks(
        self,
    ) -> None:
        payload = "\n".join(
            f"<b>R97 section {index}</b> · <code>{'x' * 90}</code>"
            for index in range(100)
        )
        self.assertGreater(diagnostics._telegram_text_units(payload), 4096)

        calls: list[tuple[str, dict[str, object]]] = []

        async def answer_message(message, text, **kwargs) -> None:
            calls.append((str(text), dict(kwargs)))

        markup = object()
        count = await diagnostics._send_admin_diagnostic_text(
            answer_message,
            object(),
            payload,
            reply_markup=markup,
        )

        self.assertEqual(count, len(calls))
        self.assertGreater(count, 1)
        self.assertEqual("\n".join(text for text, _kwargs in calls), payload)
        self.assertTrue(
            all(
                diagnostics._telegram_text_units(text) <= 2800
                for text, _kwargs in calls
            )
        )
        self.assertTrue(
            all("reply_markup" not in kwargs for _text, kwargs in calls[:-1])
        )
        self.assertIs(calls[-1][1]["reply_markup"], markup)
        for text, _kwargs in calls:
            self.assertEqual(text.count("<b>"), text.count("</b>"))
            self.assertEqual(text.count("<code>"), text.count("</code>"))

    async def test_escaped_diagnostic_value_respects_post_escape_limit(self) -> None:
        value = diagnostics._safe_text("<&\"'" * 500, limit=180)

        self.assertLessEqual(diagnostics._telegram_text_units(value), 180)
        self.assertTrue(value.endswith("…"))

    async def test_prompt_clears_fsm_state_when_send_fails(self) -> None:
        class State:
            def __init__(self) -> None:
                self.set_calls = 0
                self.clear_calls = 0

            async def set_state(self, value) -> None:
                self.set_calls += 1

            async def clear(self) -> None:
                self.clear_calls += 1

        async def failing_answer(*args, **kwargs):
            raise RuntimeError("telegram unavailable")

        state = State()
        runtime = {
            "answer_message": failing_answer,
            "cancel_input_menu_for_user": lambda actor_id: None,
        }

        with self.assertRaises(RuntimeError):
            await diagnostics._prompt(runtime, object(), state, 1)

        self.assertEqual(state.set_calls, 1)
        self.assertEqual(state.clear_calls, 1)

    async def test_schedule_uses_deep_task_name(self) -> None:
        started = asyncio.Event()
        release = asyncio.Event()

        async def fake_run(*args, **kwargs):
            started.set()
            await release.wait()

        with patch("admin_loss_diagnostics._run", new=fake_run):
            diagnostics._schedule(
                {},
                object(),
                actor_id=1,
                shop_id=41000,
                requested_owner_id=2,
            )
            await started.wait()
            tasks = [
                task
                for task in diagnostics._ADMIN_LOSS_DIAG_TASKS
                if not task.done()
            ]
            self.assertEqual(len(tasks), 1)
            self.assertTrue(tasks[0].get_name().startswith("deep-loss-diagnostic:"))
            release.set()
            await tasks[0]
            await asyncio.sleep(0)

    async def test_manager_run_never_opens_personal_seller_client(self) -> None:
        seller_client_calls = 0
        audits: list[dict[str, object]] = []

        def unexpected_seller_client(owner_id):
            nonlocal seller_client_calls
            seller_client_calls += 1
            raise AssertionError("manager-only mode opened Seller API")

        class AccessControl:
            def audit(self, **kwargs) -> None:
                audits.append(dict(kwargs["details"]))

        async def answer_message(*args, **kwargs) -> None:
            return None

        status = {
            "manager_only_diagnostic": True,
            "diagnostic_source_mode": "manager_cabinet_only",
            "missing_data_available": True,
            "missing_field_present": True,
            "missing_source": "manager_cabinet",
            "stock_counter_diagnostics": [],
            "history_sku_diagnostics": [],
            "truncated_filters": [],
        }
        runtime = {
            "answer_message": answer_message,
            "admin_menu_for_user": lambda actor_id: None,
            "get_uzum_for_user": unexpected_seller_client,
            "_loss_qty": lambda row, key: max(0, int(row.get(key) or 0)),
            "access_control": AccessControl(),
            "redact_sensitive": lambda error, limit=220: str(error)[:limit],
        }
        manager_rows = [
            {
                "sku_id": 572,
                "product_title": "QA",
                "missing": 3,
                "missing_source": "manager_cabinet",
            }
        ]

        with (
            patch(
                "admin_loss_diagnostics._targets",
                return_value=[
                    {
                        "telegram_id": 123456,
                        "username": "seller",
                        "first_name": "QA",
                        "shop_title": "Test shop",
                    }
                ],
            ),
            patch(
                "admin_loss_diagnostics._load_manager_only_loss_rows",
                new=AsyncMock(return_value=(manager_rows, [], status)),
            ),
            patch(
                "admin_loss_diagnostics.build_admin_loss_diagnostic_workbook",
                return_value=b"xlsx",
            ),
            patch(
                "admin_loss_diagnostics._send_snapshot",
                new=AsyncMock(return_value=True),
            ),
        ):
            await diagnostics._run(
                runtime,
                object(),
                actor_id=1,
                shop_id=41000,
                source_mode="manager",
            )

        self.assertEqual(seller_client_calls, 0)
        self.assertEqual(audits[0]["source_mode"], "manager")


if __name__ == "__main__":
    unittest.main()
