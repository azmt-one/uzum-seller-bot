from __future__ import annotations

import copy
import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
STUBS = ROOT / "qa" / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

_temporary_db = tempfile.TemporaryDirectory()
os.environ.setdefault(
    "TELEGRAM_BOT_TOKEN",
    "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
)
os.environ.setdefault(
    "ENCRYPTION_KEY",
    "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA=",
)
os.environ.setdefault(
    "DB_PATH",
    str(Path(_temporary_db.name) / "r114-client-candidates.db"),
)
os.environ.setdefault("NEW_ORDER_NOTIFICATIONS", "0")
os.environ.setdefault("SALE_NOTIFICATIONS", "0")

import main
from loss_monitoring import (
    HISTORICAL_FBO_CANDIDATE_FORMULA,
    historical_fbo_candidate_rows,
)
from seller_reports import (
    build_loss_candidate_workbook,
    loss_candidate_caption,
    prepare_compensation_rows,
    prepare_loss_candidate_rows,
    prepare_manual_loss_claim_rows,
)


def movement_status() -> dict[str, object]:
    return {
        "history_truth_layers_version": 111,
        "history_truth_result_layer": "movement_gap",
        "history_model_supported": True,
        "history_movement_available": True,
        "history_movement_authoritative": True,
        "history_movement_partial": False,
        "history_formula_version": 111,
        "history_flow_custody_basis": "quantityAccepted",
        "history_flow_formula": HISTORICAL_FBO_CANDIDATE_FORMULA,
        "history_movement_candidate_rows": 1,
        "history_movement_candidate_units": 2,
        "history_sku_diagnostics": [
            {
                "sku_key": "sku_id:77",
                "product_id": 7,
                "product_title": "Universal product",
                "sku_title": "Blue / L",
                "sku_id": 77,
                "barcode": "1000000000077",
                "invoice_accepted": 12,
                "total_sold": 7,
                "fbs_dbs_sold": 2,
                "fbo_sold": 5,
                "current_stock": 3,
                "seller_returns": 1,
                "buyer_reverse_in_transit": 0,
                "compensated": 1,
                "accounted": 10,
                "calculated_missing": 2,
                "surplus": 0,
                "complete": True,
                "reason": "gap",
                "custody_basis": "quantityAccepted",
            }
        ],
    }


def catalog_rows() -> list[dict[str, object]]:
    return [
        {
            "sku_key": "sku_id:77",
            "sku_id": 77,
            "barcode": "1000000000077",
            "price": 125000,
            "commission": 17,
        }
    ]


def _ledger_row(
    index: int,
    *,
    accepted: int,
    gap: int,
) -> dict[str, object]:
    accounted = int(accepted) - int(gap)
    return {
        "sku_key": f"sku_id:{10_000 + index}",
        "product_id": 20_000 + index,
        "product_title": f"Product {index}",
        "sku_title": f"Variant {index}",
        "sku_id": 10_000 + index,
        "barcode": f"1000000{10_000 + index}",
        "invoice_accepted": accepted,
        "total_sold": accounted,
        "fbs_dbs_sold": 0,
        "fbo_sold": accounted,
        "current_stock": 0,
        "seller_returns": 0,
        "buyer_reverse_in_transit": 0,
        "compensated": 0,
        "accounted": accounted,
        "calculated_missing": gap,
        "surplus": 0,
        "complete": True,
        "reason": "gap" if gap else "balanced",
        "custody_basis": "quantityAccepted",
    }


def _incomplete_investigation_status(
    diagnostics: list[dict[str, object]],
) -> dict[str, object]:
    status = movement_status()
    candidate_rows = [row for row in diagnostics if row["calculated_missing"]]
    status.update(
        {
            "history_movement_candidate_rows": len(candidate_rows),
            "history_movement_candidate_units": sum(
                int(row["calculated_missing"]) for row in candidate_rows
            ),
            "history_movement_authoritative": False,
            "history_movement_partial": True,
            "history_partial_verified": True,
            "history_authoritative": False,
            "history_sources_loaded": False,
            "history_catalog_complete": True,
            "history_catalog_duplicate_conflicts": 0,
            "history_verified_lower_bound_diagnostic": False,
            "history_flow_invoice_invalid_lines": 1,
            "history_flow_unmapped_outbound": 43,
            "history_flow_ambiguous_outbound": 0,
            "history_flow_incomplete_skus": 0,
            "history_flow_shipped_units": sum(
                int(row["invoice_accepted"]) for row in diagnostics
            ),
            "history_sku_diagnostics": diagnostics,
            "history_error": "flow_sources_incomplete_partial_rows",
        }
    )
    return status


class HistoricalFboCandidateProjectionTests(unittest.TestCase):
    def test_r111_diagnostics_become_non_claim_candidate_rows(self) -> None:
        status = movement_status()
        source_rows = catalog_rows()
        candidates = historical_fbo_candidate_rows(status, source_rows)

        self.assertEqual(len(candidates), 1)
        candidate = candidates[0]
        self.assertEqual(candidate["accepted"], 12)
        self.assertEqual(candidate["accounted"], 10)
        self.assertEqual(candidate["gap"], 2)
        self.assertEqual(candidate["price"], 125000)
        self.assertEqual(candidate["commission"], 17)
        self.assertFalse(candidate["confirmed_loss"])
        self.assertFalse(candidate["claim_eligible"])
        self.assertFalse(candidate["candidate_notification_eligible"])

        rows, summary = prepare_loss_candidate_rows(candidates)
        self.assertEqual(summary["candidate_basis"], "historical_fbo_movement_gap")
        self.assertEqual(summary["rows"], 1)
        self.assertEqual(summary["quantity"], 2)
        self.assertEqual(summary["known_estimated_value"], 207500)
        self.assertFalse(summary["claim_eligible"])
        self.assertFalse(summary["candidate_notification_eligible"])
        caption = loss_candidate_caption("ru", summary)
        self.assertIn("Возможные потери FBO", caption)
        self.assertIn("Подробная сверка", caption)
        self.assertNotIn("реестр не получен", caption)
        self.assertNotIn("не подтвержд", caption.casefold())

        claim_rows, claim_summary = prepare_compensation_rows(
            candidates,
            kind="loss",
        )
        self.assertEqual(claim_rows, [])
        self.assertEqual(claim_summary["quantity"], 0)

        manual_rows, manual_summary = prepare_manual_loss_claim_rows([], rows)
        self.assertEqual(manual_summary["rows"], 1)
        self.assertEqual(manual_summary["quantity"], 2)
        self.assertEqual(manual_summary["possible_quantity"], 2)
        self.assertEqual(manual_rows[0]["compensation"], 103750)
        self.assertEqual(manual_rows[0]["total"], 207500)
        self.assertEqual(
            manual_rows[0]["manual_claim_source"],
            "possible_loss",
        )
        self.assertFalse(manual_rows[0]["claim_eligible"])

    def test_manual_claim_adapter_rechecks_candidate_arithmetic(self) -> None:
        candidates = historical_fbo_candidate_rows(
            movement_status(),
            catalog_rows(),
        )
        rows, _summary = prepare_loss_candidate_rows(candidates)
        rows[0]["accounted"] = 9
        claim_rows, claim_summary = prepare_manual_loss_claim_rows([], rows)
        self.assertEqual(claim_rows, [])
        self.assertEqual(claim_summary["quantity"], 0)

    def test_projection_fails_closed_on_contract_or_arithmetic_change(self) -> None:
        cases: list[tuple[str, object]] = [
            ("history_truth_result_layer", "official_confirmed"),
            ("history_formula_version", 110),
            ("history_flow_custody_basis", "quantityToStock"),
            ("history_movement_candidate_units", 3),
        ]
        for field, value in cases:
            with self.subTest(field=field):
                status = movement_status()
                status[field] = value
                self.assertEqual(
                    historical_fbo_candidate_rows(status, catalog_rows()),
                    [],
                )
        for field, value in (
            ("accounted", 9),
            ("complete", False),
            ("fbs_dbs_sold", 3),
            ("invoice_accepted", 12.5),
        ):
            with self.subTest(diagnostic_field=field):
                status = copy.deepcopy(movement_status())
                status["history_sku_diagnostics"][0][field] = value  # type: ignore[index]
                self.assertEqual(
                    historical_fbo_candidate_rows(status, catalog_rows()),
                    [],
                )

    def test_incomplete_outbound_mapping_cannot_publish_large_false_gap(
        self,
    ) -> None:
        diagnostics = [
            _ledger_row(
                index,
                accepted=(279 if index < 294 else 388),
                gap=(217 if index < 294 else 171),
            )
            for index in range(295)
        ]
        status = _incomplete_investigation_status(diagnostics)

        self.assertEqual(status["history_movement_candidate_units"], 63_969)
        self.assertEqual(status["history_flow_shipped_units"], 82_414)

        self.assertEqual(
            historical_fbo_candidate_rows(status),
            [],
        )

    def test_small_revalidated_incomplete_window_remains_visible(self) -> None:
        candidate_rows = [
            _ledger_row(
                index,
                accepted=(587 if index < 94 else 609),
                gap=(2 if index < 94 else 11),
            )
            for index in range(95)
        ]
        balanced_rows = [
            _ledger_row(
                95 + index,
                accepted=(298 if index == 0 else 162),
                gap=0,
            )
            for index in range(222)
        ]
        status = _incomplete_investigation_status(
            candidate_rows + balanced_rows
        )

        self.assertEqual(status["history_movement_candidate_rows"], 95)
        self.assertEqual(status["history_movement_candidate_units"], 199)
        self.assertEqual(status["history_flow_shipped_units"], 91_887)

        candidates = historical_fbo_candidate_rows(status)

        self.assertEqual(len(candidates), 95)
        self.assertEqual(sum(int(row["gap"]) for row in candidates), 199)
        self.assertTrue(
            all(
                row["candidate_scope"]
                == "bounded_incomplete_investigation"
                for row in candidates
            )
        )
        self.assertTrue(all(row["investigation_only"] for row in candidates))
        self.assertTrue(all(row["claim_eligible"] is False for row in candidates))
        self.assertTrue(
            all(
                row["candidate_notification_eligible"] is False
                for row in candidates
            )
        )

    def test_invoice_only_partial_scope_keeps_verified_lower_bound(self) -> None:
        status = movement_status()
        status.update(
            {
                "history_movement_authoritative": False,
                "history_movement_partial": True,
                "history_partial_verified": True,
                "history_authoritative": False,
                "history_sources_loaded": True,
                "history_catalog_complete": True,
                "history_verified_lower_bound_diagnostic": True,
                "history_flow_invoice_invalid_lines": 1,
                "history_flow_unmapped_outbound": 0,
                "history_flow_ambiguous_outbound": 0,
                "history_flow_incomplete_skus": 0,
                "history_partial_candidate_rows_data": [
                    {"sku_id": 77, "missing": 2}
                ],
            }
        )

        candidates = historical_fbo_candidate_rows(status, catalog_rows())
        self.assertEqual(len(candidates), 1)
        self.assertEqual(candidates[0]["gap"], 2)
        self.assertFalse(candidates[0]["claim_eligible"])

    def test_historical_workbook_uses_seller_pro_loss_design(self) -> None:
        candidates = historical_fbo_candidate_rows(
            movement_status(),
            catalog_rows(),
        )
        rows, _summary = prepare_loss_candidate_rows(candidates)
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "possible-fbo-losses.xlsx"
            build_loss_candidate_workbook(rows, output, lang="ru")
            workbook = load_workbook(output, data_only=False)
            try:
                sheet = workbook.active
                self.assertEqual(sheet.title, "Возможные потери FBO")
                self.assertEqual(
                    sheet["A1"].value,
                    "ZUMIQ  ·  ВОЗМОЖНЫЕ ПОТЕРИ FBO",
                )
                self.assertIn("1 SKU  ·  2 ед.", sheet["A2"].value)
                self.assertEqual(sheet["D3"].value, "Принято FBO (quantityAccepted)")
                self.assertEqual(sheet["M3"].value, "Возможные потери")
                self.assertEqual(sheet["D4"].value, 12)
                self.assertEqual(sheet["G4"].value, 5)
                self.assertEqual(sheet["L4"].value, 10)
                self.assertEqual(sheet["M4"].value, 2)
                self.assertEqual(sheet["R4"].value, "Возможная потеря")
                self.assertEqual(sheet["M5"].value, 2)
                self.assertEqual(sheet["Q5"].value, 207500)
                self.assertEqual(sheet["C4"].data_type, "s")
                self.assertEqual(sheet["C4"].number_format, "@")
                self.assertEqual(sheet["A1"].fill.fgColor.rgb, "001E3A5F")
                self.assertEqual(sheet["M4"].fill.fgColor.rgb, "00FFF1E6")
            finally:
                workbook.close()
            preview = load_workbook(output, data_only=True)
            try:
                self.assertEqual(preview.active["M5"].value, 2)
                self.assertEqual(preview.active["Q5"].value, 207500)
            finally:
                preview.close()

    def test_historical_workbook_total_is_preview_safe_across_rows(self) -> None:
        quantities = [2, 1, 1, 1, 1, 1, 1, 1, 1]
        rows = [
            {
                "title": f"Product {index}",
                "sku": f"SKU-{index}",
                "barcode": f"10000000000{index:02d}",
                "accepted": quantity,
                "total_sold": 0,
                "fbs_dbs_sold": 0,
                "fbo_sold": 0,
                "current_stock": 0,
                "seller_returns": 0,
                "buyer_reverse_in_transit": 0,
                "compensated": 0,
                "accounted": 0,
                "quantity": quantity,
                "estimated_compensation": 100,
                "estimated_value": quantity * 100,
                "evidence_level": "calculated_fbo_movement_gap",
                "data_source": "historical_fbo_reconciliation",
            }
            for index, quantity in enumerate(quantities, start=1)
        ]
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "preview-safe-total.xlsx"
            build_loss_candidate_workbook(rows, output, lang="uz")
            preview = load_workbook(output, data_only=True)
            try:
                total_row = preview.active.max_row
                self.assertEqual(preview.active.cell(total_row, 13).value, 10)
                self.assertEqual(preview.active.cell(total_row, 17).value, 1000)
                self.assertEqual(preview.active.cell(total_row, 13).data_type, "n")
            finally:
                preview.close()


class ClientCandidateRouteTests(unittest.IsolatedAsyncioTestCase):
    async def test_manual_claim_route_includes_possible_fbo_losses(self) -> None:
        client = object()
        status = movement_status()
        status.update(
            {
                "loss_truth_snapshot": None,
                "damage_truth_snapshot": None,
                "missing_data_available": False,
                "missing_source": "historical_fbo_reconciliation",
                "truncated_filters": [],
            }
        )
        answer = AsyncMock()
        api_error = AsyncMock()
        message = SimpleNamespace(answer_document=AsyncMock())
        xlsx_rows: list[list[dict[str, object]]] = []
        docx_rows: list[list[dict[str, object]]] = []

        def fake_xlsx(
            rows: list[dict[str, object]],
            output: Path,
            **_kwargs: object,
        ) -> Path:
            xlsx_rows.append(copy.deepcopy(rows))
            Path(output).write_bytes(b"xlsx")
            return Path(output)

        def fake_docx(
            rows: list[dict[str, object]],
            output: Path,
            **_kwargs: object,
        ) -> Path:
            docx_rows.append(copy.deepcopy(rows))
            Path(output).write_bytes(b"docx")
            return Path(output)

        with (
            patch.object(
                main,
                "require_connection",
                new=AsyncMock(return_value=(123, client, 41000)),
            ),
            patch.object(
                main,
                "require_premium_subscription",
                new=AsyncMock(return_value=True),
            ),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "stock_menu_for_message", return_value=None),
            patch.object(main, "answer_message", new=answer),
            patch.object(
                main,
                "_load_all_time_loss_rows",
                new=AsyncMock(return_value=(catalog_rows(), [])),
            ),
            patch.object(main, "_loss_report_scan_status", return_value=status),
            patch.object(main, "build_compensation_workbook", new=fake_xlsx),
            patch.object(main, "build_claim_docx", new=fake_docx),
            patch.object(main, "validate_xlsx_file", side_effect=lambda path: path),
            patch.object(main, "validate_docx_file", side_effect=lambda path: path),
            patch.object(main, "enforce_private_file", return_value=None),
            patch.object(main, "send_api_error", new=api_error),
        ):
            await main.loss_claim_documents(message, SimpleNamespace())

        self.assertEqual(len(xlsx_rows), 1)
        self.assertEqual(len(docx_rows), 1)
        self.assertEqual(docx_rows[0][0]["quantity"], 2)
        self.assertEqual(
            docx_rows[0][0]["manual_claim_source"],
            "possible_loss",
        )
        self.assertEqual(message.answer_document.await_count, 2)
        sent_names = [
            call.args[0].filename
            for call in message.answer_document.await_args_list
        ]
        self.assertTrue(any(name.endswith(".xlsx") for name in sent_names))
        self.assertTrue(any(name.endswith(".docx") for name in sent_names))
        self.assertFalse(any(name.endswith(".pdf") for name in sent_names))
        self.assertIn("Word-претензии", answer.await_args_list[0].args[1])
        final_text = answer.await_args_list[-1].args[1]
        self.assertIn("возможные потери FBO: 2 шт.", final_text)
        self.assertIn("В отдельном заявлении на сверку указаны возможные потери FBO", final_text)
        self.assertIn("пустые поля для реквизитов продавца", final_text)
        self.assertNotIn("документ по потерям не создан", final_text)
        api_error.assert_not_awaited()

    async def test_lost_goods_sends_candidates_only_on_explicit_request(self) -> None:
        client = object()
        status = movement_status()
        status["loss_truth_snapshot"] = None
        candidate_sender = AsyncMock(return_value=True)
        answer = AsyncMock()
        api_error = AsyncMock()
        with (
            patch.object(
                main,
                "require_connection",
                new=AsyncMock(return_value=(123, client, 41000)),
            ),
            patch.object(
                main,
                "require_premium_subscription",
                new=AsyncMock(return_value=True),
            ),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "stock_menu_for_message", return_value=None),
            patch.object(main, "answer_message", new=answer),
            patch.object(
                main,
                "_load_all_time_loss_rows",
                new=AsyncMock(
                    return_value=(catalog_rows(), ["HISTORY_INCOMPLETE"])
                ),
            ),
            patch.object(main, "_loss_report_scan_status", return_value=status),
            patch.object(
                main,
                "_send_loss_candidate_register",
                new=candidate_sender,
            ),
            patch.object(main, "send_api_error", new=api_error),
        ):
            await main._send_compensation_register(
                SimpleNamespace(),
                kind="loss",
            )

        candidate_sender.assert_awaited_once()
        kwargs = candidate_sender.await_args.kwargs
        self.assertEqual(kwargs["shop_id"], 41000)
        self.assertEqual(len(kwargs["source_rows"]), 1)
        self.assertFalse(kwargs["source_rows"][0]["confirmed_loss"])
        self.assertFalse(kwargs["source_rows"][0]["claim_eligible"])
        api_error.assert_not_awaited()

    async def test_damage_route_never_sends_fbo_loss_candidates(self) -> None:
        client = object()
        status = movement_status()
        status["damage_truth_snapshot"] = None
        candidate_sender = AsyncMock(return_value=True)
        with (
            patch.object(
                main,
                "require_connection",
                new=AsyncMock(return_value=(123, client, 41000)),
            ),
            patch.object(
                main,
                "require_premium_subscription",
                new=AsyncMock(return_value=True),
            ),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "stock_menu_for_message", return_value=None),
            patch.object(main, "answer_message", new=AsyncMock()),
            patch.object(
                main,
                "_load_all_time_loss_rows",
                new=AsyncMock(return_value=(catalog_rows(), [])),
            ),
            patch.object(main, "_loss_report_scan_status", return_value=status),
            patch.object(
                main,
                "_send_loss_candidate_register",
                new=candidate_sender,
            ),
            patch.object(main, "send_api_error", new=AsyncMock()),
        ):
            await main._send_compensation_register(
                SimpleNamespace(),
                kind="damage",
            )

        candidate_sender.assert_not_awaited()


if __name__ == "__main__":
    unittest.main(verbosity=2)
