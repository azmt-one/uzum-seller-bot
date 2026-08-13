from __future__ import annotations

import unittest

from loss_monitoring import (
    compensation_report_loading_text,
    empty_loss_report_text,
    finalize_loss_scan,
    infer_fbo_missing_from_stock_balance,
    loss_rows_from_snapshot,
    loss_report_source_note,
    merge_loss_products,
    missing_quantity_is_reportable,
    new_loss_scan_status,
    observe_loss_quantities,
    preserve_unavailable_quantities,
    stock_balance_candidate_rows,
    stock_balance_source_note,
)


class LossMonitoringSafetyTests(unittest.TestCase):
    def test_only_contract_fields_are_accepted(self) -> None:
        observed = observe_loss_quantities(
            {"shortageQuantity": 3, "damagedQuantity": 1}
        )
        self.assertFalse(observed.missing_available)
        self.assertFalse(observed.defected_available)

    def test_positive_quantity_missing_is_reportable(self) -> None:
        observed = observe_loss_quantities({"quantityMissing": 3})
        self.assertTrue(missing_quantity_is_reportable(observed))

    def test_zero_quantity_missing_is_not_reportable(self) -> None:
        observed = observe_loss_quantities({"quantityMissing": 0})
        self.assertTrue(observed.missing_available)
        self.assertFalse(missing_quantity_is_reportable(observed))

    def test_invalid_nonfinite_and_fractional_values_are_rejected(self) -> None:
        for value in ("NaN", "Infinity", -1, 1.5):
            observed = observe_loss_quantities({"quantityMissing": value})
            self.assertIsNone(observed.missing)
            self.assertFalse(missing_quantity_is_reportable(observed))

    def test_complete_stock_balance_gap_is_audited_not_promoted(self) -> None:
        source = {
            "quantityCreated": 10,
            "quantityActive": 9,
            "quantityAdditional": 0,
            "quantityOnPhotoStudio": 0,
            "quantityArchived": 0,
            "quantitySold": 0,
            "quantityReturned": 0,
            "quantityDefected": 0,
            "quantityPending": 0,
        }
        observed = infer_fbo_missing_from_stock_balance(source)
        self.assertEqual(observed.missing, 1)
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        merge_loss_products(
            [
                {
                    "productId": 1,
                    "title": "X",
                    "skuList": [dict(source, skuId=1)],
                }
            ],
            "ALL",
            source="seller_openapi",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: str(row["sku_id"]),
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        finalize_loss_scan(
            list(merged.values()),
            scan_status=status,
            shop_id=1,
            filters=("ALL",),
            unavailable_filters=(),
            force_refresh=False,
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(merged, {})
        self.assertFalse(status["missing_data_available"])
        self.assertFalse(status["stock_balance_model_supported"])
        self.assertEqual(status["stock_balance_untrusted_gap_rows"], 1)
        self.assertEqual(status["stock_balance_untrusted_gap_units"], 1)

    def test_counter_audit_is_deduplicated_by_sku(self) -> None:
        source = {
            "skuId": 1,
            "barcode": 1000000000001,
            "quantityCreated": 10,
            "quantityActive": 9,
            "quantityAdditional": 0,
            "quantityOnPhotoStudio": 0,
            "quantityArchived": 0,
            "quantitySold": 0,
            "quantityReturned": 0,
            "quantityDefected": 0,
            "quantityPending": 0,
        }
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        common = {
            "source": "seller_openapi",
            "language": "ru",
            "merged": merged,
            "scan_status": status,
            "row_key": lambda row: str(row["sku_id"]),
            "quantity": lambda row, key: max(0, int(row.get(key) or 0)),
        }
        product = {"productId": 1, "title": "X", "skuList": [source]}
        merge_loss_products([product], "ALL", **common)
        merge_loss_products([product], "DEFECTED", **common)
        finalize_loss_scan(
            list(merged.values()),
            scan_status=status,
            shop_id=1,
            filters=("ALL", "DEFECTED"),
            unavailable_filters=(),
            force_refresh=True,
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(status["stock_balance_rows_scanned"], 1)
        self.assertEqual(status["stock_balance_candidate_rows"], 0)
        self.assertEqual(status["stock_balance_candidate_units"], 0)
        self.assertEqual(status["stock_balance_duplicate_conflicts"], 0)
        self.assertNotIn("_stock_balance_diagnostics", status)
        self.assertEqual(merged, {})
        self.assertEqual(status["stock_balance_untrusted_gap_rows"], 1)
        self.assertEqual(status["stock_balance_untrusted_gap_units"], 1)
        self.assertEqual(len(status["stock_counter_diagnostics"]), 1)
        self.assertEqual(stock_balance_candidate_rows(status), [])

    def test_stock_balance_conflicting_duplicate_is_not_a_candidate(self) -> None:
        def product(active: int) -> dict[str, object]:
            return {
                "productId": 1,
                "title": "X",
                "skuList": [
                    {
                        "skuId": 1,
                        "quantityCreated": 10,
                        "quantityActive": active,
                        "quantityAdditional": 0,
                        "quantityOnPhotoStudio": 0,
                        "quantityArchived": 0,
                        "quantitySold": 0,
                        "quantityReturned": 0,
                        "quantityDefected": 0,
                        "quantityPending": 0,
                    }
                ],
            }

        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        common = {
            "source": "seller_openapi",
            "language": "ru",
            "merged": merged,
            "scan_status": status,
            "row_key": lambda row: str(row["sku_id"]),
            "quantity": lambda row, key: max(0, int(row.get(key) or 0)),
        }
        merge_loss_products([product(9)], "ALL", **common)
        merge_loss_products([product(8)], "ARCHIVE", **common)
        finalize_loss_scan(
            [],
            scan_status=status,
            shop_id=1,
            filters=("ALL", "ARCHIVE"),
            unavailable_filters=(),
            force_refresh=True,
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(status["stock_balance_rows_scanned"], 1)
        self.assertEqual(status["stock_balance_candidate_rows"], 0)
        self.assertEqual(status["stock_balance_duplicate_conflicts"], 1)
        self.assertEqual(stock_balance_candidate_rows(status), [])

    def test_counter_audit_keeps_metadata_outside_user_report(self) -> None:
        raw = {
            "skuId": 77,
            "barcode": "1000000000077",
            "sellerItemCode": "SELLER-77",
            "price": 125000,
            "commission": 17,
            "quantityCreated": 12,
            "quantityActive": 10,
            "quantityAdditional": 0,
            "quantityOnPhotoStudio": 0,
            "quantityArchived": 0,
            "quantitySold": 0,
            "quantityReturned": 0,
            "quantityDefected": 0,
            "quantityPending": 0,
            "quantityMissing": 0,
        }
        status = new_loss_scan_status()
        merged: dict[str, dict[str, object]] = {}
        merge_loss_products(
            [{"productId": 7, "title": "Universal product", "skuList": [raw]}],
            "ALL",
            source="seller_openapi",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: f"sku:{row['sku_id']}",
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        finalize_loss_scan(
            list(merged.values()),
            scan_status=status,
            shop_id=999,
            filters=("ALL",),
            unavailable_filters=(),
            force_refresh=False,
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(merged, {})
        self.assertEqual(len(status["stock_counter_diagnostics"]), 1)
        audit = status["stock_counter_diagnostics"][0]
        self.assertEqual(audit["product_title"], "Universal product")
        self.assertEqual(str(audit["sku_id"]), "77")
        self.assertEqual(str(audit["barcode"]), "1000000000077")
        self.assertEqual(audit["audit_gap"], 2)
        self.assertEqual(audit["official_missing"], 0)
        self.assertEqual(stock_balance_candidate_rows(status), [])

    def test_positive_official_missing_is_not_duplicated_as_candidate(self) -> None:
        raw = {
            "skuId": 77,
            "quantityCreated": 12,
            "quantityActive": 10,
            "quantityAdditional": 0,
            "quantityOnPhotoStudio": 0,
            "quantityArchived": 0,
            "quantitySold": 0,
            "quantityReturned": 0,
            "quantityDefected": 0,
            "quantityPending": 0,
            "quantityMissing": 2,
        }
        status = new_loss_scan_status()
        merged: dict[str, dict[str, object]] = {}
        merge_loss_products(
            [{"productId": 7, "title": "Official", "skuList": [raw]}],
            "ALL",
            source="seller_openapi",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: f"sku:{row['sku_id']}",
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        finalize_loss_scan(
            list(merged.values()),
            scan_status=status,
            shop_id=999,
            filters=("ALL",),
            unavailable_filters=(),
            force_refresh=False,
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(status["stock_balance_candidate_rows"], 0)
        self.assertEqual(stock_balance_candidate_rows(status), [])

    def test_tampered_candidate_balance_is_rejected(self) -> None:
        status = {
            "stock_balance_candidates": [
                {
                    "sku_key": "sku:1",
                    "created": 10,
                    "accounted": 9,
                    "gap": 4,
                }
            ]
        }
        self.assertEqual(stock_balance_candidate_rows(status), [])

    def test_manager_catalog_positive_quantity_is_labeled_precisely(self) -> None:
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        merge_loss_products(
            [
                {
                    "productId": 1,
                    "title": "X",
                    "skuList": [
                        {
                            "skuId": 1,
                            "quantityMissing": 2,
                            "quantityDefected": 0,
                        }
                    ],
                }
            ],
            "ARCHIVE",
            source="manager_cabinet",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: str(row["sku_id"]),
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(merged["1"]["missing"], 2)
        self.assertIn(
            "подтверждены в кабинете магазина",
            loss_report_source_note("ru", "manager_cabinet"),
        )
        self.assertNotIn(
            "quantityMissing",
            loss_report_source_note("ru", "manager_cabinet"),
        )

    def test_conflicting_duplicate_values_are_counted(self) -> None:
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        common = {
            "source": "seller_openapi",
            "language": "ru",
            "merged": merged,
            "scan_status": status,
            "row_key": lambda row: str(row["sku_id"]),
            "quantity": lambda row, key: max(0, int(row.get(key) or 0)),
        }
        merge_loss_products(
            [
                {
                    "productId": 1,
                    "title": "X",
                    "skuList": [{"skuId": 1, "quantityMissing": 2}],
                }
            ],
            "ALL",
            **common,
        )
        merge_loss_products(
            [
                {
                    "productId": 1,
                    "title": "X",
                    "skuList": [{"skuId": 1, "quantityMissing": 3}],
                }
            ],
            "ARCHIVE",
            **common,
        )
        self.assertEqual(merged["1"]["missing"], 3)
        self.assertEqual(status["quantity_conflicts"], 1)

    def test_unavailable_missing_field_clears_provenance_free_value(self) -> None:
        result = preserve_unavailable_quantities(
            {"x": {"missing_qty": 4}},
            {"x": {"missing_qty": 0}},
            missing_available=False,
            defected_available=True,
        )
        self.assertEqual(result["x"]["missing_qty"], 0)

    def test_provenance_free_old_snapshot_is_never_returned_to_client(self) -> None:
        rows = loss_rows_from_snapshot(
            {
                "sku:77": {
                    "product_title": "Old calculated row",
                    "missing_qty": 999,
                }
            }
        )

        self.assertEqual(rows, [])

    def test_history_source_note_warns_that_it_is_diagnostic(self) -> None:
        self.assertIn(
            "диагностики",
            stock_balance_source_note("ru", "historical_fbo_diagnostic"),
        )

    def test_calculated_balance_note_rejects_loss_inference(self) -> None:
        note = loss_report_source_note("ru", "calculated_fbo_balance")
        self.assertIn("не используется как потеря", note)
        self.assertIn("не образуют единый исторический баланс", note)

    def test_incomplete_history_report_hides_internal_diagnostics(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=41000,
            lang="ru",
            status={
                "missing_data_available": False,
                "history_attempted": True,
                "history_error": "diagnostic_only",
            },
            unavailable_filters=[],
        )
        self.assertIn("Точная проверка потерь недоступна", text)
        self.assertIn("не показывает ложный ноль", text)
        self.assertNotIn("потерь нет", text.lower())
        self.assertNotIn("quantityMissing", text)
        self.assertNotIn("diagnostic_only", text)
        self.assertNotIn("Excel", text)

    def test_incomplete_history_report_uzbek_is_also_client_friendly(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=41000,
            lang="uz",
            status={
                "missing_data_available": False,
                "history_attempted": True,
                "history_error": "diagnostic_only",
            },
            unavailable_filters=[],
        )
        self.assertIn("Yo‘qotishlarni aniq tekshirib bo‘lmadi", text)
        self.assertIn("yolg‘on nol", text)
        self.assertNotIn("diagnostic_only", text)
        self.assertNotIn("Excel", text)

    def test_complete_legacy_history_zero_is_not_trusted(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=41000,
            lang="ru",
            status={
                "missing_data_available": False,
                "history_attempted": True,
                "history_authoritative": True,
                "history_current_skus": 528,
                "history_complete_skus": 528,
            },
            unavailable_filters=[],
        )
        self.assertIn("Точная проверка потерь недоступна", text)
        self.assertIn("не показывает ложный ноль", text)
        self.assertNotIn("Потерянных товаров не найдено", text)

    def test_complete_history_source_note_explains_counter_ledger(self) -> None:
        note = stock_balance_source_note(
            "ru", "historical_fbo_reconciliation"
        )
        self.assertIn("полной сверке FBO", note)
        self.assertIn("накопительные продажи FBO", note)
        self.assertIn("FBS/DBS отделены", note)
        self.assertIn("решение о компенсации принимает Uzum", note)

    def test_loading_message_does_not_promise_an_excel_file(self) -> None:
        text = compensation_report_loading_text(kind="loss", lang="ru")
        self.assertEqual(text, "⌛ Проверяю потерянные товары...")
        self.assertNotIn("Excel", text)

    def test_authoritative_history_zero_is_not_called_uzum_confirmed(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=41000,
            lang="ru",
            status={
                "missing_data_available": True,
                "missing_source": "historical_fbo_reconciliation",
            },
            unavailable_filters=[],
        )
        self.assertIn("Полная FBO-сверка завершена", text)
        self.assertIn("Расчётных потерь не найдено", text)
        self.assertNotIn("Uzum подтвердил", text)

    def test_api_only_shop_gets_full_connection_instruction(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=31492,
            lang="ru",
            status={
                "missing_data_available": False,
                "cabinet_access_required": True,
                "cabinet_fallback_error": "manager_connection_required",
            },
            unavailable_filters=[],
        )
        self.assertIn("полное подключение API + менеджер", text)
        self.assertNotIn("quantityMissing", text)
        self.assertNotIn("diagnostic_only", text)

    def test_calculated_gap_is_hidden_from_client_result(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=31492,
            lang="ru",
            status={
                "missing_data_available": False,
                "stock_balance_candidate_rows": 3,
                "stock_balance_candidate_units": 4,
                "cabinet_access_required": True,
                "cabinet_fallback_error": "manager_connection_required",
            },
            unavailable_filters=[],
        )
        self.assertNotIn("3 SKU / 4 шт.", text)
        self.assertNotIn("расчётное расхождение", text)
        self.assertIn("полное подключение API + менеджер", text)

    def test_complete_zero_balance_is_not_treated_as_proof(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=31492,
            lang="ru",
            status={
                "missing_data_available": False,
                "stock_balance_rows_scanned": 8,
                "stock_balance_complete_rows": 8,
                "stock_balance_inconsistent_rows": 0,
                "cabinet_access_required": True,
                "cabinet_fallback_error": "manager_connection_required",
            },
            unavailable_filters=[],
        )
        self.assertIn("Для точной проверки нужен менеджер", text)
        self.assertNotIn("Потерянных товаров не найдено", text)
        self.assertIn("API + менеджер", text)

    def test_partial_zero_balance_does_not_overstate_result(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=31492,
            lang="ru",
            status={
                "missing_data_available": False,
                "stock_balance_rows_scanned": 8,
                "stock_balance_complete_rows": 7,
                "stock_balance_inconsistent_rows": 0,
            },
            unavailable_filters=["ARCHIVE"],
        )
        self.assertIn("Точная проверка потерь недоступна", text)
        self.assertIn("не показывает ложный ноль", text)
        self.assertNotIn("Потерянные товары не обнаружены", text)

    def test_wrong_manager_shop_access_gets_reconnect_instruction(self) -> None:
        text = empty_loss_report_text(
            kind="loss",
            shop_id=31492,
            lang="ru",
            status={
                "missing_data_available": False,
                "cabinet_fallback_attempted": True,
                "cabinet_fallback_error": "cabinet_403_forbidden",
            },
            unavailable_filters=["CABINET_ALL"],
        )
        self.assertIn("именно к этому магазину", text)
        self.assertNotIn("403", text)

    def test_quantity_defected_contract_field_is_supported(self) -> None:
        observed = observe_loss_quantities({"quantityDefected": 2})
        self.assertTrue(observed.defected_available)
        self.assertEqual(observed.defected, 2)

    def test_absent_contract_fields_are_not_zero(self) -> None:
        observed = observe_loss_quantities({"quantityActive": 7})
        self.assertFalse(observed.missing_available)
        self.assertFalse(observed.defected_available)
        self.assertIsNone(observed.missing)

    def test_stale_confirmed_source_is_labeled(self) -> None:
        self.assertIn(
            "последние подтверждённые",
            loss_report_source_note(
                "ru",
                "last_known_snapshot",
                stale=True,
            ),
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
