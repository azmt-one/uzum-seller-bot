from __future__ import annotations

import unittest

from seller_reports import prepare_compensation_rows
from loss_monitoring import (
    finalize_loss_scan,
    infer_fbo_missing_from_stock_balance,
    loss_report_source_note,
    merge_loss_products,
    missing_quantity_is_reportable,
    new_loss_scan_status,
    observe_loss_quantities,
    preserve_unavailable_quantities,
    stock_balance_source_note,
)


class LossMonitoringTests(unittest.TestCase):
    @staticmethod
    def _complete_balance(**overrides: int) -> dict[str, int]:
        source = {
            "quantityCreated": 20,
            "quantityActive": 5,
            "quantityAdditional": 1,
            "quantityOnPhotoStudio": 1,
            "quantityArchived": 2,
            "quantitySold": 7,
            "quantityReturned": 1,
            "quantityDefected": 1,
            "quantityPending": 1,
            "quantityMissing": 0,
            "quantityFbs": 99,
        }
        source.update(overrides)
        return source

    def test_deprecated_zero_is_observed_but_not_reportable(self) -> None:
        observed = observe_loss_quantities(
            {"quantityMissing": 0, "quantityDefected": 2}
        )
        self.assertTrue(observed.missing_available)
        self.assertTrue(observed.defected_available)
        self.assertEqual(observed.missing, 0)
        self.assertEqual(observed.defected, 2)
        self.assertFalse(missing_quantity_is_reportable(observed))

    def test_positive_deprecated_value_remains_reportable(self) -> None:
        observed = observe_loss_quantities({"quantityMissing": 3})
        self.assertTrue(missing_quantity_is_reportable(observed))

    def test_compatibility_aliases_are_supported(self) -> None:
        observed = observe_loss_quantities(
            {"shortageQuantity": "3", "damagedQuantity": "1"}
        )
        self.assertEqual(observed.missing, 3)
        self.assertEqual(observed.defected, 1)

    def test_absent_fields_are_not_treated_as_zero(self) -> None:
        observed = observe_loss_quantities({"quantityActive": 15})
        self.assertFalse(observed.missing_available)
        self.assertFalse(observed.defected_available)
        self.assertIsNone(observed.missing)
        self.assertIsNone(observed.defected)

    def test_missing_api_field_preserves_last_known_counter(self) -> None:
        previous = {
            "sku_id:10": {"missing_qty": 4, "defected_qty": 1},
        }
        current = {
            "sku_id:10": {"missing_qty": 0, "defected_qty": 2},
        }
        merged = preserve_unavailable_quantities(
            previous,
            current,
            missing_available=False,
            defected_available=True,
        )
        self.assertEqual(merged["sku_id:10"]["missing_qty"], 4)
        self.assertEqual(merged["sku_id:10"]["defected_qty"], 2)

    def test_complete_fbo_balance_recovers_deprecated_missing_counter(self) -> None:
        observed = infer_fbo_missing_from_stock_balance(
            self._complete_balance()
        )
        self.assertTrue(observed.complete)
        self.assertTrue(observed.consistent)
        self.assertEqual(observed.created, 20)
        self.assertEqual(observed.accounted, 19)
        self.assertEqual(observed.missing, 1)

    def test_fbs_stock_is_not_subtracted_from_fbo_lifecycle(self) -> None:
        observed = infer_fbo_missing_from_stock_balance(
            self._complete_balance(quantityFbs=10_000)
        )
        self.assertEqual(observed.missing, 1)

    def test_incomplete_balance_never_guesses_a_loss(self) -> None:
        source = self._complete_balance()
        source.pop("quantityPending")
        observed = infer_fbo_missing_from_stock_balance(source)
        self.assertFalse(observed.complete)
        self.assertIsNone(observed.consistent)
        self.assertIsNone(observed.missing)
        self.assertIn("quantityPending", observed.unavailable_fields)

    def test_over_accounted_balance_is_rejected(self) -> None:
        observed = infer_fbo_missing_from_stock_balance(
            self._complete_balance(quantityActive=50)
        )
        self.assertTrue(observed.complete)
        self.assertFalse(observed.consistent)
        self.assertIsNone(observed.missing)

    def test_merge_uses_stock_balance_and_marks_auditable_source(self) -> None:
        raw = self._complete_balance()
        raw.update(
            {
                "skuId": 410001,
                "barcode": "1000075834585",
                "price": 160000,
                "commission": 10,
            }
        )
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        merge_loss_products(
            [{"productId": 41000, "title": "Control", "skuList": [raw]}],
            "ALL",
            source="seller_openapi",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: f"sku_id:{row['sku_id']}",
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(len(merged), 1)
        row = merged["sku_id:410001"]
        self.assertEqual(row["missing"], 1)
        self.assertEqual(
            row["missing_source"],
            "seller_openapi_stock_balance",
        )
        self.assertEqual(row["quantity_created"], 20)
        self.assertEqual(row["quantity_accounted"], 19)
        self.assertTrue(status["missing_data_available"])
        self.assertEqual(
            status["missing_source"],
            "seller_openapi_stock_balance",
        )

    def test_finalize_scan_preserves_candidate_totals_and_sorting(self) -> None:
        rows = [
            {
                "product_title": "B",
                "missing": 1,
                "defected": 0,
                "missing_source": "seller_openapi_stock_balance",
            },
            {"product_title": "A", "missing": 0, "defected": 2},
        ]
        status = new_loss_scan_status()
        finalize_loss_scan(
            rows,
            scan_status=status,
            shop_id=41000,
            filters=("ALL",),
            unavailable_filters=(),
            force_refresh=True,
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        self.assertEqual(status["stock_balance_candidate_rows"], 1)
        self.assertEqual(status["stock_balance_candidate_units"], 1)
        self.assertEqual([row["product_title"] for row in rows], ["A", "B"])

    def test_stock_balance_source_note_is_localized_and_optional(self) -> None:
        self.assertIn("FBO", stock_balance_source_note("ru", "mixed"))
        self.assertIn(
            "Yo‘qotishlar",
            stock_balance_source_note("uz", "seller_openapi_stock_balance"),
        )
        self.assertEqual(stock_balance_source_note("ru", "manager_cabinet"), "")

    def test_simple_report_source_note_preserves_priority(self) -> None:
        self.assertIn(
            "менеджерский API",
            loss_report_source_note("ru", "manager_cabinet", stale=True),
        )
        self.assertIn(
            "последние подтверждённые",
            loss_report_source_note("ru", "last_known_snapshot", stale=True),
        )
        self.assertEqual(
            loss_report_source_note("uz", "last_known_snapshot"),
            "",
        )

    def test_shop_41000_control_reconciles_five_skus_and_exact_total(self) -> None:
        controls = [
            ("1000075834585", 180850, 22, 1),
            ("1000075751813", 181875, 22.4, 1),
            ("1000075266744", 128000, 13.6, 1),
            ("1000050660413", 164244, 12.5, 2),
            ("1000060686977", 168880, 15, 1),
        ]
        products = []
        for index, (barcode, price, commission, missing) in enumerate(
            controls,
            start=1,
        ):
            raw = self._complete_balance(
                quantityCreated=100,
                quantityActive=99 - (missing - 1),
                quantityAdditional=0,
                quantityOnPhotoStudio=0,
                quantityArchived=0,
                quantitySold=0,
                quantityReturned=0,
                quantityDefected=0,
                quantityPending=0,
            )
            raw.update(
                {
                    "skuId": 410000 + index,
                    "barcode": barcode,
                    "price": price,
                    "commission": commission,
                }
            )
            products.append(
                {
                    "productId": 410000 + index,
                    "title": f"Контроль {index}",
                    "skuList": [raw],
                }
            )

        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()
        merge_loss_products(
            products,
            "ALL",
            source="seller_openapi",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: f"sku_id:{row['sku_id']}",
            quantity=lambda row, key: max(0, int(row.get(key) or 0)),
        )
        rows, summary = prepare_compensation_rows(
            merged.values(),
            kind="loss",
        )
        self.assertEqual(len(rows), 5)
        self.assertEqual(summary["quantity"], 6)
        self.assertEqual(summary["known_total"], 823765)
        self.assertEqual(status["missing_source"], "seller_openapi_stock_balance")


if __name__ == "__main__":
    unittest.main(verbosity=2)
