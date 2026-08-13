from __future__ import annotations

import unittest

from formatters import derive_fbo_missing_quantity
from loss_history import reconcile_historical_fbo
from loss_monitoring import (
    finalize_loss_scan,
    infer_fbo_missing_from_stock_balance,
    merge_loss_products,
    new_loss_scan_status,
)


def _sku(**overrides: int) -> dict[str, int | str]:
    source: dict[str, int | str] = {
        "skuId": 77,
        "barcode": "1000000000077",
        "skuTitle": "Widget / Blue",
        "quantityCreated": 10,
        "quantityActive": 5,
        "quantityAdditional": 0,
        "quantityOnPhotoStudio": 0,
        "quantityArchived": 0,
        "quantitySold": 2,
        "quantityReturned": 2,
        "quantityDefected": 0,
        "quantityPending": 0,
        "quantityMissing": 0,
    }
    source.update(overrides)
    return source


def _product(**overrides: int) -> dict[str, object]:
    return {
        "productId": 7,
        "title": "Widget",
        "skuList": [_sku(**overrides)],
    }


class ReturnedQuantityBalanceTests(unittest.TestCase):
    def test_returned_units_do_not_enable_missing_derivation(self) -> None:
        missing, derived, created, accounted = derive_fbo_missing_quantity(
            _sku()
        )

        self.assertEqual(missing, 0)
        self.assertFalse(derived)
        self.assertIsNone(created)
        self.assertIsNone(accounted)

    def test_returned_cannot_exceed_sold(self) -> None:
        missing, derived, created, accounted = derive_fbo_missing_quantity(
            _sku(quantityReturned=3)
        )

        self.assertEqual(missing, 0)
        self.assertFalse(derived)
        self.assertIsNone(created)
        self.assertIsNone(accounted)

    def test_monitoring_uses_the_same_non_overlapping_balance(self) -> None:
        observation = infer_fbo_missing_from_stock_balance(_sku())

        self.assertTrue(observation.complete)
        self.assertTrue(observation.consistent)
        self.assertEqual(observation.created, 10)
        self.assertEqual(observation.net_sold, 0)
        self.assertEqual(observation.current_stock, 5)
        self.assertEqual(observation.accounted, 5)
        self.assertEqual(observation.missing, 5)

    def test_history_does_not_add_current_returned_counter_twice(self) -> None:
        result = reconcile_historical_fbo(
            [_product()],
            [
                {
                    "skuForInvoiceDtoList": [
                        {
                            "skuId": 77,
                            "skuTitle": "Widget / Blue",
                            "quantityAccepted": 10,
                        }
                    ]
                }
            ],
            [],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_formula_version"], 7)
        self.assertEqual(result.rows[0]["net_sold"], 2)
        self.assertEqual(result.rows[0]["missing"], 3)

    def test_removed_invoice_sku_is_scoped_out_of_current_catalog(self) -> None:
        result = reconcile_historical_fbo(
            [_product()],
            [
                {
                    "skuForInvoiceDtoList": [
                        {
                            "skuId": 77,
                            "skuTitle": "Widget / Blue",
                            "quantityAccepted": 10,
                        }
                    ]
                },
                {
                    "skuForInvoiceDtoList": [
                        {
                            "skuId": 999,
                            "skuTitle": "Removed SKU",
                            "quantityAccepted": 4,
                        }
                    ]
                }
            ],
            [],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "")
        self.assertEqual(result.status["history_missing_invoice_skus"], 0)
        self.assertEqual(result.status["history_orphan_invoice_skus"], 1)
        self.assertEqual(result.status["history_accepted_skus"], 1)
        self.assertEqual(result.status["history_complete_skus"], 1)
        self.assertEqual(result.rows[0]["missing"], 3)

    def test_shop_41000_synthetic_shape_is_not_accepted_as_proof(self) -> None:
        products: list[dict[str, object]] = []
        expected_units = [25, 4, *([2] * 92)]
        for index in range(409):
            gap = expected_units[index] if index < len(expected_units) else 0
            returned = 30 if index < 318 else 0
            sold = 30 if index < 318 else 1
            created = sold + gap
            products.append(
                {
                    "productId": index + 1,
                    "title": f"Product {index + 1}",
                    "skuList": [
                        _sku(
                            skuId=index + 1,
                            quantityCreated=created,
                            # Returned units have re-entered a current stock
                            # state. Gross sales + active would count them
                            # twice; net sales + active conserves the balance.
                            quantityActive=returned,
                            quantitySold=sold,
                            quantityReturned=returned,
                        )
                    ],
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
            row_key=lambda row: str(row.get("sku_id") or ""),
            quantity=lambda row, field: max(0, int(row.get(field) or 0)),
        )
        rows = list(merged.values())
        finalize_loss_scan(
            rows,
            scan_status=status,
            shop_id=41000,
            filters=["ALL"],
            unavailable_filters=[],
            force_refresh=False,
            quantity=lambda row, field: max(0, int(row.get(field) or 0)),
        )

        self.assertEqual(rows, [])
        self.assertEqual(status["stock_balance_rows_scanned"], 409)
        self.assertEqual(status["stock_balance_complete_rows"], 409)
        self.assertEqual(status["stock_balance_inconsistent_rows"], 0)
        self.assertFalse(status["stock_balance_model_supported"])
        self.assertEqual(status["stock_balance_untrusted_gap_rows"], 94)
        self.assertEqual(status["stock_balance_untrusted_gap_units"], 213)
        self.assertEqual(len(status["stock_counter_diagnostics"]), 409)
        self.assertEqual(status["missing_source"], "unavailable")

    def test_documented_counter_ledger_emits_control_row_and_unit_shape(self) -> None:
        gaps = [25, 4, *([2] * 92)]
        products: list[dict[str, object]] = []
        invoices: list[dict[str, object]] = []
        finance: list[dict[str, object]] = []
        for index, gap in enumerate(gaps, start=1):
            sku_id = 10_000 + index
            products.append(
                {
                    "productId": index,
                    "title": f"Product {index}",
                    "skuList": [
                        {
                            "skuId": sku_id,
                            "barcode": f"4780000{sku_id}",
                            "skuTitle": f"Variant {index}",
                            "quantitySold": 2,
                            "quantityReturned": 99_999,
                            "quantityActive": 5,
                            "quantityAdditional": 0,
                            "quantityOnPhotoStudio": 0,
                            "quantityArchived": 0,
                            "quantityDefected": 0,
                            "quantityPending": 0,
                            "price": 100_000,
                        }
                    ],
                }
            )
            invoices.append(
                {
                    "skuForInvoiceDtoList": [
                        {
                            "id": sku_id,
                            "skuTitle": f"Variant {index}",
                            "quantityAccepted": gap + 7,
                        }
                    ]
                }
            )
            finance.append(
                {
                    "id": index,
                    "orderId": 50_000 + index,
                    "skuId": sku_id,
                    "productId": index,
                    "skuTitle": f"Variant {index}",
                    "amount": 2,
                    "amountReturns": 0,
                    "cancelled": 0,
                    "status": "TO_WITHDRAW",
                }
            )

        result = reconcile_historical_fbo(
            products,
            invoices,
            [],
            finance_orders=finance,
            shop_id=41000,
        )

        self.assertTrue(result.status["history_scope_complete"])
        self.assertEqual(len(result.rows), 94)
        self.assertEqual(sum(int(row["missing"]) for row in result.rows), 213)


if __name__ == "__main__":
    unittest.main()
