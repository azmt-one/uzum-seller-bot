from __future__ import annotations

import unittest

import loss_history
from loss_history import r73_invoice_quantity_recovery as recovery


class R81InvoiceIdentityTests(unittest.TestCase):
    def test_nested_sku_id_overrides_invoice_line_id(self) -> None:
        payload = {
            "productForInvoiceDtoList": [
                {
                    "id": 1670231,
                    "productTitle": "Example product",
                    "quantityToStock": 10,
                    "quantityAccepted": 10,
                    "skuForInvoiceDtoList": [
                        {
                            "id": 987654321,
                            "sku": {
                                "id": 5660517,
                                "barcode": "1000056605173",
                                "title": "РОЗОВ",
                            },
                            "quantityToStock": 10,
                            "quantityAccepted": 10,
                        }
                    ],
                }
            ]
        }

        rows, stats = recovery.normalize_detail_items(payload, loss_history)

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["skuId"], 5660517)
        self.assertNotEqual(rows[0]["skuId"], 987654321)
        self.assertEqual(rows[0]["barcode"], "1000056605173")
        self.assertEqual(rows[0]["productId"], 1670231)
        self.assertEqual(rows[0]["quantityToStock"], 10)
        self.assertEqual(rows[0]["quantityAccepted"], 10)
        self.assertEqual(rows[0]["_r81_identity_origin"], "nested_sku")
        self.assertEqual(stats.nested_identity_rows, 1)
        self.assertEqual(stats.line_id_fallback_rows, 0)

    def test_generic_line_id_is_only_last_resort(self) -> None:
        payload = {
            "productForInvoiceDtoList": [
                {
                    "id": 1670231,
                    "quantityToStock": 3,
                    "quantityAccepted": 3,
                    "skuForInvoiceDtoList": [
                        {
                            "id": 5660517,
                            "quantityToStock": 3,
                            "quantityAccepted": 3,
                        }
                    ],
                }
            ]
        }

        rows, stats = recovery.normalize_detail_items(payload, loss_history)

        self.assertEqual(rows[0]["skuId"], 5660517)
        self.assertEqual(rows[0]["_r81_identity_origin"], "generic_line_id_fallback")
        self.assertEqual(stats.line_id_fallback_rows, 1)

    def test_existing_real_top_level_sku_id_is_not_replaced(self) -> None:
        payload = {
            "productForInvoiceDtoList": [
                {
                    "id": 1,
                    "quantityToStock": 1,
                    "quantityAccepted": 1,
                    "skuForInvoiceDtoList": [
                        {
                            "id": 999,
                            "skuId": 5660517,
                            "sku": {"id": 7777777},
                            "quantityToStock": 1,
                            "quantityAccepted": 1,
                        }
                    ],
                }
            ]
        }
        rows, _stats = recovery.normalize_detail_items(payload, loss_history)
        self.assertEqual(rows[0]["skuId"], 5660517)


if __name__ == "__main__":
    unittest.main()
