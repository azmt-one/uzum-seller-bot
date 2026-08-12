from __future__ import annotations

import unittest

from loss_history import reconcile_historical_fbo


def _product(product_id: int, sku_id: int, title: str = "Universal / L") -> dict:
    return {
        "productId": product_id,
        "title": f"Product {product_id}",
        "skuList": [
            {
                "skuId": sku_id,
                "barcode": f"100000000{sku_id}",
                "sellerItemCode": f"SELLER-{sku_id}",
                "skuTitle": title,
                "skuFullTitle": title,
                "quantitySold": 2,
                "quantityActive": 5,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": 0,
                "quantityAdditional": 0,
                "quantityPending": 0,
                "price": 100_000,
            }
        ],
    }


def _invoice(sku_id: int, title: str = "Universal / L") -> dict:
    return {
        "skuForInvoiceDtoList": [
            {
                # This is the documented SkuForInvoiceDto shape: `id`, not
                # `skuId`.
                "id": sku_id,
                "skuTitle": title,
                "quantityToStock": 10,
                "quantityAccepted": 10,
            }
        ]
    }


class R55DocumentedSkuMappingTests(unittest.TestCase):
    def test_invoice_id_maps_even_when_sku_titles_are_ambiguous(self) -> None:
        result = reconcile_historical_fbo(
            [_product(700, 77), _product(800, 88)],
            [_invoice(77)],
            [],
            shop_id=41000,
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_formula_version"], 2)
        self.assertEqual(result.status["history_missing_invoice_skus"], 0)
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["sku_id"], 77)
        self.assertEqual(result.rows[0]["missing"], 3)

    def test_finance_product_id_plus_sku_title_maps_ambiguous_title(self) -> None:
        now = 2_000_000_000.0
        result = reconcile_historical_fbo(
            [_product(700, 77), _product(800, 88)],
            [_invoice(77)],
            [],
            finance_orders=[
                {
                    # SellerOrderItemDto has no skuId.  Uzum documents
                    # productId + skuTitle on this row.
                    "productId": 700,
                    "productTitle": "Product 700",
                    "skuTitle": "Universal / L",
                    "amount": 1,
                    "amountReturns": 1,
                    "date": int((now - 86_400) * 1000),
                }
            ],
            shop_id=41000,
            now=now,
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_unmatched_outbound_rows"], 0)
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["sku_id"], 77)
        self.assertEqual(result.rows[0]["buyer_returns_in_transit"], 1)
        self.assertEqual(result.rows[0]["missing"], 2)

    def test_wrong_product_id_still_fails_closed(self) -> None:
        now = 2_000_000_000.0
        result = reconcile_historical_fbo(
            [_product(700, 77), _product(800, 88)],
            [_invoice(77)],
            [],
            finance_orders=[
                {
                    "productId": 999,
                    "productTitle": "Unknown",
                    "skuTitle": "Universal / L",
                    "amountReturns": 1,
                    "date": int((now - 86_400) * 1000),
                }
            ],
            shop_id=41000,
            now=now,
        )
        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(
            result.status["history_error"],
            "outbound_sku_mapping_incomplete",
        )
        self.assertEqual(result.status["history_unmatched_outbound_rows"], 1)
        self.assertEqual(result.rows, [])


if __name__ == "__main__":
    unittest.main()
