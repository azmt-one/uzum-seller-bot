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
        self.assertEqual(result.status["history_formula_version"], 5)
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

    def test_removed_product_outbound_does_not_block_current_catalog(self) -> None:
        now = 2_000_000_000.0
        result = reconcile_historical_fbo(
            [_product(700, 77), _product(800, 88)],
            [_invoice(77)],
            [],
            finance_orders=[
                {
                    # A stable productId absent from the current catalogue is
                    # an old/removed SKU, not an ambiguous current movement.
                    "productId": 999,
                    "productTitle": "Removed product",
                    "skuTitle": "Universal / L",
                    "amountReturns": 1,
                    "date": int((now - 86_400) * 1000),
                }
            ],
            shop_id=41000,
            now=now,
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_unmatched_outbound_rows"], 0)
        self.assertEqual(result.status["history_orphan_outbound_rows"], 1)
        self.assertEqual(
            result.status["history_orphan_outbound_by_source"],
            {"finance": 1},
        )
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["missing"], 3)

    def test_removed_stable_sku_is_not_reattached_by_reused_title(self) -> None:
        result = reconcile_historical_fbo(
            [_product(700, 77)],
            [
                _invoice(77),
                {
                    "skuForInvoiceDtoList": [
                        {
                            "id": 999,
                            "skuTitle": "Universal / L",
                            "quantityAccepted": 4,
                        }
                    ]
                },
            ],
            [],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_accepted_skus"], 1)
        self.assertEqual(result.status["history_orphan_invoice_skus"], 1)
        self.assertEqual(result.status["history_missing_invoice_skus"], 0)
        self.assertEqual(result.rows[0]["accepted"], 10)

    def test_title_only_unknown_outbound_still_fails_closed(self) -> None:
        now = 2_000_000_000.0
        result = reconcile_historical_fbo(
            [_product(700, 77)],
            [_invoice(77)],
            [],
            finance_orders=[
                {
                    "skuTitle": "Unknown variant",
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
        self.assertEqual(result.status["history_orphan_outbound_rows"], 0)
        self.assertEqual(result.rows, [])

    def test_product_characteristic_disambiguates_generic_sku_title(self) -> None:
        now = 2_000_000_000.0
        small = _product(700, 77, title="Universal")
        large = _product(700, 88, title="Universal")
        small["skuList"][0]["characteristics"] = "Размер: L"
        large["skuList"][0]["characteristics"] = "Размер: XL"

        result = reconcile_historical_fbo(
            [small, large],
            [_invoice(77, title="Universal")],
            [],
            finance_orders=[
                {
                    "productId": 700,
                    "skuTitle": "Universal",
                    "skuCharTitle": "Размер",
                    "skuCharValue": "L",
                    "amount": 1,
                    "amountReturns": 1,
                    "date": int((now - 86_400) * 1000),
                }
            ],
            shop_id=41000,
            now=now,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_formula_version"], 5)
        self.assertEqual(result.status["history_unmatched_outbound_rows"], 0)
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["sku_id"], 77)
        self.assertEqual(result.rows[0]["buyer_returns_in_transit"], 1)
        self.assertEqual(result.rows[0]["missing"], 2)


if __name__ == "__main__":
    unittest.main()
