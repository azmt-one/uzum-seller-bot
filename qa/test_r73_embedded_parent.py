from __future__ import annotations

import unittest

import loss_history
from loss_history import r72_invoice_detail_cache as r72


class EmbeddedParentClient:
    language = "ru"
    token = "r73-embedded-token"

    def __init__(self) -> None:
        self.detail_calls = 0

    async def get_seller_invoices(self, shop_id: int, *, page: int, size: int):
        if page:
            return []
        return [
            {
                "id": 700,
                "shopId": shop_id,
                "invoiceNumber": "FBO-700",
                "invoiceStatus": {"value": "ACCEPTED"},
                "dateAccepted": "2026-08-01T10:00:00Z",
                "productForInvoiceDto": [
                    {
                        "productId": 7,
                        "productTitle": "Widget",
                        "quantityToStock": 10,
                        "quantityAccepted": 8,
                        "skuForInvoiceDtoList": [
                            {
                                "skuId": 77,
                                "skuTitle": "Widget / Blue",
                            }
                        ],
                    }
                ],
            }
        ]

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        self.detail_calls += 1
        raise AssertionError("embedded DTO must not require invoice/products")


def product() -> dict[str, object]:
    return {
        "productId": 7,
        "title": "Widget",
        "skuList": [
            {
                "skuId": 77,
                "barcode": "1000000000077",
                "sellerItemCode": "SELLER-77",
                "skuTitle": "Widget / Blue",
                "skuFullTitle": "Widget / Blue",
                "price": 100_000,
                "commission": 15,
                "quantitySold": 0,
                "quantityActive": 0,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": 0,
                "quantityAdditional": 0,
                "quantityPending": 0,
            }
        ],
    }


class R73EmbeddedParentTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        loss_history.clear_history_cache()
        r72.clear_detail_cache()

    async def test_embedded_parent_totals_recover_missing_child_quantities(self) -> None:
        client = EmbeddedParentClient()
        status: dict[str, object] = {
            "missing_source": "unavailable",
            "truncated_filters": [],
        }
        merged: dict[str, dict[str, object]] = {}

        remaining = await loss_history.merge_historical_fbo_report(
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: str(row.get("sku_id") or row.get("barcode") or ""),
            successful_filters=3,
            total_filters=3,
            unavailable_filters=[],
            cabinet_client=object(),
        )

        self.assertEqual(remaining, [])
        self.assertTrue(status["history_authoritative"])
        self.assertEqual(status["history_formula_version"], 15)
        self.assertEqual(client.detail_calls, 0)
        self.assertEqual(len(merged), 1)
        row = next(iter(merged.values()))
        self.assertEqual(row["missing"], 2)


if __name__ == "__main__":
    unittest.main()
