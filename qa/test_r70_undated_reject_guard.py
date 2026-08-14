from __future__ import annotations

import unittest

import loss_history
from loss_history import r70_loss_reconciliation as r70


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
                "price": 125_000,
                "commission": 17,
            }
        ],
    }


class Client:
    language = "ru"

    async def get_seller_invoices(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 50,
    ) -> object:
        if page > 0:
            return []
        return [
            {
                "id": 1,
                "shopId": shop_id,
                "invoiceNumber": "FBO-1",
                "invoiceStatus": {"value": "ACCEPTED"},
                # Intentionally no accepted/created timestamp.
                "productForInvoiceDto": [
                    {
                        "productId": 7,
                        "productTitle": "Widget",
                        "skuForInvoiceDtoList": [
                            {
                                "id": 77,
                                "skuTitle": "Widget / Blue",
                                "quantityToStock": 10,
                                "quantityAccepted": 0,
                            }
                        ],
                    }
                ],
            }
        ]


class R70UndatedRejectGuardTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        loss_history.clear_history_cache()

    async def test_undated_full_reject_cannot_be_emitted_as_authoritative_loss(self) -> None:
        result = await r70.load_full_invoice_losses(
            loss_history._r67_invoice_shortfall,
            loss_history._legacy,
            loss_history._identity,
            Client(),
            41000,
            [product()],
        )

        self.assertEqual(result.rows, [])
        self.assertFalse(result.status["history_authoritative"])
        self.assertFalse(result.status["history_zero_authoritative"])
        self.assertEqual(
            result.status["history_error"],
            "invoice_full_reject_date_missing",
        )
        self.assertEqual(result.status["history_invoice_undated_reject_units"], 10)


if __name__ == "__main__":
    unittest.main()
