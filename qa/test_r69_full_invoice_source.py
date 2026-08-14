from __future__ import annotations

import unittest

import loss_history
from loss_history import r67_invoice_shortfall as r67
from loss_history import r68_invoice_quantities as r68
from loss_history import r69_full_invoice_source as r69


def product() -> dict[str, object]:
    return {
        "productId": 7,
        "title": "Widget",
        "skuList": [
            {
                "skuId": 77,
                "barcode": "1000000000077",
                "sellerItemCode": "SELLER-77",
                "skuFullTitle": "Widget / Blue",
                "skuTitle": "Widget / Blue",
                "price": 125_000,
                "commission": 17,
                "quantitySold": 100,
                "quantityActive": 500,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": 0,
                "quantityAdditional": 0,
                "quantityPending": 0,
            }
        ],
    }


def full_invoice(
    invoice_id: int,
    *,
    shop_id: int = 41000,
    to_stock: int = 10,
    accepted: int = 7,
    status: str = "ACCEPTED",
    with_lines: bool = True,
) -> dict[str, object]:
    products: list[dict[str, object]] = []
    if with_lines:
        products = [
            {
                "productId": 7,
                "productTitle": "Widget",
                "skuForInvoiceDtoList": [
                    {
                        "id": 77,
                        "skuTitle": "Widget / Blue",
                        "quantityToStock": to_stock,
                        "quantityAccepted": accepted,
                        "purchasePrice": 125_000,
                    }
                ],
            }
        ]
    return {
        "id": invoice_id,
        "shopId": shop_id,
        "invoiceNumber": f"FBO-{invoice_id}",
        "invoiceStatus": {"value": status},
        "dateAccepted": "2026-08-01T10:00:00+05:00",
        "productForInvoiceDto": products,
    }


class FakeSellerClient:
    language = "ru"

    def __init__(self, rows: list[dict[str, object]]) -> None:
        self.rows = rows
        self.calls: list[tuple[int, int, int]] = []

    async def get_seller_invoices(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 50,
    ) -> object:
        self.calls.append((shop_id, page, size))
        if page == 0:
            return self.rows
        return []


class R69FullInvoiceSourceTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        r69.clear_cache()

    async def load(self, rows: list[dict[str, object]]):
        client = FakeSellerClient(rows)
        result = await r69.load_full_invoice_losses(
            r67,
            r68,
            loss_history._legacy,
            loss_history._identity,
            client,
            41000,
            [product()],
        )
        return client, result

    async def test_full_seller_invoice_produces_historical_shortfall(self) -> None:
        client, result = await self.load([full_invoice(1, to_stock=10, accepted=7)])

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_formula_version"], 11)
        self.assertEqual(
            result.status["history_mapping_strategy"],
            "r69_seller_openapi_full_invoice",
        )
        self.assertEqual(
            result.status["history_invoice_source"],
            "seller_openapi_shop_invoice_full_dto",
        )
        self.assertEqual(result.status["history_manager_invoice_detail_calls"], 0)
        self.assertEqual(result.status["history_error"], "")
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(client.calls, [(41000, 0, 50)])

    async def test_loader_never_requires_manager_invoice_detail_method(self) -> None:
        client, result = await self.load([full_invoice(2)])

        # FakeSellerClient intentionally has no get_fbo_invoice_products method.
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_manager_invoice_detail_calls"], 0)
        self.assertEqual(client.calls[0][2], 50)

    async def test_wrong_shop_record_fails_closed(self) -> None:
        _client, result = await self.load([full_invoice(3, shop_id=99999)])

        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "invoice_source_scope_mismatch")
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_invoice_wrong_shop_records"], 1)

    async def test_accepted_invoice_without_sku_lines_fails_closed(self) -> None:
        _client, result = await self.load([full_invoice(4, with_lines=False)])

        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(
            result.status["history_error"],
            "invoice_full_dto_missing_sku_lines",
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_invoice_full_dto_empty_records"], 1)

    async def test_overacceptance_is_zero_shortfall_not_invalid_history(self) -> None:
        _client, result = await self.load(
            [full_invoice(5, to_stock=5, accepted=7)]
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "")
        self.assertEqual(result.rows, [])
        self.assertEqual(
            result.status["history_invoice_overaccepted_normalized"],
            1,
        )

    async def test_nonaccepted_invoice_is_ignored_without_breaking_history(self) -> None:
        _client, result = await self.load(
            [full_invoice(6, status="CREATED", accepted=0)]
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "")
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_invoices"], 0)


if __name__ == "__main__":
    unittest.main()
