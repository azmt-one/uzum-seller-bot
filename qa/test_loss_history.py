from __future__ import annotations

import unittest

from loss_history import (
    load_historical_fbo_losses,
    merge_historical_fbo_fallback,
    reconcile_historical_fbo,
)
from seller_reports import prepare_compensation_rows
from uzum_client import UzumClient


class HistoricalFboLossTests(unittest.TestCase):
    @staticmethod
    def _product(
        sku_id: int,
        barcode: str,
        *,
        accounted: int,
        created: int | None = None,
        price: int = 100_000,
        commission: float = 20,
    ) -> dict[str, object]:
        return {
            "productId": sku_id + 1000,
            "title": f"Товар {sku_id}",
            "skuList": [
                {
                    "skuId": sku_id,
                    "barcode": barcode,
                    "price": price,
                    "commission": commission,
                    "quantityCreated": accounted if created is None else created,
                    "quantityActive": accounted,
                    "quantityAdditional": 0,
                    "quantityOnPhotoStudio": 0,
                    "quantityArchived": 0,
                    "quantitySold": 0,
                    "quantityReturned": 0,
                    "quantityDefected": 0,
                    "quantityPending": 0,
                    "quantityMissing": 0,
                    "quantityFbs": 50_000,
                }
            ],
        }

    @staticmethod
    def _invoice(*accepted: tuple[int, int]) -> dict[str, object]:
        products = [
            {
                "quantityAccepted": quantity,
                "skuForInvoiceDtoList": [
                    {"id": sku_id, "quantityAccepted": quantity}
                ],
            }
            for sku_id, quantity in accepted
        ]
        return {
            "id": 5001,
            "shopId": 41000,
            "invoiceStatus": {"value": "ACCEPTED"},
            "dateAccepted": "2026-01-02T10:00:00Z",
            "totalAccepted": sum(quantity for _, quantity in accepted),
            "productForInvoiceDto": products,
        }

    @staticmethod
    def _return(
        sku_id: int,
        *,
        amount: int,
        packed: int,
        status: str = "COMPLETED",
    ) -> dict[str, object]:
        return {
            "id": 7001,
            "shopId": 41000,
            "status": status,
            "type": "RETURN",
            "totalAmount": amount,
            "totalPackedAmount": packed,
            "returnItems": [
                {
                    "skuId": sku_id,
                    "amount": amount,
                    "packedAmount": packed,
                }
            ],
        }

    def test_historical_acceptance_finds_residual_not_present_in_product_counter(self) -> None:
        result = reconcile_historical_fbo(
            [self._product(101, "1001", accounted=9)],
            [self._invoice((101, 10))],
            [],
            shop_id=41000,
        )
        self.assertTrue(result.status["history_available"])
        self.assertEqual(result.status["history_candidate_rows"], 1)
        self.assertEqual(result.status["history_candidate_units"], 1)
        self.assertEqual(result.rows[0]["missing"], 1)
        self.assertEqual(
            result.rows[0]["missing_source"],
            "historical_fbo_reconciliation",
        )

    def test_completed_seller_return_is_not_reported_as_loss(self) -> None:
        result = reconcile_historical_fbo(
            [self._product(101, "1001", accounted=8, created=10)],
            [self._invoice((101, 10))],
            [self._return(101, amount=2, packed=2)],
            shop_id=41000,
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_complete_skus"], 1)

    def test_unissued_part_of_completed_return_remains_a_loss(self) -> None:
        result = reconcile_historical_fbo(
            [self._product(101, "1001", accounted=8, created=10)],
            [self._invoice((101, 10))],
            [self._return(101, amount=2, packed=1)],
            shop_id=41000,
        )
        self.assertEqual(result.rows[0]["missing"], 1)

    def test_cancelled_return_does_not_remove_inventory_from_balance(self) -> None:
        result = reconcile_historical_fbo(
            [self._product(101, "1001", accounted=9)],
            [self._invoice((101, 10))],
            [self._return(101, amount=1, packed=1, status="CANCELED")],
            shop_id=41000,
        )
        self.assertEqual(result.rows[0]["missing"], 1)

    def test_fbs_return_is_not_subtracted_from_fbo_history(self) -> None:
        seller_return = self._return(101, amount=1, packed=1)
        seller_return["type"] = "FBS"
        result = reconcile_historical_fbo(
            [self._product(101, "1001", accounted=9)],
            [self._invoice((101, 10))],
            [seller_return],
            shop_id=41000,
        )
        self.assertEqual(result.rows[0]["missing"], 1)

    def test_unallocated_invoice_units_block_claim_rows(self) -> None:
        invoice = self._invoice((101, 9))
        invoice["totalAccepted"] = 10
        result = reconcile_historical_fbo(
            [self._product(101, "1001", accounted=9)],
            [invoice],
            [],
            shop_id=41000,
        )
        self.assertFalse(result.status["history_available"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_error"], "unallocated_history_units")

    def test_shop_41000_document_control_uses_detected_history_rows(self) -> None:
        controls = [
            (410001, "1000075834585", 180850, 22, 1),
            (410002, "1000075751813", 181875, 22.4, 1),
            (410003, "1000075266744", 128000, 13.6, 1),
            (410004, "1000050660413", 164244, 12.5, 2),
            (410005, "1000060686977", 168880, 15, 1),
        ]
        products = [
            self._product(
                sku_id,
                barcode,
                accounted=100 - missing,
                price=price,
                commission=commission,
            )
            for sku_id, barcode, price, commission, missing in controls
        ]
        invoice = self._invoice(
            *((sku_id, 100) for sku_id, *_ in controls)
        )
        result = reconcile_historical_fbo(
            products,
            [invoice],
            [],
            shop_id=41000,
        )
        rows, summary = prepare_compensation_rows(result.rows, kind="loss")
        self.assertEqual(len(rows), 5)
        self.assertEqual(summary["quantity"], 6)
        self.assertEqual(summary["known_total"], 823765)


class HistoricalFboLoadingTests(unittest.IsolatedAsyncioTestCase):
    class _Client:
        language = "ru"

        def __init__(self, invoice_pages: dict[int, list[dict[str, object]]]) -> None:
            self.invoice_pages = invoice_pages
            self.invoice_calls: list[int] = []
            self.return_calls: list[int] = []
            self.invoice_detail_calls: list[tuple[int, int]] = []

        async def get_seller_invoices(
            self,
            shop_id: int,
            *,
            page: int,
            size: int,
        ) -> list[dict[str, object]]:
            if shop_id != 41000:
                raise AssertionError(f"unexpected invoice shop: {shop_id}")
            self.invoice_calls.append(page)
            self.assert_page_size(size)
            return self.invoice_pages.get(page, [])

        async def get_seller_returns(
            self,
            shop_id: int,
            *,
            page: int,
            size: int,
        ) -> list[dict[str, object]]:
            if shop_id != 41000:
                raise AssertionError(f"unexpected return shop: {shop_id}")
            self.return_calls.append(page)
            self.assert_page_size(size)
            return []

        async def get_fbo_invoice_products(
            self,
            shop_id: int,
            invoice_id: int,
        ) -> list[dict[str, object]]:
            self.invoice_detail_calls.append((shop_id, invoice_id))
            for page in self.invoice_pages.values():
                for invoice in page:
                    if int(invoice.get("id") or 0) != invoice_id:
                        continue
                    products = invoice.get("productForInvoiceDto")
                    return list(products) if isinstance(products, list) else []
            return []

        @staticmethod
        def assert_page_size(size: int) -> None:
            if size != 50:
                raise AssertionError(f"unexpected page size: {size}")

    @staticmethod
    def _product() -> dict[str, object]:
        return HistoricalFboLossTests._product(101, "1001", accounted=9)

    @staticmethod
    def _invoice(invoice_id: int, *, shop_id: int, sku_id: int) -> dict[str, object]:
        invoice = HistoricalFboLossTests._invoice((sku_id, 10))
        invoice["id"] = invoice_id
        invoice["shopId"] = shop_id
        return invoice

    async def test_loader_reads_the_next_full_invoice_page(self) -> None:
        first_page = [
            self._invoice(index, shop_id=999, sku_id=9000 + index)
            for index in range(1, 51)
        ]
        client = self._Client(
            {
                0: first_page,
                1: [self._invoice(51, shop_id=41000, sku_id=101)],
            }
        )

        result = await load_historical_fbo_losses(
            client,
            41000,
            [self._product()],
            max_pages=3,
        )

        self.assertEqual(client.invoice_calls, [0, 1])
        self.assertEqual(client.return_calls, [0])
        self.assertEqual(client.invoice_detail_calls, [])
        self.assertTrue(result.status["history_available"])
        self.assertEqual(result.status["history_candidate_units"], 1)

    async def test_loader_fetches_invoice_products_from_detail_endpoint(self) -> None:
        invoice = self._invoice(77, shop_id=41000, sku_id=101)
        products = invoice.pop("productForInvoiceDto")
        client = self._Client({0: [invoice]})

        async def detail(
            shop_id: int,
            invoice_id: int,
        ) -> list[dict[str, object]]:
            client.invoice_detail_calls.append((shop_id, invoice_id))
            return list(products) if isinstance(products, list) else []

        client.get_fbo_invoice_products = detail  # type: ignore[method-assign]
        result = await load_historical_fbo_losses(
            client,
            41000,
            [self._product()],
            max_pages=3,
        )

        self.assertEqual(client.invoice_detail_calls, [(41000, 77)])
        self.assertEqual(result.status["history_invoice_detail_requests"], 1)
        self.assertEqual(result.status["history_candidate_units"], 1)

    async def test_history_fallback_merges_detected_rows_and_status(self) -> None:
        client = self._Client(
            {0: [self._invoice(91, shop_id=41000, sku_id=101)]}
        )
        status: dict[str, object] = {"missing_data_available": False}
        merged: dict[str, dict[str, object]] = {}

        result = await merge_historical_fbo_fallback(
            client,
            41000,
            [self._product()],
            status,
            merged,
            lambda row: f"sku:{row['sku_id']}",
        )

        self.assertEqual(result.status["history_candidate_units"], 1)
        self.assertTrue(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "historical_fbo_reconciliation")
        self.assertEqual(merged["sku:101"]["missing"], 1)

    async def test_loader_rejects_history_cut_off_by_page_limit(self) -> None:
        client = self._Client(
            {
                0: [
                    self._invoice(index, shop_id=999, sku_id=9000 + index)
                    for index in range(1, 51)
                ]
            }
        )

        result = await load_historical_fbo_losses(
            client,
            41000,
            [self._product()],
            max_pages=1,
        )

        self.assertFalse(result.status["history_available"])
        self.assertTrue(result.status["history_truncated"])
        self.assertEqual(result.status["history_error"], "history_page_limit")
        self.assertEqual(result.rows, [])


class SellerHistoryEndpointTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        self.calls: list[tuple[str, str, dict[str, object]]] = []

        async def policy(
            _client: UzumClient,
            method: str,
            path: str,
            **kwargs: object,
        ) -> list[object]:
            self.calls.append((method, path, dict(kwargs)))
            return []

        UzumClient.configure_request_policy(policy)
        self.client = UzumClient("test-token")

    async def asyncTearDown(self) -> None:
        UzumClient.configure_request_policy(None)

    async def test_history_indexes_are_scoped_to_the_requested_shop(self) -> None:
        await self.client.get_seller_invoices(41000, page=2, size=50)
        await self.client.get_seller_returns(41000, page=3, size=25)

        self.assertEqual(
            self.calls,
            [
                (
                    "GET",
                    "/v1/invoice",
                    {"params": {"shopId": 41000, "page": 2, "size": 50}},
                ),
                (
                    "GET",
                    "/v1/return",
                    {"params": {"shopId": 41000, "page": 3, "size": 25}},
                ),
            ],
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
