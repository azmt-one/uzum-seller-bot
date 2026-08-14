from __future__ import annotations

import asyncio
import unittest

import loss_history
from loss_history import r67_invoice_shortfall as r67
from loss_history import r70_loss_reconciliation as r70
from loss_history import r71_invoice_products_source as r71
from loss_history import r72_invoice_detail_cache as r72


class DetailClient:
    language = "ru"
    token = "r72-cache-token"

    def __init__(self) -> None:
        self.calls: list[tuple[int, int]] = []

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        self.calls.append((shop_id, invoice_id))
        return {
            "skuForInvoiceDtoList": [
                {
                    "skuId": invoice_id,
                    "quantityToStock": 10,
                    "quantityAccepted": 8,
                }
            ]
        }


class SlowDetailClient(DetailClient):
    def __init__(self) -> None:
        super().__init__()
        self.release = asyncio.Event()

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        self.calls.append((shop_id, invoice_id))
        if invoice_id == 2:
            await self.release.wait()
        return {"invoiceId": invoice_id, "rows": [invoice_id]}


class HeaderClient(DetailClient):
    async def get_seller_invoices(self, shop_id: int, *, page: int, size: int):
        if page:
            return []
        return [
            {
                "id": 77,
                "shopId": shop_id,
                "invoiceStatus": {"value": "ACCEPTED"},
                "dateAccepted": "2026-08-01T10:00:00Z",
            }
        ]

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        self.calls.append((shop_id, invoice_id))
        return [
            {
                "skuForInvoiceDtoList": [
                    {
                        "skuId": 77,
                        "quantityToStock": 10,
                        "quantityAccepted": 8,
                    }
                ]
            }
        ]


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


class R72InvoiceDetailCacheTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        r72.clear_detail_cache()
        loss_history.clear_history_cache()

    async def test_second_read_uses_per_invoice_cache(self) -> None:
        client = DetailClient()
        first = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)
        second = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)

        one = await first.get_fbo_invoice_products(41000, 501)
        two = await second.get_fbo_invoice_products(41000, 501)

        self.assertEqual(one, two)
        self.assertEqual(client.calls, [(41000, 501)])
        self.assertEqual(first.api_calls, 1)
        self.assertEqual(second.cache_hits, 1)

    async def test_force_refresh_preserves_completed_invoice_details(self) -> None:
        client = DetailClient()
        first = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)
        await first.get_fbo_invoice_products(41000, 502)

        loss_history.clear_history_cache()

        second = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)
        await second.get_fbo_invoice_products(41000, 502)
        self.assertEqual(client.calls, [(41000, 502)])
        self.assertEqual(second.cache_hits, 1)

    async def test_completed_detail_survives_cancellation_of_later_work(self) -> None:
        client = SlowDetailClient()
        proxy = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)

        await proxy.get_fbo_invoice_products(41000, 1)
        blocked = asyncio.create_task(proxy.get_fbo_invoice_products(41000, 2))
        await asyncio.sleep(0)
        blocked.cancel()
        with self.assertRaises(asyncio.CancelledError):
            await blocked

        retry = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)
        payload = await retry.get_fbo_invoice_products(41000, 1)

        self.assertEqual(payload["invoiceId"], 1)
        self.assertEqual(client.calls.count((41000, 1)), 1)
        self.assertEqual(retry.cache_hits, 1)

    async def test_empty_detail_is_not_cached(self) -> None:
        class EmptyClient(DetailClient):
            async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
                self.calls.append((shop_id, invoice_id))
                return []

        client = EmptyClient()
        first = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)
        second = r72.CachedInvoiceDetailClient(loss_history._legacy, client, 41000)
        await first.get_fbo_invoice_products(41000, 9)
        await second.get_fbo_invoice_products(41000, 9)

        self.assertEqual(client.calls, [(41000, 9), (41000, 9)])
        self.assertEqual(r72.detail_cache_size(), 0)

    async def test_r72_cache_is_kept_under_latest_r73_route(self) -> None:
        client = HeaderClient()
        status: dict[str, object] = {"truncated_filters": []}
        merged: dict[str, dict[str, object]] = {
            "sku:77": {
                "sku_id": 77,
                "missing": 12,
                "gap": 12,
                "missing_source": "historical_fbo_reconciliation",
            }
        }

        remaining = await loss_history.merge_historical_fbo_report(
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: f"sku:{row.get('sku_id') or ''}",
            successful_filters=3,
            total_filters=3,
            unavailable_filters=[],
            cabinet_client=object(),
        )

        self.assertEqual(remaining, [])
        self.assertTrue(status["history_authoritative"])
        self.assertEqual(status["history_formula_version"], 15)
        self.assertEqual(
            status["history_mapping_strategy"],
            "r73_parent_child_quantity_recovery_partial_verified",
        )
        self.assertEqual(status["history_invoice_detail_api_calls"], 1)
        self.assertEqual(merged["sku:77"]["missing"], 2)


if __name__ == "__main__":
    unittest.main()
