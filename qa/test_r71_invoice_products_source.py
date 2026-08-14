from __future__ import annotations

import unittest

import loss_history
from loss_history import r67_invoice_shortfall as r67
from loss_history import r70_loss_reconciliation as r70
from loss_history import r71_invoice_products_source as r71


def product(*, sku_id: int = 77) -> dict[str, object]:
    return {
        "productId": 7,
        "title": "Widget",
        "skuList": [
            {
                "skuId": sku_id,
                "barcode": f"1000000000{sku_id}",
                "sellerItemCode": f"SELLER-{sku_id}",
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


class HeaderOnlyClient:
    language = "ru"
    token = "r71-test-token"

    def __init__(self, detail: object, *, fail_detail: bool = False) -> None:
        self.detail = detail
        self.fail_detail = fail_detail
        self.header_calls: list[tuple[int, int, int]] = []
        self.detail_calls: list[tuple[int, int]] = []

    async def get_seller_invoices(self, shop_id: int, *, page: int, size: int):
        self.header_calls.append((shop_id, page, size))
        if page == 0:
            return [
                {
                    "id": 501,
                    "shopId": shop_id,
                    "invoiceStatus": {"value": "ACCEPTED"},
                    "dateAccepted": "2026-08-01T10:00:00Z",
                }
            ]
        return []

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        self.detail_calls.append((shop_id, invoice_id))
        if self.fail_detail:
            raise RuntimeError("detail unavailable")
        return self.detail


class EmbeddedClient(HeaderOnlyClient):
    async def get_seller_invoices(self, shop_id: int, *, page: int, size: int):
        self.header_calls.append((shop_id, page, size))
        if page == 0:
            return [
                {
                    "id": 502,
                    "shopId": shop_id,
                    "invoiceStatus": {"value": "ACCEPTED"},
                    "dateAccepted": "2026-08-01T10:00:00Z",
                    "productForInvoiceDto": [
                        {
                            "productId": 7,
                            "productTitle": "Widget",
                            "skuForInvoiceDtoList": [
                                {
                                    "skuId": 77,
                                    "quantityToStock": 10,
                                    "quantityAccepted": 8,
                                }
                            ],
                        }
                    ],
                }
            ]
        return []

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        raise AssertionError("embedded invoice must not make a detail request")


class R71InvoiceProductSourceTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        loss_history.clear_history_cache()

    async def _load(self, client):
        return await r71.load_invoice_product_losses(
            r67,
            r70,
            loss_history._legacy,
            loss_history._identity,
            client,
            41000,
            [product()],
            catalog_complete=True,
        )

    async def test_live_header_only_shape_is_enriched_from_invoice_products(self) -> None:
        client = HeaderOnlyClient(
            [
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
        )

        result = await self._load(client)

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_formula_version"], 13)
        self.assertEqual(
            result.status["history_invoice_source"],
            "seller_openapi_invoice_headers_plus_products",
        )
        self.assertEqual(result.status["history_invoice_detail_calls"], 1)
        self.assertEqual(result.status["history_invoice_lines"], 1)
        self.assertEqual(client.detail_calls, [(41000, 501)])
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["sku_id"], 77)
        self.assertEqual(result.rows[0]["missing"], 2)

    async def test_nested_payload_detail_shape_is_supported(self) -> None:
        client = HeaderOnlyClient(
            {
                "payload": {
                    "data": [
                        {
                            "productForInvoiceDtoList": [
                                {
                                    "productId": 7,
                                    "skuForInvoiceDtoList": [
                                        {
                                            "skuId": 77,
                                            "quantityToStock": 12,
                                            "quantityAccepted": 9,
                                        }
                                    ],
                                }
                            ]
                        }
                    ]
                }
            }
        )

        result = await self._load(client)

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.status["history_invoice_lines"], 1)

    async def test_empty_invoice_products_fails_closed_instead_of_zero(self) -> None:
        client = HeaderOnlyClient({"payload": []})

        result = await self._load(client)

        self.assertFalse(result.status["history_authoritative"])
        self.assertFalse(result.status["history_zero_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(
            result.status["history_error"],
            "invoice_products_missing_sku_lines",
        )
        self.assertEqual(
            result.status["history_invoice_product_detail_empty_records"], 1
        )

    async def test_failed_invoice_products_request_fails_closed(self) -> None:
        client = HeaderOnlyClient({}, fail_detail=True)

        result = await self._load(client)

        self.assertFalse(result.status["history_authoritative"])
        self.assertFalse(result.status["history_zero_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_error"], "invoice_products:RuntimeError")

    async def test_embedded_full_dto_remains_supported_without_detail_call(self) -> None:
        client = EmbeddedClient({})

        result = await self._load(client)

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_invoice_detail_calls"], 0)
        self.assertEqual(result.status["history_invoice_embedded_records"], 1)
        self.assertEqual(result.rows[0]["missing"], 2)

    async def test_package_route_uses_latest_r73_when_manager_connection_exists(self) -> None:
        client = HeaderOnlyClient(
            [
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
        )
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
        self.assertEqual(status["history_formula_version"], 15)
        self.assertEqual(
            status["history_mapping_strategy"],
            "r73_parent_child_quantity_recovery_partial_verified",
        )
        self.assertTrue(status["history_authoritative"])
        self.assertEqual(merged["sku:77"]["missing"], 2)
        self.assertEqual(status["history_stale_calculated_units_cleared"], 12)


if __name__ == "__main__":
    unittest.main()
