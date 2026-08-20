from __future__ import annotations

import asyncio
import unittest

import loss_history
from loss_monitoring import new_loss_scan_status


class ManagerHistoryClient:
    base_url = "https://api-seller.uzum.uz/api"
    history_source_kind = "manager_cabinet"
    history_fbs_statuses = ("COMPLETED",)
    access_token = "qa-manager-token"

    async def request(self, *args, **kwargs):
        raise AssertionError("high-level history methods must be used")

    async def get_seller_invoices(self, shop_id, *, page=0, size=200, **kwargs):
        del size, kwargs
        rows = (
            [
                {
                    "id": 7001,
                    "shopId": int(shop_id),
                    "status": "ACCEPTED",
                }
            ]
            if int(page) == 0
            else []
        )
        return {
            "payload": {
                "invoiceList": rows,
                "totalInvoicesAmount": 1,
            }
        }

    async def get_fbo_invoice_products(
        self,
        shop_id,
        invoice_id,
        **kwargs,
    ):
        del shop_id, invoice_id, kwargs
        return {
            "payload": {
                "skuForInvoiceDtoList": [
                    {
                        "skuId": 9001,
                        "barcode": "4780000009001",
                        "quantityToStock": 10,
                        "quantityAccepted": 10,
                    }
                ]
            }
        }

    async def get_seller_returns(self, shop_id, *, page=0, size=50, **kwargs):
        del shop_id, page, size, kwargs
        return {
            "payload": {
                "returnList": [],
                "totalReturnsAmount": 0,
            }
        }

    async def get_return(self, shop_id, return_id, **kwargs):
        del shop_id, return_id, kwargs
        return {"payload": {"returnItems": []}}

    async def get_fbs_orders(self, shop_id, **kwargs):
        del shop_id, kwargs
        return {
            "payload": {
                "orders": [],
                "totalPages": 0,
                "totalElements": 0,
            }
        }

    async def get_finance_orders(self, **kwargs):
        del kwargs
        return {
            "orderItems": [],
            "totalPages": 0,
            "totalElements": 0,
        }


class ManagerLossHistoryR94Tests(unittest.TestCase):
    def test_manager_only_history_finds_gap_without_quantity_missing(self) -> None:
        client = ManagerHistoryClient()
        products = [
            {
                "productId": 8001,
                "title": "Historical product",
                "skuList": [
                    {
                        "skuId": 9001,
                        "barcode": "4780000009001",
                        "price": 100_000,
                        "commission": 10,
                        "quantitySold": 4,
                        "quantityActive": 1,
                        "quantityOnPhotoStudio": 0,
                        "quantityArchived": 0,
                        "quantityReturned": 0,
                        "quantityDefected": 0,
                    }
                ],
            }
        ]
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()

        remaining = asyncio.run(
            loss_history.merge_historical_fbo_report(
                client,
                99999,
                products,
                status,
                merged,
                lambda row: f"sku:{row.get('sku_id')}",
                successful_filters=1,
                total_filters=1,
                unavailable_filters=[],
                cabinet_client=None,
            )
        )

        self.assertEqual(remaining, [])
        self.assertTrue(status["history_authoritative"])
        self.assertTrue(status["history_sources_loaded"])
        self.assertEqual(
            status["history_invoice_source"],
            "manager_cabinet_invoice_products",
        )
        self.assertEqual(status["history_fbs_status_scope"], ["COMPLETED"])
        self.assertEqual(len(merged), 1)
        row = next(iter(merged.values()))
        self.assertEqual(row["missing"], 5)
        self.assertEqual(row["shipped_to_stock"], 10)
        self.assertEqual(row["fbo_sold"], 4)
        self.assertEqual(row["current_stock"], 1)
        self.assertEqual(
            row["missing_source"],
            "historical_fbo_reconciliation",
        )


if __name__ == "__main__":
    unittest.main()
