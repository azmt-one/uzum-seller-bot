from __future__ import annotations

import asyncio
import unittest

import loss_history
from loss_monitoring import new_loss_scan_status


class Http400Error(RuntimeError):
    status = 400


class ManagerHistoryClient:
    base_url = "https://api-seller.uzum.uz/api"
    history_source_kind = "manager_cabinet"
    history_fbs_statuses = ("COMPLETED",)
    access_token = "qa-manager-token"

    def __init__(self) -> None:
        self.fbs_paths: list[str] = []

    async def request(self, method, path, payload=None, **kwargs):
        del payload, kwargs
        if str(method).upper() == "GET" and str(path).startswith(
            "/seller/fbs/v2/orders?"
        ):
            self.fbs_paths.append(str(path))
            return {
                "payload": {
                    "orders": [],
                    "totalPages": 0,
                    "totalElements": 0,
                }
            }
        raise AssertionError("unexpected low-level manager request")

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
        raise AssertionError(
            "manager loss history must not call the shared FBS helper"
        )

    async def get_finance_orders(self, **kwargs):
        del kwargs
        return {
            "orderItems": [],
            "totalPages": 0,
            "totalElements": 0,
        }


class ShopIdFallbackManagerHistoryClient(ManagerHistoryClient):
    async def request(self, method, path, payload=None, **kwargs):
        del payload, kwargs
        if str(method).upper() == "GET" and str(path).startswith(
            "/seller/fbs/v2/orders?"
        ):
            self.fbs_paths.append(str(path))
            if "shopIds=" in str(path):
                raise Http400Error("shopIds rejected")
            return {
                "payload": {
                    "orders": [],
                    "totalPages": 0,
                    "totalElements": 0,
                }
            }
        raise AssertionError("unexpected low-level manager request")


class FailingFinanceManagerHistoryClient(ManagerHistoryClient):
    async def get_finance_orders(self, **kwargs):
        del kwargs
        raise RuntimeError("simulated finance failure")


class MissingStatusManagerHistoryClient(ManagerHistoryClient):
    async def request(self, method, path, payload=None, **kwargs):
        del payload, kwargs
        if str(method).upper() == "GET" and str(path).startswith(
            "/seller/fbs/v2/orders?"
        ):
            self.fbs_paths.append(str(path))
            return {
                "payload": {
                    "orders": [{"id": 321}],
                    "totalPages": 1,
                    "totalElements": 1,
                }
            }
        raise AssertionError("unexpected low-level manager request")


class ManagerLossHistoryR94Tests(unittest.TestCase):
    def setUp(self) -> None:
        loss_history.clear_history_cache()

    @staticmethod
    def _products() -> list[dict[str, object]]:
        return [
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

    def test_manager_only_history_finds_gap_without_quantity_missing(self) -> None:
        client = ManagerHistoryClient()
        products = self._products()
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
        self.assertEqual(status["history_fbs_status_scope"], ["ALL"])
        self.assertEqual(
            status["history_fbs_source_mode"],
            "manager_minimal_shop_ids",
        )
        self.assertEqual(len(client.fbs_paths), 1)
        self.assertIn("page=0", client.fbs_paths[0])
        self.assertIn("size=50", client.fbs_paths[0])
        self.assertIn("shopIds=99999", client.fbs_paths[0])
        self.assertNotIn("places=", client.fbs_paths[0])
        self.assertNotIn("statuses=", client.fbs_paths[0])
        self.assertNotIn("scheme=", client.fbs_paths[0])
        self.assertNotIn("sortBy=", client.fbs_paths[0])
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

    def test_manager_fbs_probe_falls_back_to_singular_shop_id(self) -> None:
        client = ShopIdFallbackManagerHistoryClient()
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()

        remaining = asyncio.run(
            loss_history.merge_historical_fbo_report(
                client,
                99999,
                self._products(),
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
        self.assertEqual(
            status["history_fbs_source_mode"],
            "manager_minimal_shop_id",
        )
        self.assertEqual(len(client.fbs_paths), 2)
        self.assertIn("shopIds=99999", client.fbs_paths[0])
        self.assertIn("shopId=99999", client.fbs_paths[1])
        self.assertNotIn("shopIds=", client.fbs_paths[1])

    def test_manager_history_preserves_exact_auxiliary_source_failure(self) -> None:
        client = FailingFinanceManagerHistoryClient()
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()

        remaining = asyncio.run(
            loss_history.merge_historical_fbo_report(
                client,
                99999,
                self._products(),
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
        self.assertFalse(status["history_available"])
        self.assertFalse(status["history_authoritative"])
        self.assertEqual(status["history_source_error"], "finance:RuntimeError")
        self.assertEqual(status["history_source_error_source"], "finance")
        self.assertEqual(status["history_source_error_type"], "RuntimeError")
        self.assertEqual(status["history_source_error_status"], 0)
        self.assertEqual(status["history_error"], "r80_source:finance:RuntimeError")
        self.assertEqual(merged, {})

    def test_manager_unfiltered_fbs_rows_without_status_fail_closed(self) -> None:
        client = MissingStatusManagerHistoryClient()
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()

        remaining = asyncio.run(
            loss_history.merge_historical_fbo_report(
                client,
                99999,
                self._products(),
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
        self.assertFalse(status["history_available"])
        self.assertFalse(status["history_authoritative"])
        self.assertEqual(
            status["history_source_error"],
            "fbs:manager_all:ValueError",
        )
        self.assertEqual(
            status["history_source_error_source"],
            "fbs:manager_all",
        )
        self.assertEqual(status["history_source_error_type"], "ValueError")
        self.assertEqual(
            status["history_error"],
            "r80_source:fbs:manager_all:ValueError",
        )
        self.assertEqual(merged, {})


if __name__ == "__main__":
    unittest.main()
