from __future__ import annotations

import asyncio
import unittest
from typing import Any

from loss_history import (
    FBS_STATUSES,
    HISTORY_FBS_PAGE_SIZE,
    HISTORY_FINANCE_PAGE_SIZE,
    HISTORY_INVOICE_PAGE_SIZE,
    clear_history_cache,
    load_historical_fbo_losses,
    merge_historical_fbo_fallback,
    merge_historical_fbo_report,
    reconcile_historical_fbo,
)


def product(
    *,
    sku_id: int = 77,
    title: str = "Widget / Blue",
    accepted_state: dict[str, int] | None = None,
) -> dict[str, object]:
    counters = {
        "quantitySold": 2,
        "quantityActive": 5,
        "quantityOnPhotoStudio": 0,
        "quantityArchived": 0,
        "quantityReturned": 0,
        "quantityDefected": 0,
        "quantityAdditional": 0,
        "quantityPending": 0,
    }
    counters.update(accepted_state or {})
    return {
        "productId": sku_id // 10,
        "title": "Widget",
        "skuList": [
            {
                "skuId": sku_id,
                "barcode": f"1000000000{sku_id}",
                "sellerItemCode": f"SELLER-{sku_id}",
                "skuFullTitle": title,
                "skuTitle": title,
                "price": 125_000,
                "commission": 17,
                **counters,
            }
        ],
    }


def invoice_detail(title: str = "Widget / Blue", accepted: int = 10) -> dict[str, object]:
    return {
        "skuForInvoiceDtoList": [
            {"skuTitle": title, "quantityToStock": accepted, "quantityAccepted": accepted}
        ]
    }


def finance_item(
    *,
    row_id: int = 1,
    order_id: int = 100,
    sku_id: int | None = 77,
    title: str = "Widget / Blue",
    amount: int = 2,
    amount_returns: int = 0,
    cancelled: int = 0,
    status: str = "TO_WITHDRAW",
    price: int = 125_000,
) -> dict[str, object]:
    row: dict[str, object] = {
        "id": row_id,
        "orderId": order_id,
        "productId": 7,
        "skuTitle": title,
        "amount": amount,
        "amountReturns": amount_returns,
        "cancelled": cancelled,
        "status": status,
        "sellerPrice": price,
    }
    if sku_id is not None:
        row["skuId"] = sku_id
    return row


class HistoricalFboReconciliationTests(unittest.TestCase):
    def setUp(self) -> None:
        clear_history_cache()

    def test_complete_history_detects_loss(self) -> None:
        result = reconcile_historical_fbo(
            [product()],
            [invoice_detail()],
            [],
            finance_orders=[finance_item()],
            shop_id=41000,
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(len(result.rows), 1)
        row = result.rows[0]
        self.assertEqual(row["accepted"], 10)
        self.assertEqual(row["accounted"], 7)
        self.assertEqual(row["missing"], 3)
        self.assertTrue(row["claim_eligible"])
        self.assertTrue(row["reconciliation_complete"])
        self.assertFalse(row["confirmed_loss"])
        self.assertEqual(row["evidence_level"], "historical_fbo_reconciliation")

    def test_current_product_sales_counter_is_never_used(self) -> None:
        result = reconcile_historical_fbo(
            [product(accepted_state={"quantitySold": 99_999})],
            [invoice_detail()],
            [],
            finance_orders=[finance_item(amount=2)],
            shop_id=41000,
        )

        self.assertEqual(result.rows[0]["fbo_net_sold"], 2)
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(
            result.status["history_mapping_strategy"],
            "r63_finance_order_item_ledger",
        )

    def test_finance_rows_are_deduplicated_and_partial_cancels_are_removed(
        self,
    ) -> None:
        row = finance_item(
            row_id=44,
            amount=5,
            amount_returns=1,
            cancelled=2,
        )
        row["date"] = int((4_000_000_000.0 - 100 * 86_400) * 1000)
        result = reconcile_historical_fbo(
            [product()],
            [invoice_detail()],
            [],
            finance_orders=[row, dict(row)],
            shop_id=41000,
            now=4_000_000_000.0,
        )

        self.assertEqual(result.rows[0]["gross_sold"], 3)
        self.assertEqual(result.rows[0]["buyer_returned"], 1)
        self.assertEqual(result.rows[0]["fbo_net_sold"], 2)
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.status["history_finance_cancelled_units"], 2)

    def test_cancelled_finance_row_does_not_quarantine_current_skus(self) -> None:
        result = reconcile_historical_fbo(
            [product(sku_id=77), product(sku_id=88)],
            [
                {
                    "skuForInvoiceDtoList": [
                        {
                            "skuId": 77,
                            "quantityAccepted": 10,
                            "skuTitle": "Widget / Blue",
                        }
                    ]
                }
            ],
            [],
            finance_orders=[
                finance_item(row_id=1, sku_id=77),
                finance_item(
                    row_id=2,
                    sku_id=None,
                    title="Widget / Blue",
                    amount=100,
                    status="CANCELED",
                ),
            ],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_scope_complete"])
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.status["history_finance_cancelled_units"], 100)

    def test_current_and_return_states_are_all_accounted(self) -> None:
        result = reconcile_historical_fbo(
            [product(accepted_state={"quantityDefected": 1})],
            [invoice_detail()],
            [
                {
                    "detail": {
                        "payload": {
                            "returnItems": [
                                {
                                    "skuTitle": "Widget / Blue",
                                    "amount": 2,
                                    "packedAmount": 2,
                                }
                            ]
                        }
                    }
                }
            ],
            finance_orders=[finance_item()],
            shop_id=41000,
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_complete_skus"], 1)

    def test_fbs_orders_are_removed_from_total_sold_counter(self) -> None:
        result = reconcile_historical_fbo(
            [product(accepted_state={"quantitySold": 3})],
            [invoice_detail()],
            [],
            fbs_orders=[
                {
                    "id": 1,
                    "scheme": "FBS",
                    "status": "COMPLETED",
                    "orderItems": [{"skuTitle": "Widget / Blue", "amount": 1}],
                }
            ],
            finance_orders=[
                finance_item(row_id=1, order_id=1, amount=1),
                finance_item(row_id=2, order_id=2, amount=2),
            ],
            shop_id=41000,
        )
        self.assertEqual(result.rows[0]["fbo_sold"], 2)
        self.assertEqual(result.rows[0]["missing"], 3)

    def test_in_progress_fbs_order_is_not_counted_as_a_sale(self) -> None:
        result = reconcile_historical_fbo(
            [product(accepted_state={"quantitySold": 3})],
            [invoice_detail()],
            [],
            fbs_orders=[
                {
                    "id": 1,
                    "scheme": "FBS",
                    "status": "PACKING",
                    "orderItems": [{"skuTitle": "Widget / Blue", "amount": 1}],
                }
            ],
            finance_orders=[
                finance_item(row_id=1, order_id=1, amount=1),
                finance_item(row_id=2, order_id=2, amount=3),
            ],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows[0]["fbs_net_sold"], 0)
        self.assertEqual(result.rows[0]["fbo_net_sold"], 3)
        self.assertEqual(result.rows[0]["missing"], 2)

    def test_history_scope_is_based_on_accepted_fbo_skus(self) -> None:
        unrelated = product(sku_id=88)
        del unrelated["skuList"][0]["quantityPending"]  # type: ignore[index]

        accepted = invoice_detail()
        accepted["skuForInvoiceDtoList"][0]["skuId"] = 77  # type: ignore[index]
        result = reconcile_historical_fbo(
            [product(), unrelated],
            [accepted],
            [],
            finance_orders=[finance_item()],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertTrue(result.status["history_scope_complete"])
        self.assertEqual(result.status["history_current_skus"], 2)
        self.assertEqual(result.status["history_accepted_skus"], 1)
        self.assertEqual(result.status["history_complete_skus"], 1)

    def test_recent_buyer_return_protects_goods_in_transit(self) -> None:
        now = 2_000_000_000.0
        result = reconcile_historical_fbo(
            [product()],
            [invoice_detail()],
            [],
            finance_orders=[
                {
                    "skuTitle": "Widget / Blue",
                    "amountReturns": 1,
                    "amount": 3,
                    "sellerPrice": 130_000,
                    "status": "TO_WITHDRAW",
                    "date": int((now - 86_400) * 1000),
                }
            ],
            shop_id=41000,
            now=now,
        )
        self.assertEqual(result.rows[0]["buyer_returns_in_transit"], 1)
        self.assertEqual(result.rows[0]["missing"], 2)
        self.assertEqual(result.rows[0]["price"], 130_000)

    def test_invalid_outbound_quarantines_only_affected_sku(self) -> None:
        second_invoice = invoice_detail(title="Widget / Red")
        second_invoice["skuForInvoiceDtoList"][0]["skuId"] = 88  # type: ignore[index]
        first_invoice = invoice_detail()
        first_invoice["skuForInvoiceDtoList"][0]["skuId"] = 77  # type: ignore[index]
        result = reconcile_historical_fbo(
            [product(), product(sku_id=88, title="Widget / Red")],
            [first_invoice, second_invoice],
            [],
            finance_orders=[
                finance_item(row_id=1, sku_id=77),
                {
                    **finance_item(
                        row_id=2,
                        order_id=101,
                        sku_id=88,
                        title="Widget / Red",
                    ),
                    "amount": "invalid",
                },
            ],
            shop_id=41000,
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual([row["sku_id"] for row in result.rows], [77])
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.status["history_error"], "partial_sku_coverage")
        self.assertEqual(result.status["history_skipped_skus"], 1)

    def test_incomplete_catalog_never_returns_claim_rows(self) -> None:
        result = reconcile_historical_fbo(
            [product()],
            [invoice_detail()],
            [],
            finance_orders=[finance_item()],
            shop_id=41000,
            catalog_complete=False,
        )
        self.assertEqual(result.rows, [])
        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "catalog_incomplete")
        self.assertEqual(result.status["history_diagnostic_units"], 3)

    def test_ambiguous_title_is_not_silently_matched(self) -> None:
        result = reconcile_historical_fbo(
            [product(sku_id=77), product(sku_id=88)],
            [invoice_detail()],
            [],
            shop_id=41000,
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_missing_invoice_skus"], 1)
        self.assertEqual(result.status["history_ambiguous_movements"], 1)

    def test_strong_sku_id_disambiguates_duplicate_titles(self) -> None:
        detail = invoice_detail()
        detail["skuForInvoiceDtoList"][0]["skuId"] = 77  # type: ignore[index]
        result = reconcile_historical_fbo(
            [product(sku_id=77), product(sku_id=88)],
            [detail],
            [],
            finance_orders=[finance_item(sku_id=77)],
            shop_id=41000,
        )
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["sku_id"], 77)
        self.assertEqual(result.rows[0]["missing"], 3)

    def test_canceled_invoice_and_return_are_ignored(self) -> None:
        canceled_invoice = {
            "status": "CANCELED",
            **invoice_detail(accepted=100),
        }
        canceled_return = {
            "status": "CANCELED",
            "returnItems": [
                {"skuTitle": "Widget / Blue", "packedAmount": 100}
            ],
        }
        result = reconcile_historical_fbo(
            [product()],
            [invoice_detail(), canceled_invoice],
            [canceled_return],
            finance_orders=[finance_item()],
            shop_id=41000,
        )
        self.assertEqual(result.rows[0]["accepted"], 10)
        self.assertEqual(result.rows[0]["seller_returns"], 0)
        self.assertEqual(result.rows[0]["missing"], 3)


class HistoricalFboLoadingTests(unittest.IsolatedAsyncioTestCase):
    class Client:
        language = "ru"

        def __init__(
            self,
            token: str = "token",
            *,
            full_invoice_page: bool = False,
            fail: bool = False,
        ) -> None:
            self.token = token
            self.full_invoice_page = full_invoice_page
            self.fail = fail
            self.invoice_calls: list[tuple[int, int, int]] = []
            self.return_calls: list[tuple[int, int, int]] = []
            self.fbs_calls: list[tuple[str | None, str, int, int]] = []
            self.finance_calls: list[tuple[int, int]] = []
            self.detail_calls = 0
            self.started: set[str] = set()

        async def get_seller_invoices(
            self, shop_id: int, *, page: int, size: int
        ) -> list[dict[str, object]]:
            self.invoice_calls.append((shop_id, page, size))
            self.started.add("invoice")
            if self.fail:
                raise RuntimeError("boom")
            if self.full_invoice_page and page == 0:
                return [
                    {"id": index + 1, "invoiceStatus": {"value": "ACCEPTED"}}
                    for index in range(size)
                ]
            if page == 0:
                return [{"id": 11, "invoiceStatus": {"value": "ACCEPTED"}}]
            return []

        async def get_seller_returns(
            self, shop_id: int, *, page: int, size: int
        ) -> list[dict[str, int]]:
            self.return_calls.append((shop_id, page, size))
            self.started.add("return")
            if self.fail:
                raise RuntimeError("boom")
            return []

        async def get_fbo_invoice_products(
            self, shop_id: int, invoice_id: int
        ) -> list[dict[str, object]]:
            del shop_id, invoice_id
            self.detail_calls += 1
            return [invoice_detail()]

        async def get_return(self, shop_id: int, return_id: int) -> dict[str, object]:
            del shop_id, return_id
            return {"payload": {"returnItems": []}}

        async def get_fbs_orders(
            self,
            shop_id: int,
            *,
            page: int,
            size: int,
            status: str,
            scheme: str | None,
        ) -> dict[str, object]:
            del shop_id
            self.fbs_calls.append((scheme, status, page, size))
            return {"payload": {"orders": []}}

        async def get_finance_orders(
            self,
            *,
            shop_id: int,
            page: int,
            size: int,
            group: bool = False,
        ) -> dict[str, object]:
            del shop_id, group
            self.finance_calls.append((page, size))
            if page == 0:
                return {"orderItems": [finance_item()]}
            return {"orderItems": []}

    def setUp(self) -> None:
        clear_history_cache()

    async def test_production_report_rejects_incomplete_finance_order_history(
        self,
    ) -> None:
        client = self.Client()
        status: dict[str, Any] = {"truncated_filters": []}
        merged: dict[str, dict[str, Any]] = {}
        remaining = await merge_historical_fbo_report(
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: f"sku:{row.get('sku_id') or ''}",
            successful_filters=3,
            total_filters=3,
            unavailable_filters=[],
        )

        self.assertEqual(remaining, [])
        self.assertEqual(client.invoice_calls, [])
        self.assertEqual(client.return_calls, [])
        self.assertEqual(client.fbs_calls, [])
        self.assertEqual(client.finance_calls, [])
        self.assertFalse(status["history_model_supported"])
        self.assertFalse(status["history_authoritative"])
        self.assertEqual(status["history_formula_version"], 0)
        self.assertEqual(status["history_candidate_rows"], 0)
        self.assertEqual(status["history_candidate_units"], 0)
        self.assertEqual(merged, {})

    def test_fbs_scan_covers_every_documented_order_status(self) -> None:
        self.assertEqual(
            set(FBS_STATUSES),
            {
                "CREATED",
                "PACKING",
                "PENDING_DELIVERY",
                "DELIVERING",
                "DELIVERED",
                "ACCEPTED_AT_DP",
                "DELIVERED_TO_CUSTOMER_DELIVERY_POINT",
                "COMPLETED",
                "CANCELED",
                "PENDING_CANCELLATION",
                "RETURNED",
            },
        )

    async def test_loader_fetches_details_and_returns_working_rows(self) -> None:
        client = self.Client()
        result = await load_historical_fbo_losses(client, 41000, [product()])
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(client.detail_calls, 1)
        self.assertEqual(client.invoice_calls[0], (41000, 0, HISTORY_INVOICE_PAGE_SIZE))

    async def test_manager_client_supplies_fast_invoice_and_return_history(self) -> None:
        class Cabinet:
            access_token = "manager-token"

            def __init__(self) -> None:
                self.invoice_calls = 0
                self.return_calls = 0
                self.detail_calls = 0

            async def get_seller_invoices(
                self,
                shop_id: int,
                *,
                page: int,
                size: int,
                language: str,
            ) -> list[dict[str, object]]:
                del shop_id, size, language
                self.invoice_calls += 1
                return (
                    [{"id": 11, "invoiceStatus": {"value": "ACCEPTED"}}]
                    if page == 0
                    else []
                )

            async def get_seller_returns(
                self,
                shop_id: int,
                *,
                page: int,
                size: int,
                language: str,
            ) -> list[dict[str, object]]:
                del shop_id, page, size, language
                self.return_calls += 1
                return []

            async def get_fbo_invoice_products(
                self,
                shop_id: int,
                invoice_id: int,
                *,
                language: str,
            ) -> list[dict[str, object]]:
                del shop_id, invoice_id, language
                self.detail_calls += 1
                return [invoice_detail()]

            async def get_return(
                self,
                shop_id: int,
                return_id: int,
                *,
                language: str,
            ) -> dict[str, object]:
                del shop_id, return_id, language
                return {"returnItems": []}

        client = self.Client()
        cabinet = Cabinet()
        result = await load_historical_fbo_losses(
            client,
            41000,
            [product()],
            cabinet_client=cabinet,
        )
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(client.invoice_calls, [])
        self.assertEqual(client.return_calls, [])
        self.assertEqual(client.detail_calls, 0)
        self.assertEqual(cabinet.invoice_calls, 1)
        self.assertEqual(cabinet.return_calls, 1)
        self.assertEqual(cabinet.detail_calls, 1)
        self.assertEqual(len(client.fbs_calls), 2 * len(FBS_STATUSES))
        self.assertEqual(len(client.finance_calls), 1)

    async def test_loader_marks_page_limit_as_unavailable(self) -> None:
        client = self.Client(full_invoice_page=True)
        result = await load_historical_fbo_losses(
            client, 41000, [product()], max_pages=1
        )
        self.assertEqual(result.rows, [])
        self.assertFalse(result.status["history_available"])
        self.assertTrue(result.status["history_truncated"])
        self.assertIn("invoices", result.status["history_error"])
        self.assertEqual(client.detail_calls, 0)

    async def test_loader_logs_each_history_source_stage(self) -> None:
        client = self.Client()
        with self.assertLogs(level="INFO") as captured:
            await load_historical_fbo_losses(client, 41000, [product()])

        output = "\n".join(captured.output)
        self.assertIn(
            "Historical source scan started source=invoices",
            output,
        )
        self.assertIn(
            "Historical source scan completed source=invoices",
            output,
        )
        self.assertIn(
            "Historical source scan completed source=finance",
            output,
        )

    async def test_loader_fails_closed_on_api_error(self) -> None:
        client = self.Client(fail=True)
        result = await load_historical_fbo_losses(client, 41000, [product()])
        self.assertEqual(result.rows, [])
        self.assertFalse(result.status["history_available"])
        self.assertEqual(result.status["history_error"], "invoices:RuntimeError")
        self.assertEqual(result.status["history_error_source"], "invoices")

    async def test_cache_reuses_movements_but_recalculates_current_stock(self) -> None:
        client = self.Client()
        first = await load_historical_fbo_losses(client, 41000, [product()])
        second = await load_historical_fbo_losses(
            client,
            41000,
            [product(accepted_state={"quantityActive": 6})],
        )
        self.assertEqual(first.rows[0]["missing"], 3)
        self.assertEqual(second.rows[0]["missing"], 2)
        self.assertEqual(len(client.invoice_calls), 1)
        self.assertEqual(client.detail_calls, 1)
        self.assertTrue(second.status["history_cache_hit"])

    async def test_single_flight_avoids_duplicate_parallel_scans(self) -> None:
        client = self.Client()
        first, second = await asyncio.gather(
            load_historical_fbo_losses(client, 41000, [product()]),
            load_historical_fbo_losses(client, 41000, [product()]),
        )
        self.assertEqual(len(client.invoice_calls), 1)
        self.assertEqual(client.detail_calls, 1)
        self.assertEqual(first.rows[0]["missing"], 3)
        self.assertEqual(second.rows[0]["missing"], 3)

    async def test_cache_is_scoped_by_token_and_shop(self) -> None:
        one = self.Client(token="one")
        two = self.Client(token="two")
        await load_historical_fbo_losses(one, 41000, [product()])
        await load_historical_fbo_losses(two, 41000, [product()])
        await load_historical_fbo_losses(one, 41001, [product()])
        self.assertEqual(len(one.invoice_calls), 2)
        self.assertEqual(len(two.invoice_calls), 1)

    async def test_invoice_return_fbs_and_finance_scans_start_together(self) -> None:
        client = self.Client()
        await load_historical_fbo_losses(client, 41000, [product()])
        self.assertEqual(client.started, {"invoice", "return"})
        self.assertEqual(len(client.fbs_calls), 2 * len(FBS_STATUSES))
        self.assertEqual(len(client.finance_calls), 1)

    async def test_pagination_metadata_overrides_clamped_page_size(self) -> None:
        class ClampedClient(self.Client):
            async def get_finance_orders(
                self,
                *,
                shop_id: int,
                page: int,
                size: int,
                group: bool = False,
            ) -> dict[str, object]:
                del shop_id, group
                self.finance_calls.append((page, size))
                return {
                    "orderItems": [
                        {
                            "skuTitle": "Widget / Blue",
                            "amount": 1,
                            "amountReturns": 0,
                            "sellPrice": 125_000,
                        }
                    ],
                    "totalPages": 2,
                }

        client = ClampedClient()
        result = await load_historical_fbo_losses(client, 41000, [product()])
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual([page for page, _size in client.finance_calls], [0, 1])

    async def test_fbs_loader_uses_only_swagger_parameters_and_page_limit(self) -> None:
        class SwaggerClient(self.Client):
            def __init__(self) -> None:
                super().__init__()
                self.contract_calls: list[tuple[str | None, str, int, int]] = []

            async def get_fbs_orders(
                self,
                shop_id: int,
                *,
                page: int,
                size: int,
                status: str,
                scheme: str | None,
            ) -> dict[str, object]:
                del shop_id
                self.contract_calls.append((scheme, status, page, size))
                return {"payload": {"orders": []}}

        client = SwaggerClient()
        result = await load_historical_fbo_losses(client, 41000, [product()])
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(
            {(scheme, status) for scheme, status, _page, _size in client.contract_calls},
            {(scheme, status) for scheme in ("FBS", "DBS") for status in FBS_STATUSES},
        )
        self.assertTrue(
            all(size == HISTORY_FBS_PAGE_SIZE <= 50 for *_prefix, size in client.contract_calls)
        )

    async def test_finance_loader_uses_bounded_ungrouped_pages(self) -> None:
        class SwaggerClient(self.Client):
            async def get_finance_orders(
                self,
                *,
                shop_id: int,
                page: int,
                size: int,
                group: bool = False,
            ) -> dict[str, object]:
                del shop_id
                self.finance_calls.append((page, size))
                if group:
                    raise AssertionError("finance history must remain ungrouped")
                return {"orderItems": []}

        client = SwaggerClient()
        result = await load_historical_fbo_losses(client, 41000, [product()])
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(client.finance_calls, [(0, HISTORY_FINANCE_PAGE_SIZE)])
        self.assertLessEqual(HISTORY_FINANCE_PAGE_SIZE, 1000)

    async def test_source_error_identifies_rejected_fbs_query(self) -> None:
        class RejectedRequest(RuntimeError):
            status = 400

        class RejectingClient(self.Client):
            async def get_fbs_orders(
                self,
                shop_id: int,
                *,
                page: int,
                size: int,
                status: str,
                scheme: str | None,
            ) -> dict[str, object]:
                del shop_id, page, size
                if scheme == "FBS" and status == FBS_STATUSES[0]:
                    raise RejectedRequest("bad request")
                return {"payload": {"orders": []}}

        result = await load_historical_fbo_losses(
            RejectingClient(), 41000, [product()]
        )
        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(
            result.status["history_error"],
            f"fbs:FBS:{FBS_STATUSES[0]}:RejectedRequest:400",
        )

    async def test_merge_adds_complete_history_rows(self) -> None:
        client = self.Client()
        status: dict[str, object] = {
            "missing_data_available": False,
            "missing_source": "unavailable",
            "cabinet_access_required": True,
        }
        merged: dict[str, dict[str, object]] = {}
        result = await merge_historical_fbo_fallback(
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: f"sku:{row['sku_id']}",
        )
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(merged["sku:77"]["missing"], 3)
        self.assertTrue(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "historical_fbo_reconciliation")
        self.assertFalse(status["cabinet_access_required"])

    async def test_merge_preserves_defect_quantity_on_same_sku(self) -> None:
        client = self.Client()
        status: dict[str, object] = {
            "missing_data_available": False,
            "missing_source": "unavailable",
        }
        merged: dict[str, dict[str, object]] = {
            "sku:77": {
                "sku_id": 77,
                "missing": 0,
                "defected": 4,
                "defected_source": "seller_openapi",
                "source_filters": ["DEFECTED"],
            }
        }
        await merge_historical_fbo_fallback(
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: f"sku:{row['sku_id']}",
        )
        self.assertEqual(merged["sku:77"]["missing"], 3)
        self.assertEqual(merged["sku:77"]["defected"], 4)
        self.assertEqual(
            merged["sku:77"]["defected_source"], "seller_openapi"
        )

    async def test_complete_current_balance_has_priority_over_history(self) -> None:
        client = self.Client()
        status: dict[str, object] = {
            "missing_data_available": True,
            "missing_source": "calculated_fbo_balance",
        }
        merged: dict[str, dict[str, object]] = {
            "sku:77": {
                "sku_id": 77,
                "missing": 1,
                "missing_source": "calculated_fbo_balance",
                "source_filters": ["ALL"],
            }
        }

        await merge_historical_fbo_fallback(
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: f"sku:{row['sku_id']}",
        )

        self.assertEqual(merged["sku:77"]["missing"], 1)
        self.assertEqual(merged["sku:77"]["historical_gap"], 3)
        self.assertEqual(
            merged["sku:77"]["missing_source"],
            "calculated_fbo_balance",
        )

    async def test_complete_zero_marks_data_available_and_clears_stale_path(self) -> None:
        client = self.Client()
        status: dict[str, object] = {
            "missing_data_available": False,
            "missing_source": "unavailable",
        }
        merged: dict[str, dict[str, object]] = {}
        result = await merge_historical_fbo_fallback(
            client,
            41000,
            [product(accepted_state={"quantityActive": 8})],
            status,
            merged,
            lambda row: f"sku:{row['sku_id']}",
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(merged, {})
        self.assertTrue(status["history_authoritative"])
        self.assertTrue(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "historical_fbo_reconciliation")


if __name__ == "__main__":
    unittest.main(verbosity=2)
