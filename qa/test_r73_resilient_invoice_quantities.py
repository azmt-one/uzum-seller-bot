from __future__ import annotations

import unittest

import loss_history
from loss_history import r72_invoice_detail_cache as r72
from loss_history import r73_invoice_quantity_recovery as recovery
from loss_history import r73_runtime as r73


def catalog_product(sku_id: int, *, title: str | None = None) -> dict[str, object]:
    name = title or f"Widget {sku_id}"
    return {
        "productId": sku_id // 10,
        "title": name,
        "skuList": [
            {
                "skuId": sku_id,
                "barcode": f"100000000{sku_id}",
                "sellerItemCode": f"SELLER-{sku_id}",
                "skuTitle": name,
                "skuFullTitle": name,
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


def header(invoice_id: int, *, date: str = "2026-08-01T10:00:00Z") -> dict[str, object]:
    return {
        "id": invoice_id,
        "shopId": 41000,
        "invoiceNumber": f"FBO-{invoice_id}",
        "invoiceStatus": {"value": "ACCEPTED"},
        "dateAccepted": date,
    }


def sku(sku_id: int, *, to_stock: int | None = None, accepted: int | None = None):
    row: dict[str, object] = {"skuId": sku_id, "skuTitle": f"Widget {sku_id}"}
    if to_stock is not None:
        row["quantityToStock"] = to_stock
    if accepted is not None:
        row["quantityAccepted"] = accepted
    return row


def product_detail(
    product_id: int,
    children: list[dict[str, object]],
    *,
    to_stock: int | None = None,
    accepted: int | None = None,
) -> dict[str, object]:
    row: dict[str, object] = {
        "productId": product_id,
        "productTitle": f"Product {product_id}",
        "skuForInvoiceDtoList": children,
    }
    if to_stock is not None:
        row["quantityToStock"] = to_stock
    if accepted is not None:
        row["quantityAccepted"] = accepted
    return row


class SellerDetailClient:
    language = "ru"
    token = "r73-test-token"

    def __init__(self, details: dict[int, object], headers: list[dict[str, object]]) -> None:
        self.details = details
        self.headers = headers
        self.detail_calls: list[tuple[int, int]] = []

    async def get_seller_invoices(self, shop_id: int, *, page: int, size: int):
        if page == 0:
            return list(self.headers)
        return []

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int):
        self.detail_calls.append((shop_id, invoice_id))
        return self.details[invoice_id]


class R73QuantityRecoveryUnitTests(unittest.TestCase):
    def normalize(self, payload):
        return recovery.normalize_detail_items(payload, loss_history._legacy)

    def test_single_sku_inherits_parent_totals_when_child_fields_are_missing(self) -> None:
        rows, stats = self.normalize(
            [product_detail(7, [sku(77)], to_stock=10, accepted=8)]
        )

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["quantityToStock"], 10)
        self.assertEqual(rows[0]["quantityAccepted"], 8)
        self.assertIn("to_stock_parent_residual", rows[0]["_r73_quantity_origin"])
        self.assertIn("accepted_parent_residual", rows[0]["_r73_quantity_origin"])
        self.assertEqual(stats.unresolved_rows, 0)

    def test_one_missing_child_is_exact_parent_residual(self) -> None:
        rows, stats = self.normalize(
            [
                product_detail(
                    7,
                    [sku(77, to_stock=6, accepted=5), sku(78)],
                    to_stock=10,
                    accepted=8,
                )
            ]
        )

        by_sku = {int(row["skuId"]): row for row in rows}
        self.assertEqual(by_sku[77]["quantityToStock"], 6)
        self.assertEqual(by_sku[77]["quantityAccepted"], 5)
        self.assertEqual(by_sku[78]["quantityToStock"], 4)
        self.assertEqual(by_sku[78]["quantityAccepted"], 3)
        self.assertEqual(stats.inferred_to_stock_rows, 1)
        self.assertEqual(stats.inferred_accepted_rows, 1)
        self.assertEqual(stats.unresolved_rows, 0)

    def test_two_unknown_children_are_not_guessed(self) -> None:
        rows, stats = self.normalize(
            [product_detail(7, [sku(77), sku(78)], to_stock=10, accepted=8)]
        )

        self.assertEqual(len(rows), 2)
        self.assertEqual(stats.unresolved_rows, 2)
        self.assertTrue(all("_r73_invalid_quantity" in row for row in rows))
        self.assertTrue(all("quantityToStock" not in row for row in rows))
        self.assertTrue(all("quantityAccepted" not in row for row in rows))

    def test_direct_child_values_are_never_replaced_by_parent_totals(self) -> None:
        rows, stats = self.normalize(
            [
                product_detail(
                    7,
                    [sku(77, to_stock=6, accepted=5), sku(78, to_stock=6, accepted=5)],
                    to_stock=10,
                    accepted=8,
                )
            ]
        )

        by_sku = {int(row["skuId"]): row for row in rows}
        self.assertEqual(by_sku[77]["quantityToStock"], 6)
        self.assertEqual(by_sku[78]["quantityToStock"], 6)
        self.assertEqual(stats.direct_complete_rows, 2)
        self.assertGreater(stats.parent_total_conflicts, 0)
        self.assertEqual(stats.unresolved_rows, 0)

    def test_generic_items_envelope_is_not_mistaken_for_sku_list(self) -> None:
        payload = {
            "payload": {
                "items": [
                    product_detail(7, [sku(77)], to_stock=10, accepted=8)
                ]
            }
        }
        rows, stats = self.normalize(payload)

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["skuId"], 77)
        self.assertEqual(rows[0]["quantityToStock"], 10)
        self.assertEqual(stats.product_rows, 1)


class R73ProductionTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        loss_history.clear_history_cache()
        r72.clear_detail_cache()

    async def merge(self, client, products):
        status: dict[str, object] = {
            "missing_source": "unavailable",
            "truncated_filters": [],
        }
        merged: dict[str, dict[str, object]] = {}
        remaining = await loss_history.merge_historical_fbo_report(
            client,
            41000,
            products,
            status,
            merged,
            lambda row: str(row.get("sku_id") or row.get("barcode") or ""),
            successful_filters=3,
            total_filters=3,
            unavailable_filters=[],
            cabinet_client=object(),
        )
        return remaining, status, merged

    async def test_parent_quantity_recovery_makes_live_shape_authoritative(self) -> None:
        client = SellerDetailClient(
            {501: [product_detail(7, [sku(77)], to_stock=10, accepted=8)]},
            [header(501)],
        )

        remaining, status, merged = await self.merge(client, [catalog_product(77)])

        self.assertEqual(remaining, [])
        self.assertTrue(status["history_authoritative"])
        self.assertTrue(status["history_zero_authoritative"])
        self.assertEqual(status["history_formula_version"], 15)
        self.assertEqual(status["history_error"], "")
        self.assertEqual(status["missing_source"], "historical_fbo_reconciliation")
        self.assertEqual(len(merged), 1)
        row = next(iter(merged.values()))
        self.assertEqual(row["missing"], 2)
        self.assertEqual(client.detail_calls, [(41000, 501)])

    async def test_one_dirty_sku_does_not_erase_other_verified_partial_shortfall(self) -> None:
        detail = [
            product_detail(7, [sku(77, to_stock=10, accepted=8)]),
            product_detail(8, [sku(88)]),
        ]
        client = SellerDetailClient({502: detail}, [header(502)])

        remaining, status, merged = await self.merge(
            client, [catalog_product(77), catalog_product(88)]
        )

        self.assertEqual(remaining, [r73.PARTIAL_FILTER])
        self.assertTrue(status["history_authoritative"])
        self.assertTrue(status["history_available"])
        self.assertFalse(status["history_zero_authoritative"])
        self.assertFalse(status["history_scope_complete"])
        self.assertEqual(status["history_formula_version"], 15)
        self.assertEqual(
            status["history_error"], "invalid_invoice_quantity_partial_verified"
        )
        self.assertEqual(status["missing_source"], "historical_fbo_reconciliation")
        self.assertEqual(status["history_r73_invalid_quantity_lines"], 1)
        self.assertEqual(status["history_r73_verified_lower_bound_units"], 2)
        self.assertTrue(status["history_r73_invalid_quantity_samples"])
        self.assertEqual(len(merged), 1)
        row = next(iter(merged.values()))
        self.assertEqual(row["missing"], 2)
        self.assertEqual(row["missing_source"], "historical_fbo_reconciliation")
        self.assertFalse(row["claim_eligible"])
        self.assertFalse(row["reconciliation_complete"])

    async def test_dirty_same_sku_cannot_make_full_reject_look_like_verified_loss(self) -> None:
        client = SellerDetailClient(
            {
                503: [product_detail(7, [sku(77, to_stock=10, accepted=0)])],
                504: [product_detail(7, [sku(77)])],
            },
            [
                header(503, date="2026-08-01T10:00:00Z"),
                header(504, date="2026-08-02T10:00:00Z"),
            ],
        )

        _remaining, status, merged = await self.merge(client, [catalog_product(77)])

        self.assertFalse(status["history_authoritative"])
        self.assertFalse(status["history_available"])
        self.assertEqual(status["history_error"], "invalid_invoice_quantity")
        self.assertEqual(status["history_r73_verified_lower_bound_units"], 0)
        self.assertEqual(merged, {})

    async def test_dirty_same_sku_preserves_only_independent_partial_shortfall(self) -> None:
        client = SellerDetailClient(
            {
                505: [product_detail(7, [sku(77, to_stock=10, accepted=8)])],
                506: [product_detail(7, [sku(77)])],
            },
            [
                header(505, date="2026-08-01T10:00:00Z"),
                header(506, date="2026-08-02T10:00:00Z"),
            ],
        )

        remaining, status, merged = await self.merge(client, [catalog_product(77)])

        self.assertEqual(remaining, [r73.PARTIAL_FILTER])
        self.assertTrue(status["history_authoritative"])
        self.assertTrue(status["history_available"])
        self.assertFalse(status["history_zero_authoritative"])
        self.assertEqual(status["history_r73_verified_lower_bound_units"], 2)
        row = next(iter(merged.values()))
        self.assertEqual(row["missing"], 2)
        self.assertEqual(row["invoice_partial_shortfall"], 2)
        self.assertEqual(row["missing_source"], "historical_fbo_reconciliation")


if __name__ == "__main__":
    unittest.main()
