from __future__ import annotations

import inspect
import unittest

import loss_history
from loss_history import r70_loss_reconciliation as r70
from loss_history import r75_flow_reconciliation as r75


NOW = 2_000_000_000.0


def product(
    *,
    sold: int = 0,
    active: int = 0,
    additional: int = 0,
    photo: int = 0,
    archived: int = 0,
    defected: int = 0,
    pending: int = 0,
    returned: int = 0,
    sku_id: int = 77,
    barcode: str = "1000000000077",
    product_id: int = 7,
    sku_title: str = "Widget / Blue",
) -> dict[str, object]:
    return {
        "productId": product_id,
        "productTitle": "Widget",
        "title": "Widget",
        "skuList": [
            {
                "skuId": sku_id,
                "barcode": barcode,
                "sellerItemCode": f"SELLER-{sku_id}",
                "skuFullTitle": sku_title,
                "skuTitle": sku_title,
                "price": 125_000,
                "commission": 17,
                "quantitySold": sold,
                "quantityActive": active,
                "quantityAdditional": additional,
                "quantityOnPhotoStudio": photo,
                "quantityArchived": archived,
                "quantityReturned": returned,
                "quantityDefected": defected,
                "quantityPending": pending,
            }
        ],
    }


def invoice(
    *,
    to_stock: int | None,
    accepted: int | None,
    invoice_id: int = 1,
    sku_id: int = 77,
) -> dict[str, object]:
    sku: dict[str, object] = {
        "skuId": sku_id,
        "barcode": "1000000000077",
        "skuTitle": "Widget / Blue",
        "productId": 7,
    }
    if to_stock is not None:
        sku["quantityToStock"] = to_stock
    if accepted is not None:
        sku["quantityAccepted"] = accepted
    return {
        "header": {
            "id": invoice_id,
            "invoiceStatus": {"value": "ACCEPTED"},
        },
        "_r70_items": [sku],
    }


def seller_return(
    amount: int,
    *,
    packed: int = 0,
    completed: bool = True,
) -> dict[str, object]:
    header: dict[str, object] = {
        "id": 901,
        "returnStatus": {"value": "COMPLETED" if completed else "CREATED"},
    }
    if completed:
        header["completedDate"] = "2026-08-01T10:00:00Z"
    return {
        "header": header,
        "detail": {
            "returnItems": [
                {
                    "skuId": 77,
                    "amount": amount,
                    "packedAmount": packed,
                }
            ]
        },
    }


def fbs_order(
    amount: int,
    *,
    status: str = "COMPLETED",
    order_id: int = 501,
) -> dict[str, object]:
    return {
        "id": order_id,
        "orderId": order_id,
        "scheme": "FBS",
        "status": status,
        "orderItems": [
            {
                "skuId": 77,
                "amount": amount,
            }
        ],
    }


def finance_reverse(
    *,
    cancelled: int = 0,
    returns: int = 0,
    status: str = "CANCELED",
    order_id: int = 700,
    age_seconds: int = 60,
) -> dict[str, object]:
    return {
        "id": order_id,
        "orderId": order_id,
        "productId": 7,
        "skuTitle": "Widget / Blue",
        "status": status,
        "amount": max(1, cancelled, returns),
        "cancelled": cancelled,
        "amountReturns": returns,
        "date": NOW - age_seconds,
    }


def reconcile(
    *,
    products: list[dict[str, object]] | None = None,
    invoices: list[dict[str, object]] | None = None,
    returns: list[dict[str, object]] | None = None,
    fbs: list[dict[str, object]] | None = None,
    finance: list[dict[str, object]] | None = None,
):
    return r75.reconcile_flow(
        loss_history._legacy,
        r70,
        loss_history._identity,
        products or [product()],
        invoices or [],
        returns or [],
        fbs or [],
        finance or [],
        shop_id=41000,
        language="ru",
        movement_complete=True,
        catalog_complete=True,
        now=NOW,
    )


class R75FlowReconciliationTests(unittest.TestCase):
    def test_reception_shortage_is_not_counted_as_warehouse_loss(self) -> None:
        result = reconcile(
            products=[product(active=8)],
            invoices=[invoice(to_stock=10, accepted=8)],
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_shipped_units"], 8)
        self.assertEqual(result.status["history_flow_custody_basis"], "quantityAccepted")
        self.assertTrue(
            result.status["history_flow_declared_reception_shortfall_excluded"]
        )

    def test_later_replenishment_balances_only_units_that_entered_custody(self) -> None:
        result = reconcile(
            products=[product(active=13)],
            invoices=[
                invoice(to_stock=10, accepted=8, invoice_id=1),
                invoice(to_stock=5, accepted=5, invoice_id=2),
            ],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_shipped_units"], 13)

    def test_sales_are_neutral_movement_not_loss(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=6)],
            invoices=[invoice(to_stock=10, accepted=10)],
        )
        self.assertEqual(result.rows, [])
        self.assertTrue(result.status["history_zero_authoritative"])

    def test_completed_seller_return_removes_units_from_uzum_custody(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=4)],
            invoices=[invoice(to_stock=10, accepted=10)],
            returns=[seller_return(2, packed=2)],
        )
        self.assertEqual(result.rows, [])

    def test_defected_units_count_as_physical_stock_not_shortage(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=5, defected=1)],
            invoices=[invoice(to_stock=10, accepted=10)],
        )
        self.assertEqual(result.rows, [])

    def test_current_cancelled_fbo_order_prevents_false_loss(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=5)],
            invoices=[invoice(to_stock=10, accepted=10)],
            finance=[finance_reverse(cancelled=1)],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_finance_cancelled_units"], 1)
        self.assertEqual(result.status["history_flow_finance_reverse_units"], 1)

    def test_current_buyer_return_prevents_false_loss(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=5)],
            invoices=[invoice(to_stock=10, accepted=10)],
            finance=[
                finance_reverse(
                    cancelled=0,
                    returns=1,
                    status="PROCESSING",
                )
            ],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_finance_return_units"], 1)

    def test_old_reverse_order_outside_grace_is_not_permanent_stock(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=5)],
            invoices=[invoice(to_stock=10, accepted=10)],
            finance=[
                finance_reverse(
                    cancelled=1,
                    age_seconds=(r75.BUYER_REVERSE_GRACE_DAYS + 2) * 86_400,
                )
            ],
        )
        self.assertEqual(result.rows[0]["missing"], 1)

    def test_completed_fbs_is_removed_from_total_quantity_sold(self) -> None:
        # quantitySold=6 contains 2 completed FBS units, therefore FBO sold=4.
        result = reconcile(
            products=[product(sold=6, active=6)],
            invoices=[invoice(to_stock=10, accepted=10)],
            fbs=[fbs_order(2, status="COMPLETED")],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_fbs_dbs_sold_units"], 2)

    def test_cancelled_fbs_finance_row_is_not_subtracted_from_fbo_twice(self) -> None:
        result = reconcile(
            products=[product(sold=6, active=6)],
            invoices=[invoice(to_stock=10, accepted=10)],
            fbs=[fbs_order(2, status="COMPLETED", order_id=700)],
            finance=[finance_reverse(cancelled=1, order_id=700)],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_finance_reverse_units"], 0)
        self.assertEqual(result.status["history_flow_finance_fbs_excluded_rows"], 1)

    def test_accepted_quantity_is_the_custody_baseline_even_when_declared_is_lower(self) -> None:
        result = reconcile(
            products=[product(active=12)],
            invoices=[invoice(to_stock=10, accepted=12)],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_shipped_units"], 12)
        self.assertEqual(result.status["history_flow_invoice_overaccepted_units"], 2)

    def test_missing_declared_quantity_is_authoritative_when_accepted_is_present(self) -> None:
        result = reconcile(
            products=[product(active=8)],
            invoices=[invoice(to_stock=None, accepted=8)],
        )
        self.assertFalse(result.status["history_partial_verified"])
        self.assertTrue(result.status["history_zero_authoritative"])
        self.assertEqual(result.status["history_error"], "")

    def test_missing_accepted_quantity_fails_closed(self) -> None:
        result = reconcile(
            products=[product(active=8)],
            invoices=[invoice(to_stock=10, accepted=None)],
        )
        self.assertFalse(result.status["history_authoritative"])
        self.assertFalse(result.status["history_zero_authoritative"])
        self.assertGreater(result.status["history_flow_invoice_invalid_lines"], 0)

    def test_finance_product_id_and_sku_title_maps_to_current_sku(self) -> None:
        row = finance_reverse(cancelled=1)
        row.pop("id", None)
        result = reconcile(
            products=[product(sold=4, active=5)],
            invoices=[invoice(to_stock=10, accepted=10)],
            finance=[row],
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_finance_reverse_units"], 1)

    def test_pending_seller_return_requested_amount_is_not_counted_until_packed(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=4)],
            invoices=[invoice(to_stock=10, accepted=10)],
            returns=[seller_return(2, packed=0, completed=False)],
        )
        self.assertEqual(result.rows[0]["missing"], 2)

    def test_completed_seller_return_can_use_requested_amount_when_packed_missing(self) -> None:
        result = reconcile(
            products=[product(sold=4, active=4)],
            invoices=[invoice(to_stock=10, accepted=10)],
            returns=[seller_return(2, packed=0, completed=True)],
        )
        self.assertEqual(result.rows, [])

    def test_unmapped_invoice_line_fails_closed(self) -> None:
        bad = invoice(to_stock=10, accepted=8)
        bad["_r70_items"] = [
            {
                "skuId": 999999,
                "quantityToStock": 10,
                "quantityAccepted": 8,
            }
        ]
        result = reconcile(products=[product(active=8)], invoices=[bad])
        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_error"], "flow_mapping_incomplete")

    def test_production_route_does_not_require_manager_session(self) -> None:
        source = inspect.getsource(loss_history.merge_historical_fbo_report)
        self.assertNotIn("if cabinet_client is None", source)
        self.assertIn("_merge_historical_fbo_movement_report", source)

    def test_formula_version_and_no_resort_matching_are_stable(self) -> None:
        result = reconcile(
            products=[product(active=8)],
            invoices=[invoice(to_stock=10, accepted=8)],
        )
        self.assertEqual(result.status["history_formula_version"], 111)
        self.assertEqual(
            result.status["history_mapping_strategy"],
            "r111_accepted_fbo_custody_baseline",
        )
        self.assertEqual(
            result.status["history_flow_formula"],
            "quantityAccepted-fboOutboundUpperBound-currentFboStock-"
            "sellerReturns-currentBuyerReverse-compensated",
        )
        self.assertEqual(result.status["history_resort_matching"], "disabled_not_sku_attributable")


if __name__ == "__main__":
    unittest.main()
