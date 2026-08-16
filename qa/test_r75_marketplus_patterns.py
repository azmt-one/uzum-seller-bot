from __future__ import annotations

import unittest

import loss_history
from loss_history import r70_loss_reconciliation as r70
from loss_history import r75_flow_reconciliation as r75


NOW = 2_000_000_000.0


def _product(*, sold: int, active: int, sku_id: int = 77) -> dict[str, object]:
    return {
        "productId": 7,
        "productTitle": "Control product",
        "skuList": [
            {
                "skuId": sku_id,
                "barcode": "1000000000077",
                "skuTitle": "Control variant",
                "skuFullTitle": "Control variant",
                "price": 100_000,
                "commission": 15,
                "quantitySold": sold,
                "quantityActive": active,
                "quantityAdditional": 0,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": 0,
                "quantityPending": 0,
            }
        ],
    }


def _invoice(*, to_stock: int, accepted: int) -> dict[str, object]:
    return {
        "header": {"id": 1, "invoiceStatus": {"value": "ACCEPTED"}},
        "_r70_items": [
            {
                "productId": 7,
                "skuId": 77,
                "barcode": "1000000000077",
                "skuTitle": "Control variant",
                "quantityToStock": to_stock,
                "quantityAccepted": accepted,
            }
        ],
    }


def _reconcile(
    *,
    product: dict[str, object],
    invoice: dict[str, object],
    returns=(),
    finance=(),
):
    return r75.reconcile_flow(
        loss_history._legacy,
        r70,
        loss_history._identity,
        [product],
        [invoice],
        list(returns),
        [],
        list(finance),
        shop_id=41000,
        movement_complete=True,
        catalog_complete=True,
        now=NOW,
    )


class R75MarketPlusMovementPatternTests(unittest.TestCase):
    def test_reception_shortage_is_not_warehouse_custody_loss(self) -> None:
        # R88 live evidence for shop 41000 proved that quantityToStock can be
        # materially larger than quantityAccepted. Units that never entered
        # Uzum custody cannot later be classified as a warehouse disappearance.
        result = _reconcile(
            product=_product(sold=34, active=16),
            invoice=_invoice(to_stock=60, accepted=50),
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_flow_shipped_units"], 50)
        self.assertEqual(result.status["history_flow_custody_basis"], "quantityAccepted")
        self.assertTrue(
            result.status["history_flow_declared_reception_shortfall_excluded"]
        )

    def test_current_cancellation_transit_reduces_false_residual_gap(self) -> None:
        # Second control pattern from 41000: without current cancellations the
        # residual is 12. Ten units currently travelling back after cancellation
        # leave exactly two unresolved units. Seller return invoices are kept
        # separate from buyer reverse transit.
        seller_return = {
            "header": {
                "id": 900,
                "returnStatus": {"value": "COMPLETED"},
                "completedDate": "2026-08-01T10:00:00Z",
            },
            "detail": {
                "returnItems": [
                    {
                        "productId": 7,
                        "skuId": 77,
                        "packedAmount": 40,
                        "amount": 40,
                    }
                ]
            },
        }
        finance_cancel = {
            "id": 700,
            "orderId": 700,
            "productId": 7,
            "skuTitle": "Control variant",
            "status": "CANCELED",
            "amount": 10,
            "cancelled": 10,
            "amountReturns": 0,
            "date": NOW - 60,
        }
        result = _reconcile(
            product=_product(sold=2268, active=76),
            invoice=_invoice(to_stock=2396, accepted=2396),
            returns=[seller_return],
            finance=[finance_cancel],
        )
        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows[0]["buyer_reverse_in_transit"], 10)
        self.assertEqual(result.rows[0]["seller_returns"], 40)
        self.assertEqual(result.rows[0]["accounted"], 2394)
        self.assertEqual(result.rows[0]["missing"], 2)


if __name__ == "__main__":
    unittest.main()
