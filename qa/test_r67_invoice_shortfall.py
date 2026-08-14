from __future__ import annotations

import unittest

import loss_history
from loss_history.r67_invoice_shortfall import reconcile_invoice_shortfalls


def product(*, active: int = 0, sold: int = 0) -> dict[str, object]:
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
                "quantitySold": sold,
                "quantityActive": active,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": 0,
                "quantityAdditional": 0,
                "quantityPending": 0,
            }
        ],
    }


def invoice(
    invoice_id: int,
    *,
    date: str,
    to_stock: int,
    accepted: int,
    status: str = "ACCEPTED",
) -> dict[str, object]:
    return {
        "header": {
            "id": invoice_id,
            "invoiceNumber": f"FBO-{invoice_id}",
            "invoiceStatus": {"value": status},
            "dateAccepted": date,
        },
        "detail": {
            "skuForInvoiceDtoList": [
                {
                    "id": 77,
                    "skuTitle": "Widget / Blue",
                    "quantityToStock": to_stock,
                    "quantityAccepted": accepted,
                    "purchasePrice": 125_000,
                }
            ]
        },
    }


def reconcile(products, invoices):
    return reconcile_invoice_shortfalls(
        loss_history._legacy,
        loss_history._identity,
        products,
        invoices,
        shop_id=41000,
    )


class R67InvoiceShortfallTests(unittest.TestCase):
    def test_partial_acceptance_is_historical_loss(self) -> None:
        result = reconcile(
            [product()],
            [
                invoice(
                    1,
                    date="2026-08-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=7,
                )
            ],
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_formula_version"], 9)
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.rows[0]["invoice_partial_shortfall"], 3)
        self.assertEqual(result.rows[0]["missing_source"], "historical_fbo_reconciliation")

    def test_later_stock_and_sales_cannot_erase_old_shortfall(self) -> None:
        invoices = [
            invoice(
                1,
                date="2026-08-01T10:00:00+05:00",
                to_stock=10,
                accepted=7,
            )
        ]
        before = reconcile([product(active=0, sold=7)], invoices)
        after = reconcile([product(active=500, sold=5_000)], invoices)

        self.assertEqual(before.rows[0]["missing"], 3)
        self.assertEqual(after.rows[0]["missing"], 3)

    def test_later_unrelated_supply_cannot_erase_partial_shortfall(self) -> None:
        result = reconcile(
            [product(active=100)],
            [
                invoice(
                    1,
                    date="2026-06-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=7,
                ),
                invoice(
                    2,
                    date="2026-06-10T10:00:00+05:00",
                    to_stock=100,
                    accepted=100,
                ),
            ],
        )

        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.rows[0]["invoice_partial_shortfall"], 3)

    def test_full_reject_is_removed_when_resorted_inside_window(self) -> None:
        result = reconcile(
            [product()],
            [
                invoice(
                    1,
                    date="2026-06-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=0,
                ),
                invoice(
                    2,
                    date="2026-06-20T10:00:00+05:00",
                    to_stock=10,
                    accepted=10,
                ),
            ],
        )

        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_invoice_full_reject_units"], 10)
        self.assertEqual(result.status["history_invoice_resort_recovered_units"], 10)

    def test_partial_resort_keeps_unrecovered_remainder(self) -> None:
        result = reconcile(
            [product()],
            [
                invoice(
                    1,
                    date="2026-06-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=0,
                ),
                invoice(
                    2,
                    date="2026-06-20T10:00:00+05:00",
                    to_stock=4,
                    accepted=4,
                ),
            ],
        )

        self.assertEqual(result.rows[0]["missing"], 6)
        self.assertEqual(result.rows[0]["invoice_resort_recovered"], 4)
        self.assertEqual(result.rows[0]["invoice_unresolved_reject"], 6)

    def test_acceptance_outside_resort_window_does_not_erase_reject(self) -> None:
        result = reconcile(
            [product()],
            [
                invoice(
                    1,
                    date="2026-01-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=0,
                ),
                invoice(
                    2,
                    date="2026-04-15T10:00:00+05:00",
                    to_stock=10,
                    accepted=10,
                ),
            ],
        )

        self.assertEqual(result.rows[0]["missing"], 10)
        self.assertEqual(result.rows[0]["invoice_resort_recovered"], 0)

    def test_created_invoice_is_not_counted_as_loss(self) -> None:
        result = reconcile(
            [product()],
            [
                invoice(
                    1,
                    date="2026-08-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=0,
                    status="CREATED",
                )
            ],
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_invoice_records"], 0)

    def test_multiple_historical_partial_shortfalls_accumulate(self) -> None:
        result = reconcile(
            [product()],
            [
                invoice(
                    1,
                    date="2026-05-01T10:00:00+05:00",
                    to_stock=10,
                    accepted=8,
                ),
                invoice(
                    2,
                    date="2026-07-01T10:00:00+05:00",
                    to_stock=20,
                    accepted=17,
                ),
            ],
        )

        self.assertEqual(result.rows[0]["missing"], 5)
        self.assertEqual(result.rows[0]["invoice_partial_shortfall"], 5)


if __name__ == "__main__":
    unittest.main()
