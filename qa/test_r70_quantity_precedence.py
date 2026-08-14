from __future__ import annotations

import unittest

import loss_history
from loss_history import r67_invoice_shortfall as r67
from loss_history import r70_loss_reconciliation as r70


def product() -> dict[str, object]:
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
            }
        ],
    }


def invoice_with_generic_quantity() -> dict[str, object]:
    return {
        "header": {
            "id": 1,
            "invoiceNumber": "FBO-1",
            "invoiceStatus": {"value": "ACCEPTED"},
            "dateAccepted": "2026-08-01T10:00:00+05:00",
        },
        "_r70_items": [
            {
                "id": 77,
                "skuId": 77,
                "skuTitle": "Widget / Blue",
                "quantityToStock": 10,
                "quantityAccepted": 7,
                # Generic quantity may describe another aspect of the DTO and
                # must not override the documented invoice quantity.
                "quantity": 999,
                "accepted": 999,
            }
        ],
    }


class R70QuantityPrecedenceTests(unittest.TestCase):
    def test_documented_quantity_fields_win_over_generic_aliases(self) -> None:
        result = r70.reconcile_invoice_shortfalls(
            r67,
            loss_history._legacy,
            loss_history._identity,
            [product()],
            [invoice_with_generic_quantity()],
            shop_id=41000,
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "")
        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.rows[0]["invoice_partial_shortfall"], 3)

    def test_same_documented_alias_conflict_still_fails_closed(self) -> None:
        record = invoice_with_generic_quantity()
        record["_r70_items"][0]["quantityInfo"] = {"quantityToStock": 11}  # type: ignore[index]
        result = r70.reconcile_invoice_shortfalls(
            r67,
            loss_history._legacy,
            loss_history._identity,
            [product()],
            [record],
            shop_id=41000,
        )

        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "invoice_quantity_conflict")
        self.assertEqual(result.rows, [])


if __name__ == "__main__":
    unittest.main()
