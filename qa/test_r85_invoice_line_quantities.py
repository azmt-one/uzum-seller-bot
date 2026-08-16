from __future__ import annotations

import unittest

from loss_history.r70_quantity_precedence import quantity_from_tree
from loss_history.r85_invoice_line_quantities import quantity_from_normalized_line


TO_STOCK = (
    "quantityToStock",
    "toStock",
    "quantity",
    "plannedQuantity",
    "quantityPlanned",
    "quantityDeclared",
)
ACCEPTED = (
    "quantityAccepted",
    "acceptedQuantity",
    "accepted",
    "acceptedAmount",
)


def normalized_quantity(row, aliases):
    return quantity_from_normalized_line(row, aliases, fallback=quantity_from_tree)


class R85InvoiceLineQuantityTests(unittest.TestCase):
    def test_normalized_child_to_stock_wins_over_nested_parent_total(self) -> None:
        row = {
            "skuId": 5660517,
            "quantityToStock": 4,
            "product": {
                "id": 123,
                "quantityToStock": 40,
            },
        }
        value, conflict, hits = normalized_quantity(row, TO_STOCK)
        self.assertEqual(value, 4)
        self.assertFalse(conflict)
        self.assertEqual(hits, 1)

    def test_normalized_child_accepted_wins_over_nested_parent_total(self) -> None:
        row = {
            "skuId": 5660517,
            "quantityAccepted": 3,
            "productForInvoiceDto": {
                "quantityAccepted": 30,
            },
        }
        value, conflict, hits = normalized_quantity(row, ACCEPTED)
        self.assertEqual(value, 3)
        self.assertFalse(conflict)
        self.assertEqual(hits, 1)

    def test_direct_zero_is_real_and_does_not_fall_back_to_nested_quantity(self) -> None:
        row = {
            "skuId": 1,
            "quantityToStock": 0,
            "sku": {"quantityToStock": 99, "quantity": 77},
        }
        value, conflict, hits = normalized_quantity(row, TO_STOCK)
        self.assertEqual(value, 0)
        self.assertFalse(conflict)
        self.assertEqual(hits, 1)

    def test_direct_generic_quantity_is_used_only_when_higher_aliases_absent(self) -> None:
        row = {
            "skuId": 1,
            "quantity": 7,
            "sku": {"quantity": 70},
        }
        value, conflict, hits = normalized_quantity(row, TO_STOCK)
        self.assertEqual(value, 7)
        self.assertFalse(conflict)
        self.assertEqual(hits, 1)

    def test_legacy_shape_still_recovers_nested_quantity(self) -> None:
        row = {
            "skuId": 1,
            "legacy": {"quantityToStock": 8},
        }
        value, conflict, hits = normalized_quantity(row, TO_STOCK)
        self.assertEqual(value, 8)
        self.assertFalse(conflict)
        self.assertEqual(hits, 1)

    def test_legacy_nested_same_alias_conflict_still_fails_closed(self) -> None:
        row = {
            "skuId": 1,
            "left": {"quantityToStock": 8},
            "right": {"quantityToStock": 9},
        }
        value, conflict, hits = normalized_quantity(row, TO_STOCK)
        self.assertIsNone(value)
        self.assertTrue(conflict)
        self.assertEqual(hits, 2)

    def test_global_r70_still_fails_closed_on_direct_nested_conflict(self) -> None:
        row = {
            "quantityToStock": 4,
            "product": {"quantityToStock": 40},
        }
        value, conflict, hits = quantity_from_tree(row, TO_STOCK)
        self.assertIsNone(value)
        self.assertTrue(conflict)
        self.assertEqual(hits, 2)


if __name__ == "__main__":
    unittest.main()
