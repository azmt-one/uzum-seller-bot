from __future__ import annotations

import unittest

import loss_history
from loss_history import r75_finance_reverse as reverse


class R75FinanceReverseTests(unittest.TestCase):
    def test_cancelled_and_returned_units_are_additive(self) -> None:
        effective, cancelled, returned = reverse.finance_reverse_units(
            loss_history._legacy,
            {
                "status": "PARTIALLY_CANCELLED",
                "amount": 5,
                "cancelled": 2,
                "amountReturns": 1,
            },
        )
        self.assertEqual((effective, cancelled, returned), (3, 2, 1))

    def test_combined_reverse_is_capped_by_order_line_amount(self) -> None:
        effective, cancelled, returned = reverse.finance_reverse_units(
            loss_history._legacy,
            {
                "status": "PARTIALLY_CANCELLED",
                "amount": 3,
                "cancelled": 2,
                "amountReturns": 2,
            },
        )
        self.assertEqual((effective, cancelled, returned), (3, 2, 2))

    def test_full_cancel_uses_amount_when_old_dto_lacks_cancelled_counter(self) -> None:
        effective, cancelled, returned = reverse.finance_reverse_units(
            loss_history._legacy,
            {
                "status": "CANCELED",
                "amount": 4,
                "amountReturns": 0,
            },
        )
        self.assertEqual((effective, cancelled, returned), (4, 4, 0))


if __name__ == "__main__":
    unittest.main()
