from __future__ import annotations

import unittest

from loss_history.r68_invoice_quantities import QuantityCompatLegacy


class FakeLegacy:
    @staticmethod
    def _first(source, *names):
        lowered = {str(key).casefold(): key for key in source}
        for name in names:
            key = name if name in source else lowered.get(str(name).casefold())
            if key is not None:
                return source.get(key)
        return None

    @classmethod
    def _quantity(cls, source, *names):
        value = cls._first(source, *names)
        if value is None or isinstance(value, bool):
            return None
        try:
            number = int(value)
        except (TypeError, ValueError):
            return None
        return number if number >= 0 else None


class R68InvoiceQuantityCompatibilityTests(unittest.TestCase):
    def test_documented_fields_are_unchanged(self) -> None:
        compat = QuantityCompatLegacy(FakeLegacy())
        row = {"quantityToStock": 10, "quantityAccepted": 7}

        self.assertEqual(
            compat._quantity(row, "quantityToStock", "quantity_to_stock", "toStock"),
            10,
        )
        self.assertEqual(compat._quantity(row, "quantityAccepted"), 7)
        self.assertEqual(compat.diagnostics()["history_invoice_accepted_alias_hits"], 0)
        self.assertEqual(compat.diagnostics()["history_invoice_to_stock_alias_hits"], 0)

    def test_manager_aliases_are_supported(self) -> None:
        compat = QuantityCompatLegacy(FakeLegacy())
        row = {"quantity": 12, "acceptedQuantity": 9}

        self.assertEqual(
            compat._quantity(row, "quantityToStock", "quantity_to_stock", "toStock"),
            12,
        )
        self.assertEqual(compat._quantity(row, "quantityAccepted"), 9)
        diagnostics = compat.diagnostics()
        self.assertEqual(diagnostics["history_invoice_accepted_alias_hits"], 1)
        self.assertEqual(diagnostics["history_invoice_to_stock_alias_hits"], 1)

    def test_overacceptance_is_zero_shortfall_not_global_failure(self) -> None:
        compat = QuantityCompatLegacy(FakeLegacy())
        row = {"quantityToStock": 5, "quantityAccepted": 7}

        planned = compat._quantity(
            row, "quantityToStock", "quantity_to_stock", "toStock"
        )
        accepted = compat._quantity(row, "quantityAccepted")

        self.assertEqual(planned, 7)
        self.assertEqual(accepted, 7)
        self.assertEqual(
            compat.diagnostics()["history_invoice_overaccepted_normalized"], 1
        )

    def test_missing_quantity_still_fails_closed(self) -> None:
        compat = QuantityCompatLegacy(FakeLegacy())
        row = {"skuId": 77}

        self.assertIsNone(
            compat._quantity(row, "quantityToStock", "quantity_to_stock", "toStock")
        )
        self.assertIsNone(compat._quantity(row, "quantityAccepted"))
        diagnostics = compat.diagnostics()
        self.assertEqual(
            diagnostics["history_invoice_missing_to_stock_quantity"], 1
        )
        self.assertEqual(
            diagnostics["history_invoice_missing_accepted_quantity"], 1
        )

    def test_negative_values_remain_invalid(self) -> None:
        compat = QuantityCompatLegacy(FakeLegacy())
        row = {"quantityToStock": -1, "quantityAccepted": 0}

        self.assertIsNone(
            compat._quantity(row, "quantityToStock", "quantity_to_stock", "toStock")
        )
        self.assertEqual(compat._quantity(row, "quantityAccepted"), 0)


if __name__ == "__main__":
    unittest.main()
