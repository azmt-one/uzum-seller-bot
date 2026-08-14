from __future__ import annotations

import unittest

from loss_history.r68_invoice_quantities import QuantityCompatLegacy


class R68StatusVersionTests(unittest.TestCase):
    def test_diagnostics_keys_are_stable(self) -> None:
        class Legacy:
            @staticmethod
            def _quantity(source, *names):
                for name in names:
                    if name in source:
                        value = source[name]
                        return int(value) if value is not None else None
                return None

        compat = QuantityCompatLegacy(Legacy())
        diagnostics = compat.diagnostics()
        self.assertEqual(
            set(diagnostics),
            {
                "history_invoice_accepted_alias_hits",
                "history_invoice_to_stock_alias_hits",
                "history_invoice_overaccepted_normalized",
                "history_invoice_missing_accepted_quantity",
                "history_invoice_missing_to_stock_quantity",
            },
        )


if __name__ == "__main__":
    unittest.main()
