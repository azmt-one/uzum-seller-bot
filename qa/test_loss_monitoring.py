from __future__ import annotations

import unittest

from loss_monitoring import (
    missing_quantity_is_reportable,
    observe_loss_quantities,
    preserve_unavailable_quantities,
)


class LossMonitoringTests(unittest.TestCase):
    def test_deprecated_zero_is_observed_but_not_reportable(self) -> None:
        observed = observe_loss_quantities(
            {"quantityMissing": 0, "quantityDefected": 2}
        )
        self.assertTrue(observed.missing_available)
        self.assertTrue(observed.defected_available)
        self.assertEqual(observed.missing, 0)
        self.assertEqual(observed.defected, 2)
        self.assertFalse(missing_quantity_is_reportable(observed))

    def test_positive_deprecated_value_remains_reportable(self) -> None:
        observed = observe_loss_quantities({"quantityMissing": 3})
        self.assertTrue(missing_quantity_is_reportable(observed))

    def test_compatibility_aliases_are_supported(self) -> None:
        observed = observe_loss_quantities(
            {"shortageQuantity": "3", "damagedQuantity": "1"}
        )
        self.assertEqual(observed.missing, 3)
        self.assertEqual(observed.defected, 1)

    def test_absent_fields_are_not_treated_as_zero(self) -> None:
        observed = observe_loss_quantities({"quantityActive": 15})
        self.assertFalse(observed.missing_available)
        self.assertFalse(observed.defected_available)
        self.assertIsNone(observed.missing)
        self.assertIsNone(observed.defected)

    def test_missing_api_field_preserves_last_known_counter(self) -> None:
        previous = {
            "sku_id:10": {"missing_qty": 4, "defected_qty": 1},
        }
        current = {
            "sku_id:10": {"missing_qty": 0, "defected_qty": 2},
        }
        merged = preserve_unavailable_quantities(
            previous,
            current,
            missing_available=False,
            defected_available=True,
        )
        self.assertEqual(merged["sku_id:10"]["missing_qty"], 4)
        self.assertEqual(merged["sku_id:10"]["defected_qty"], 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
