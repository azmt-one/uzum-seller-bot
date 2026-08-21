from __future__ import annotations

import unittest

from app.loss_source_profile import profile_loss_sources


class R97LossSourceProfileTests(unittest.TestCase):
    def test_nested_paths_are_visible_but_sensitive_values_and_keys_are_not(self) -> None:
        profile = profile_loss_sources(
            finance_orders=[
                {
                    "id": 10,
                    "status": "completed",
                    "operationType": "compensation",
                    "finance": {
                        "compensation": {
                            "quantity": 2,
                            "reasonCode": "warehouse_loss",
                            "customerPhone": "+998000000000",
                            "message": "secret text",
                        }
                    },
                    "authorizationToken": "secret-token",
                }
            ],
            returns=[
                {
                    "id": 20,
                    "type": "return",
                    "items": [
                        {
                            "skuId": 123,
                            "quantity": 1,
                            "buyerName": "hidden",
                        }
                    ],
                }
            ],
            fbs_orders=[],
            invoice_wrappers=[],
        )

        finance = profile["finance"]
        self.assertEqual(finance["rows"], 1)
        self.assertIn("finance", finance["field_paths"])
        self.assertIn("finance.compensation", finance["field_paths"])
        self.assertIn("finance.compensation.quantity", finance["field_paths"])
        self.assertIn("finance.compensation.reasonCode", finance["field_paths"])
        self.assertNotIn("authorizationToken", finance["field_paths"])
        self.assertFalse(any("customerPhone" in path for path in finance["field_paths"]))
        self.assertFalse(any("message" in path.casefold() for path in finance["field_paths"]))
        self.assertEqual(finance["enum_counts"]["status"], {"COMPLETED": 1})
        self.assertEqual(
            finance["enum_counts"]["operationType"],
            {"COMPENSATION": 1},
        )

        returns = profile["returns"]
        self.assertIn("items", returns["field_paths"])
        self.assertIn("items.skuId", returns["field_paths"])
        self.assertIn("items.quantity", returns["field_paths"])
        self.assertFalse(any("buyerName" in path for path in returns["field_paths"]))

    def test_profile_is_bounded_for_large_nested_arrays(self) -> None:
        profile = profile_loss_sources(
            finance_orders=[
                {
                    "rows": [
                        {f"field{i}": i for i in range(60)}
                        for _ in range(20)
                    ]
                }
            ],
            returns=[],
            fbs_orders=[],
            invoice_wrappers=[],
        )
        finance = profile["finance"]
        self.assertLessEqual(len(finance["field_paths"]), 40)
        self.assertEqual(finance["rows"], 1)


if __name__ == "__main__":
    unittest.main()
