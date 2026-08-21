from __future__ import annotations

import unittest

# Importing the package is the real main.py order: it loads the historical
# R86-R93 guards first, then installs the R97 shadow bridge.
import admin_loss_diagnostics  # noqa: F401
import loss_history
from loss_history import r70_loss_reconciliation as r70
from loss_history import r75_flow_reconciliation as r75


class R97RegistryShadowTests(unittest.TestCase):
    def test_shadow_adds_diagnostics_without_changing_r89_result_rows(self) -> None:
        products = [
            {
                "productId": 7,
                "productTitle": "Widget",
                "skuList": [
                    {
                        "skuId": 77,
                        "barcode": "1000000000077",
                        "sellerItemCode": "SELLER-77",
                        "skuFullTitle": "Widget / Blue",
                        "skuTitle": "Widget / Blue",
                        "price": 125_000,
                        "commission": 17,
                        "quantitySold": 0,
                        "quantityActive": 9,
                        "quantityAdditional": 0,
                        "quantityOnPhotoStudio": 0,
                        "quantityArchived": 0,
                        "quantityReturned": 0,
                        "quantityDefected": 0,
                        "quantityPending": 0,
                    }
                ],
            }
        ]
        invoices = [
            {
                "header": {
                    "id": 1001,
                    "invoiceStatus": {"value": "ACCEPTED"},
                    "dateAccepted": "2026-08-20T08:00:00Z",
                },
                "_r70_items": [
                    {
                        "skuId": 77,
                        "barcode": "1000000000077",
                        "productId": 7,
                        "skuTitle": "Widget / Blue",
                        "quantityToStock": 10,
                        "quantityAccepted": 10,
                    }
                ],
            }
        ]

        result = r75.reconcile_flow(
            loss_history._legacy,
            r70,
            loss_history._identity,
            products,
            invoices,
            [],
            [],
            [],
            shop_id=41000,
            language="ru",
            movement_complete=True,
            catalog_complete=True,
            status_seed={"history_aux_truncated": False},
        )

        # Production R89 still sees a 1-unit custody gap. R97 is shadow-only and
        # is not allowed to modify that existing result during rollout.
        self.assertEqual(len(result.rows), 1)
        self.assertEqual(int(result.rows[0]["missing"]), 1)
        self.assertEqual(result.rows[0]["missing_source"], "historical_fbo_reconciliation")

        status = result.status
        self.assertEqual(status["history_r97_registry_mode"], "shadow_only_no_publication")
        self.assertFalse(status["history_r97_registry_publication_enabled"])
        self.assertTrue(status["history_r97_registry_shadow_ok"])
        self.assertFalse(status["history_r97_registry_exact_ready"])
        self.assertEqual(status["history_r97_registry_confirmed_units"], 0)
        self.assertEqual(status["history_r97_registry_scan_state"], "DATA_INCOMPLETE")
        self.assertIn("compensations", status["history_r97_registry_block_reason"])
        self.assertIn("defects_writeoffs", status["history_r97_registry_block_reason"])
        self.assertFalse(
            status["history_r97_registry_adapter_diagnostics"]["market_plus_allowed"]
        )


if __name__ == "__main__":
    unittest.main()
