from __future__ import annotations

import unittest

import loss_history
from uzum_cabinet import UzumCabinetClient
from uzum_client import UzumClient


class R75ProductionRouteTests(unittest.TestCase):
    def test_real_uzum_client_uses_r75_transport_contract(self) -> None:
        client = UzumClient("qa-token")
        self.assertTrue(loss_history._supports_r75_client(client))

    def test_manager_cabinet_client_uses_r75_transport_contract(self) -> None:
        client = UzumCabinetClient("manager-access", "manager-refresh")
        self.assertTrue(loss_history._supports_r75_client(client))

    def test_plain_in_memory_adapter_cannot_masquerade_as_live_client(self) -> None:
        class Adapter:
            async def get_seller_invoices(self, *args, **kwargs):
                return []

            async def get_fbo_invoice_products(self, *args, **kwargs):
                return []

            async def get_seller_returns(self, *args, **kwargs):
                return []

            async def get_return(self, *args, **kwargs):
                return {}

            async def get_fbs_orders(self, *args, **kwargs):
                return []

            async def get_finance_orders(self, *args, **kwargs):
                return []

        self.assertFalse(loss_history._supports_r75_client(Adapter()))


if __name__ == "__main__":
    unittest.main()
