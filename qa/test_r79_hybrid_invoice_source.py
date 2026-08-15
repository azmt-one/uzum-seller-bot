from __future__ import annotations

import inspect
import unittest
from types import SimpleNamespace

import loss_history
from loss_history import r79_hybrid_invoice_source as r79


class R79HybridInvoiceSourceTests(unittest.TestCase):
    def test_snapshot_requires_real_invoice_lines(self) -> None:
        self.assertFalse(r79._usable(None))
        self.assertFalse(r79._usable(SimpleNamespace(accepted_records=10, accepted_lines=0)))
        self.assertTrue(r79._usable(SimpleNamespace(accepted_records=10, accepted_lines=25)))

    def test_production_route_passes_cabinet_client_to_r79(self) -> None:
        source = inspect.getsource(loss_history.merge_historical_fbo_report)
        self.assertIn("_r79_hybrid_invoice_source.merge_flow_report", source)
        self.assertIn("cabinet_client", source)

    def test_r79_keeps_seller_api_for_auxiliary_movements(self) -> None:
        source = inspect.getsource(r79.merge_flow_report)
        self.assertIn("load_auxiliary_snapshot", source)
        self.assertIn("seller_client", source)
        self.assertIn("manager_cabinet_invoice_products", inspect.getsource(r79._invoice_snapshot))

    def test_r79_fails_closed_when_both_invoice_sources_have_no_lines(self) -> None:
        source = inspect.getsource(r79.merge_flow_report)
        self.assertIn('history_error="r79_invoice_lines_unavailable"', source)
        self.assertIn("history_zero_authoritative=False", source)


if __name__ == "__main__":
    unittest.main()
