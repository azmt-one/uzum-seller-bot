from __future__ import annotations

import unittest

from admin_loss_diagnostics import _integer, _items, _network_failure_hint
from uzum_client import UzumNetworkUnavailableError


class R77DiagnosticsContractTests(unittest.TestCase):
    def test_integer_rejects_infinity_without_crashing(self) -> None:
        self.assertEqual(_integer(float("inf")), 0)
        self.assertEqual(_integer(float("-inf")), 0)

    def test_items_does_not_expand_bytes_into_integer_items(self) -> None:
        self.assertEqual(_items(b"ALL"), [])

    def test_network_unavailable_error_gets_operator_hint(self) -> None:
        error = UzumNetworkUnavailableError(
            "Seller API transport unavailable after retries (ConnectError): "
            "[Errno -3] Temporary failure in name resolution",
            error_type="ConnectError",
        )
        hint = _network_failure_hint(error)
        self.assertIn("DNS/сеть BotHost", hint)
        self.assertIn("автоматических", hint)


if __name__ == "__main__":
    unittest.main()
