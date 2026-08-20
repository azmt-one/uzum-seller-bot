from __future__ import annotations

import unittest

from loss_history import r93_debug_data as debug


class _Client:
    def __init__(self, pages):
        self.pages = list(pages)
        self.calls = []

    async def get_fbs_sku_stocks(self, *, page: int = 0, size: int = 50):
        self.calls.append((page, size))
        return self.pages[page] if page < len(self.pages) else {"data": {"items": []}}


class R93DebugDataTests(unittest.IsolatedAsyncioTestCase):
    async def test_v3_probe_paginates_and_exposes_only_bounded_structure(self) -> None:
        first_rows = [
            {
                "skuId": index + 1,
                "warehouseId": 55,
                "availableAmount": 3,
                "token": "must-not-leak",
                "authorization": "must-not-leak",
            }
            for index in range(50)
        ]
        client = _Client(
            [
                {"data": {"items": first_rows}, "total": 51},
                {
                    "data": {
                        "items": [
                            {
                                "skuId": 999,
                                "warehouseId": 55,
                                "availableAmount": 1,
                            }
                        ]
                    },
                    "total": 51,
                },
            ]
        )

        result = await debug.probe_fbs_v3(client)

        self.assertTrue(result["available"])
        self.assertTrue(result["complete"])
        self.assertEqual(result["pages"], 2)
        self.assertEqual(result["rows"], 51)
        self.assertEqual(client.calls, [(0, 50), (1, 50)])
        self.assertIn("skuId", result["row_keys"])
        self.assertIn("availableAmount", result["row_keys"])
        self.assertEqual(result["sample"]["skuId"], "1")
        self.assertEqual(result["sample"]["warehouseId"], "55")
        self.assertNotIn("token", result["sample"])
        self.assertNotIn("authorization", result["sample"])

    async def test_unknown_v3_envelope_stops_without_guessing(self) -> None:
        client = _Client([{"unexpectedEnvelope": {"metadata": "x"}}])

        result = await debug.probe_fbs_v3(client)

        self.assertTrue(result["available"])
        self.assertFalse(result["complete"])
        self.assertEqual(result["pages"], 1)
        self.assertEqual(result["rows"], 0)
        self.assertIn("unexpectedEnvelope", result["top_keys"])
        self.assertEqual(result["sample"], {})

    async def test_missing_v3_client_method_is_reported_not_zeroed(self) -> None:
        result = await debug.probe_fbs_v3(object())

        self.assertFalse(result["available"])
        self.assertFalse(result["complete"])
        self.assertEqual(result["error"], "client_method_missing")
        self.assertEqual(result["rows"], 0)


if __name__ == "__main__":
    unittest.main()
