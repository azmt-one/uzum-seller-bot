from __future__ import annotations

import asyncio
import unittest
from datetime import datetime, timezone
from urllib.parse import parse_qs, urlsplit

from app.fbo_cancel_reason_probe import (
    probe_fbo_cancel_reasons,
    render_fbo_cancel_reason_probe,
)


class FakeCabinet:
    def __init__(self, rows):
        self.rows = rows
        self.calls: list[tuple[str, str]] = []

    async def request(self, method, path, *args, **kwargs):
        self.calls.append((str(method), str(path)))
        return {"payload": {"orderItems": list(self.rows)}}

    async def get_fbs_orders(self, *args, **kwargs):
        raise AssertionError("R105 must never call FBS/DBS order API")


class R105CancelReasonProbeTests(unittest.TestCase):
    def test_explicit_fbo_is_separate_from_unknown_and_non_fbo(self):
        rows = [
            {
                "status": "CANCELED",
                "scheme": "FBO",
                "cancelReason": "Товара не оказалось в заказе",
                "skuId": 101,
                "productId": 201,
            },
            {
                "status": "CANCELED",
                "cancelReason": "Недостача на складе",
                "skuId": 102,
            },
            {
                "status": "CANCELED",
                "scheme": "FBS",
                "cancelReason": "Товар отсутствует",
                "skuId": 103,
            },
            {
                "status": "PARTIALLY_CANCELLED",
                "scheme": "DBS",
                "cancelReason": "Товар отсутствует",
                "skuId": 104,
            },
        ]
        cabinet = FakeCabinet(rows)
        result = asyncio.run(
            probe_fbo_cancel_reasons(
                cabinet,
                41000,
                lookback_days=30,
                now=datetime(2026, 8, 22, tzinfo=timezone.utc),
            )
        )

        self.assertEqual(result["fbs_dbs_order_requests"], 0)
        self.assertEqual(result["explicit_fbo_rows"], 1)
        self.assertEqual(result["unknown_scheme_rows"], 1)
        self.assertEqual(result["ignored_non_fbo_rows"], 2)
        self.assertEqual(
            result["matched_reason_counts_fbo"],
            {"Товара не оказалось в заказе": 1},
        )
        self.assertEqual(result["matched_reason_counts_unknown"], {"Недостача": 1})
        self.assertEqual(result["matched_sku_count_fbo"], 1)
        self.assertEqual(result["matched_sku_count_unknown"], 1)
        self.assertFalse(result["client_state_changed"])
        self.assertEqual(result["confirmed_losses"], 0)
        self.assertTrue(all("/seller/fbs/" not in path for _, path in cabinet.calls))
        self.assertTrue(all("/seller/dbs/" not in path for _, path in cabinet.calls))

    def test_statuses_are_encoded_as_array_query_items(self):
        cabinet = FakeCabinet([])
        asyncio.run(
            probe_fbo_cancel_reasons(
                cabinet,
                41000,
                lookback_days=1,
                now=datetime(2026, 8, 22, tzinfo=timezone.utc),
            )
        )
        self.assertEqual(len(cabinet.calls), 1)
        method, path = cabinet.calls[0]
        self.assertEqual(method, "GET")
        query = parse_qs(urlsplit(path).query)
        self.assertEqual(query.get("statuses"), ["CANCELED", "PARTIALLY_CANCELLED"])
        self.assertEqual(query.get("shopIds"), ["41000"])

    def test_renderer_does_not_expose_arbitrary_reason_text(self):
        rows = [
            {
                "status": "CANCELED",
                "scheme": "FBO",
                "cancelReason": "private customer free-form text 998901234567",
                "skuId": 123,
            }
        ]
        cabinet = FakeCabinet(rows)
        result = asyncio.run(
            probe_fbo_cancel_reasons(
                cabinet,
                41000,
                lookback_days=1,
                now=datetime(2026, 8, 22, tzinfo=timezone.utc),
            )
        )
        rendered = render_fbo_cancel_reason_probe(result)
        self.assertNotIn("private customer", rendered)
        self.assertNotIn("998901234567", rendered)
        self.assertIn("cancelReason", rendered)
        self.assertIn("Явно FBO", rendered)


if __name__ == "__main__":
    unittest.main()
