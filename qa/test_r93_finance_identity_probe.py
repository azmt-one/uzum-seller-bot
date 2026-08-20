from __future__ import annotations

import unittest

from loss_history import r93_finance_identity_probe as probe


def _identity(row):
    return str(row.get("identity") or "")


def _status(row):
    return row.get("status")


def _qty(row):
    return row.get("qty")


def _gross(row):
    return row.get("gross")


class _ApiError(RuntimeError):
    def __init__(self, status: int):
        self.status = status
        super().__init__(f"HTTP {status}")


class R93FinanceIdentityProbeTests(unittest.TestCase):
    def test_exact_page_duplicate_is_not_a_payload_collision(self) -> None:
        row = {
            "identity": "order:100|sku:77",
            "status": "DELIVERED",
            "qty": 2,
            "gross": 200_000,
        }
        result = probe.analyze_finance_rows(
            [dict(row), dict(row)],
            _identity,
            status_func=_status,
            qty_func=_qty,
            gross_func=_gross,
        )
        self.assertEqual(result["raw_rows"], 2)
        self.assertEqual(result["exact_unique_rows"], 1)
        self.assertEqual(result["exact_duplicate_rows"], 1)
        self.assertEqual(result["strong_identity_keys"], 1)
        self.assertEqual(result["strong_collision_keys"], 0)

    def test_same_strong_identity_different_payload_is_visible(self) -> None:
        rows = [
            {
                "identity": "order:100|sale:500|sku:77",
                "status": "CREATED",
                "qty": 2,
                "gross": 200_000,
            },
            {
                "identity": "order:100|sale:500|sku:77",
                "status": "DELIVERED",
                "qty": 2,
                "gross": 200_000,
            },
        ]
        result = probe.analyze_finance_rows(
            rows,
            _identity,
            status_func=_status,
            qty_func=_qty,
            gross_func=_gross,
        )
        self.assertEqual(result["exact_unique_rows"], 2)
        self.assertEqual(result["strong_identity_keys"], 1)
        self.assertEqual(result["strong_collision_keys"], 1)
        self.assertEqual(result["strong_collision_extra_payloads"], 1)
        self.assertEqual(len(result["collision_samples"]), 1)
        self.assertEqual(
            result["collision_samples"][0]["statuses"],
            ["CREATED", "DELIVERED"],
        )

    def test_sku_only_and_hash_fallback_are_never_treated_as_strong(self) -> None:
        rows = [
            {"identity": "sku:77", "status": "A", "qty": 1, "gross": 10},
            {"identity": "sku:77", "status": "B", "qty": 1, "gross": 10},
            {"identity": "hash:abc", "status": "A", "qty": 1, "gross": 10},
        ]
        result = probe.analyze_finance_rows(rows, _identity)
        self.assertEqual(result["strong_identity_keys"], 0)
        self.assertEqual(result["strong_collision_keys"], 0)
        self.assertEqual(result["weak_identity_rows"], 3)

    def test_order_plus_sku_and_sale_plus_sku_are_strong(self) -> None:
        self.assertTrue(probe._strong_identity("order:1|sku:2"))
        self.assertTrue(probe._strong_identity("sale:1|sku:2"))
        self.assertTrue(probe._strong_identity("order:1|sale:3|sku:2"))
        self.assertFalse(probe._strong_identity("order:1"))
        self.assertFalse(probe._strong_identity("sku:2"))


class R93FinanceRawProbeTests(unittest.IsolatedAsyncioTestCase):
    @staticmethod
    def _runtime(request):
        return {
            "_today_range_ms": lambda: (1_000, 2_000),
            "_finance_orders_request_extra": request,
            "_deep_items": lambda payload: payload.get("items", []),
            "_finance_rows_outside_requested_window": lambda rows, start, end: False,
        }

    async def test_access_error_is_not_converted_to_empty_rows(self) -> None:
        async def request(*args, **kwargs):
            raise _ApiError(401)

        with self.assertRaises(_ApiError):
            await probe._load_raw_finance_today(self._runtime(request), object(), 41000)

    async def test_server_error_is_not_converted_to_empty_rows(self) -> None:
        async def request(*args, **kwargs):
            raise _ApiError(503)

        with self.assertRaises(_ApiError):
            await probe._load_raw_finance_today(self._runtime(request), object(), 41000)

    async def test_http_400_mode_can_fall_back_to_other_timestamp_mode(self) -> None:
        calls = []

        async def request(*args, **kwargs):
            mode = kwargs["date_mode"]
            calls.append(mode)
            if mode == "compatibility":
                raise _ApiError(400)
            return {"items": []}

        result = await probe._load_raw_finance_today(
            self._runtime(request),
            object(),
            41000,
        )
        self.assertEqual(calls, ["compatibility", "milliseconds"])
        self.assertEqual(result["mode"], "milliseconds")
        self.assertEqual(result["rows"], [])
        self.assertTrue(result["complete"])
        self.assertEqual(
            result["errors"],
            ["compatibility:_ApiError:400"],
        )


if __name__ == "__main__":
    unittest.main()
