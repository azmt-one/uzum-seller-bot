from __future__ import annotations

import asyncio
import unittest
from unittest.mock import AsyncMock, patch

import httpx

from uzum_client import (
    UzumApiError,
    UzumClient,
    UzumNetworkUnavailableError,
    _NETWORK_RETRY_DELAYS_SECONDS,
)


def request() -> httpx.Request:
    return httpx.Request(
        "GET",
        "https://api-seller.uzum.uz/api/seller-openapi/v1/shops",
    )


class UzumNetworkRetryTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        UzumClient.configure_request_policy(None)
        self.client = UzumClient("test-token")

    def tearDown(self) -> None:
        UzumClient.configure_request_policy(None)

    async def test_connect_error_is_retried_through_policy_then_succeeds(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            if calls < 3:
                raise httpx.ConnectError("temporary dns failure", request=request())
            return {"ok": True, "path": path, "params": kwargs.get("params")}

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()) as sleep:
            result = await self.client.get_products(41000, page=2, size=50)

        self.assertEqual(result["ok"], True)
        self.assertEqual(result["params"]["page"], 2)
        self.assertEqual(calls, 3)
        self.assertEqual(
            [call.args[0] for call in sleep.await_args_list],
            list(_NETWORK_RETRY_DELAYS_SECONDS[:2]),
        )

    async def test_read_timeout_is_retried(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            if calls == 1:
                raise httpx.ReadTimeout("temporary read timeout", request=request())
            return {"ok": True}

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()) as sleep:
            result = await self.client.get_shops()

        self.assertEqual(result, {"ok": True})
        self.assertEqual(calls, 2)
        sleep.assert_awaited_once_with(_NETWORK_RETRY_DELAYS_SECONDS[0])

    async def test_persistent_connect_error_is_finite_and_opens_circuit(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            raise httpx.ConnectError("dns still unavailable", request=request())

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()) as sleep:
            with self.assertRaises(UzumNetworkUnavailableError) as raised:
                await self.client.get_shops()

        self.assertIn("ConnectError", str(raised.exception))
        self.assertEqual(calls, len(_NETWORK_RETRY_DELAYS_SECONDS) + 1)
        self.assertEqual(sleep.await_count, len(_NETWORK_RETRY_DELAYS_SECONDS))

        # A sibling product filter must fail fast instead of repeating the
        # whole 1/2/5/10/20 retry sequence.
        with self.assertRaises(UzumNetworkUnavailableError):
            await self.client.get_products(41000, product_filter="ARCHIVE")
        self.assertEqual(calls, len(_NETWORK_RETRY_DELAYS_SECONDS) + 1)

    async def test_success_clears_expired_circuit(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            return {"ok": True}

        self.client._network_circuit_until = 1.0
        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.time.monotonic", return_value=2.0):
            result = await self.client.get_shops()

        self.assertEqual(result, {"ok": True})
        self.assertEqual(calls, 1)
        self.assertEqual(self.client._network_circuit_until, 0.0)

    async def test_post_mutation_is_never_replayed(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            raise httpx.ConnectError("unknown commit state", request=request())

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()) as sleep:
            with self.assertRaises(httpx.ConnectError):
                await self.client._request("POST", "/v1/example", json={"x": 1})

        self.assertEqual(calls, 1)
        sleep.assert_not_awaited()

    async def test_api_error_is_not_network_retried(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            raise UzumApiError(403, "forbidden")

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()) as sleep:
            with self.assertRaises(UzumApiError) as raised:
                await self.client.get_shops()

        self.assertEqual(raised.exception.status, 403)
        self.assertEqual(calls, 1)
        sleep.assert_not_awaited()

    async def test_cancelled_error_propagates_immediately(self) -> None:
        calls = 0

        async def policy(client, method, path, **kwargs):
            nonlocal calls
            calls += 1
            raise asyncio.CancelledError()

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()) as sleep:
            with self.assertRaises(asyncio.CancelledError):
                await self.client.get_shops()

        self.assertEqual(calls, 1)
        sleep.assert_not_awaited()

    async def test_retry_reenters_process_wide_policy_each_time(self) -> None:
        seen: list[tuple[str, str]] = []

        async def policy(client, method, path, **kwargs):
            seen.append((method, path))
            if len(seen) == 1:
                raise httpx.ConnectTimeout("connect timeout", request=request())
            return "ok"

        UzumClient.configure_request_policy(policy)
        with patch("uzum_client.asyncio.sleep", new=AsyncMock()):
            result = await self.client._request("GET", "/v1/shops")

        self.assertEqual(result, "ok")
        self.assertEqual(
            seen,
            [("GET", "/v1/shops"), ("GET", "/v1/shops")],
        )


if __name__ == "__main__":
    unittest.main()
