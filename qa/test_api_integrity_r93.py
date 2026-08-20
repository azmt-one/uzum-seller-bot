from __future__ import annotations

import asyncio
import unittest
from typing import Any
from unittest.mock import patch

from uzum_cabinet import CabinetApiError, UzumCabinetClient
from uzum_client import UzumClient, UzumResponseFormatError


class _MalformedResponse:
    status_code = 200
    headers = {"content-type": "application/json"}
    text = "{broken"
    content = b"{broken"

    def json(self) -> Any:
        raise ValueError("malformed")


class _HttpClient:
    async def request(self, *args: Any, **kwargs: Any) -> _MalformedResponse:
        return _MalformedResponse()


class _RetryingCabinet(UzumCabinetClient):
    def __init__(self, *, succeed_after: int) -> None:
        super().__init__("access", "refresh")
        self.succeed_after = int(succeed_after)
        self.calls = 0

    async def _open_async(
        self,
        method: str,
        path: str,
        *,
        payload: Any | None = None,
        form: dict[str, Any] | None = None,
        authenticated: bool = True,
        accept_language: str | None = None,
    ) -> Any:
        self.calls += 1
        if self.calls < self.succeed_after:
            raise CabinetApiError(
                429,
                "rate limited",
                retryable=True,
                retry_after=0,
            )
        return {"ok": True}


class ApiIntegrityR93Tests(unittest.TestCase):
    def test_seller_api_invalid_json_is_not_treated_as_empty(self) -> None:
        client = UzumClient("test-token")
        with patch.object(UzumClient, "_shared_client", return_value=_HttpClient()):
            with self.assertRaises(UzumResponseFormatError) as caught:
                asyncio.run(client._request_transport("GET", "/v1/test"))
        self.assertEqual(caught.exception.status, 502)

    def test_cabinet_invalid_json_is_not_treated_as_empty(self) -> None:
        client = UzumCabinetClient("access", "refresh")
        with self.assertRaises(CabinetApiError) as caught:
            client._decode_json(b"{broken", required=True)
        self.assertEqual(caught.exception.status, 502)
        self.assertEqual(caught.exception.code, "invalid_json")

    def test_cabinet_retries_safe_read_after_429(self) -> None:
        client = _RetryingCabinet(succeed_after=3)
        with patch(
            "uzum_cabinet._CABINET_READ_RETRY_DELAYS_SECONDS",
            (0.0, 0.0, 0.0),
        ):
            result = asyncio.run(client.request("GET", "/seller/shop/41000/invoice"))
        self.assertEqual(result, {"ok": True})
        self.assertEqual(client.calls, 3)

    def test_cabinet_does_not_retry_mutation(self) -> None:
        client = _RetryingCabinet(succeed_after=2)
        with self.assertRaises(CabinetApiError):
            asyncio.run(
                client.request(
                    "POST",
                    "/seller/product-reviews/reply/create",
                    {"reviewId": "1", "content": "ok"},
                )
            )
        self.assertEqual(client.calls, 1)


if __name__ == "__main__":
    unittest.main()
