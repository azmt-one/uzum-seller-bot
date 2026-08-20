from __future__ import annotations

import unittest
from unittest.mock import patch

import uzum_cabinet
from loss_history import r93_cabinet_json_truth as truth


class _SyncResponse:
    status = 200

    def __init__(self, body: bytes) -> None:
        self.body = body

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False

    def read(self) -> bytes:
        return self.body


class _AsyncResponse:
    def __init__(self, body: bytes, *, status_code: int = 200) -> None:
        self.content = body
        self.status_code = status_code

    def json(self):
        import json

        return json.loads(self.content.decode("utf-8"))


class _AsyncTransport:
    def __init__(self, response: _AsyncResponse) -> None:
        self.response = response

    async def request(self, *args, **kwargs):
        return self.response


class R93CabinetJsonTruthTests(unittest.IsolatedAsyncioTestCase):
    def test_valid_json_and_truly_empty_success_remain_supported(self) -> None:
        self.assertEqual(truth.decode_success_json(b'{"items":[]}'), {"items": []})
        self.assertEqual(truth.decode_success_json(b""), {})

    def test_nonempty_invalid_success_body_fails_closed(self) -> None:
        with self.assertRaises(uzum_cabinet.CabinetApiError) as context:
            truth.decode_success_json(b"<html>bad gateway</html>")
        self.assertEqual(context.exception.status, 502)
        self.assertEqual(context.exception.code, "invalid_json")
        self.assertTrue(context.exception.retryable)

    def test_sync_transport_does_not_turn_invalid_200_into_empty_data(self) -> None:
        client = uzum_cabinet.UzumCabinetClient("access", "refresh")
        with patch(
            "loss_history.r93_cabinet_json_truth.urllib.request.urlopen",
            return_value=_SyncResponse(b"proxy returned html"),
        ):
            with self.assertRaises(uzum_cabinet.CabinetApiError) as context:
                truth.open_sync(client, "GET", "/seller/shop/41000/product")
        self.assertEqual(context.exception.code, "invalid_json")

    async def test_async_transport_does_not_turn_invalid_200_into_empty_data(self) -> None:
        client = uzum_cabinet.UzumCabinetClient("access", "refresh")
        transport = _AsyncTransport(_AsyncResponse(b"not-json"))
        with patch.object(client, "_shared_client", return_value=transport):
            with self.assertRaises(uzum_cabinet.CabinetApiError) as context:
                await truth.open_async(
                    client,
                    "GET",
                    "/seller/shop/41000/product",
                )
        self.assertEqual(context.exception.status, 502)
        self.assertEqual(context.exception.code, "invalid_json")


if __name__ == "__main__":
    unittest.main()
