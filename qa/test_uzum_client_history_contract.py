from __future__ import annotations

import unittest
from unittest.mock import AsyncMock, patch

from uzum_client import UzumClient


class HistoricalFboEndpointContractTests(unittest.IsolatedAsyncioTestCase):
    async def test_seller_invoices_use_documented_shop_scoped_path(self) -> None:
        client = UzumClient("test-token")

        with patch.object(
            client,
            "_request",
            new_callable=AsyncMock,
            return_value={"payload": []},
        ) as request:
            await client.get_seller_invoices(41000, page=2, size=50)

        request.assert_awaited_once_with(
            "GET",
            "/v1/shop/41000/invoice",
            params={"page": 2, "size": 50},
        )

    async def test_seller_returns_use_documented_shop_scoped_path(self) -> None:
        client = UzumClient("test-token")

        with patch.object(
            client,
            "_request",
            new_callable=AsyncMock,
            return_value={"payload": []},
        ) as request:
            await client.get_seller_returns(41000, page=3, size=50)

        request.assert_awaited_once_with(
            "GET",
            "/v1/shop/41000/return",
            params={"page": 3, "size": 50},
        )


if __name__ == "__main__":
    unittest.main()
