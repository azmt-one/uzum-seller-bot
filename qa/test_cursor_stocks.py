import unittest
from unittest.mock import AsyncMock

from uzum_client import UzumApiError, UzumClient, UzumResponseFormatError


def page(items):
    return {"payload": {"skuAmountList": items}}


class CursorStocks(unittest.IsolatedAsyncioTestCase):
    async def test_pages_restart_and_short_page(self):
        client = UzumClient("test")
        client._request = AsyncMock(side_effect=[
            page([{"skuId": 2}, {"skuId": 11}]), page([{"skuId": 30}]), page([])])
        self.assertEqual([x["skuId"] for x in await client.load_fbs_sku_stocks(size=2)], [2, 11, 30])
        self.assertEqual(await client.load_fbs_sku_stocks(), [])
        self.assertEqual([c.kwargs["params"] for c in client._request.await_args_list],
                         [{"skuIdFrom": 0, "size": 2}, {"skuIdFrom": 11, "size": 2}, {"skuIdFrom": 0, "size": 100}])
        for call in client._request.await_args_list:
            self.assertEqual(call.args, ("GET", "/v3/fbs/sku/stocks"))

    async def test_no_partial_results_or_loops(self):
        client = UzumClient("test")
        for payload in (page([{"skuId": 1}]), page([{"skuId": 0}]), page([{"skuId": True}]),
                        page([{}]), dict(page([]), errors=[1]), [], None, page([1, 2])):
            client._request = AsyncMock(return_value=payload)
            with self.assertRaises(UzumResponseFormatError):
                await client.load_fbs_sku_stocks(size=1, max_pages=3)
            self.assertLessEqual(client._request.await_count, 2)
        with self.assertRaises(UzumResponseFormatError):
            client._request = AsyncMock(return_value=page([{"skuId": 123}]))
            await client.load_fbs_sku_stocks(size=1, max_pages=1)
        for size in (0, -1, 101, True):
            with self.assertRaises(ValueError):
                await client.get_fbs_sku_stocks(size=size)
        for value in (True, -1, 2**63, 1.5):
            with self.assertRaises(ValueError):
                await client.get_fbs_sku_stocks(sku_id_from=value)

    async def test_exact_page_and_rate_limit(self):
        client = UzumClient("test")
        client._request = AsyncMock(side_effect=[page([{"skuId": 5}]), page([])])
        self.assertEqual(await client.load_fbs_sku_stocks(size=1), [{"skuId": 5}])
        client._request = AsyncMock(side_effect=[page([{"skuId": 8}]), UzumApiError(429, "limited")])
        with self.assertRaises(UzumApiError):
            await client.load_fbs_sku_stocks(size=1)
        self.assertEqual(client._request.await_count, 2)
