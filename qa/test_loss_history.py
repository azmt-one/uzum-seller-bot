from __future__ import annotations

import asyncio
import unittest

from loss_history import (
    clear_history_cache,
    load_historical_fbo_losses,
    merge_historical_fbo_fallback,
    reconcile_historical_fbo,
)


class HistoricalFboDiagnosticTests(unittest.TestCase):
    def setUp(self) -> None:
        clear_history_cache()

    def test_reconciliation_never_returns_claim_rows(self) -> None:
        result = reconcile_historical_fbo(
            [{"productId": 1}],
            [{"id": 2}],
            [{"id": 3}],
            shop_id=41000,
        )
        self.assertEqual(result.rows, [])
        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "diagnostic_only")

    def test_reconciliation_reports_only_safe_counts(self) -> None:
        result = reconcile_historical_fbo(
            [{"productId": 1}],
            [{"id": 2}],
            [{"id": 3}],
            shop_id=41000,
        )
        self.assertEqual(result.status["history_current_products"], 1)
        self.assertEqual(result.status["history_invoices"], 1)
        self.assertEqual(result.status["history_returns"], 1)
        self.assertEqual(result.status["history_candidate_units"], 0)


class HistoricalFboLoadingTests(unittest.IsolatedAsyncioTestCase):
    class Client:
        language = "ru"

        def __init__(
            self,
            token: str = "token",
            *,
            full_first_page: bool = False,
            fail: bool = False,
        ) -> None:
            self.token = token
            self.full_first_page = full_first_page
            self.fail = fail
            self.invoice_calls: list[tuple[int, int, int]] = []
            self.return_calls: list[tuple[int, int, int]] = []
            self.detail_calls = 0
            self.started: set[str] = set()

        async def get_seller_invoices(
            self,
            shop_id: int,
            *,
            page: int,
            size: int,
        ) -> list[dict[str, int]]:
            self.invoice_calls.append((shop_id, page, size))
            self.started.add("invoice")
            if self.fail:
                raise RuntimeError("boom")
            if self.full_first_page and page == 0:
                return [{"id": index} for index in range(50)]
            return []

        async def get_seller_returns(
            self,
            shop_id: int,
            *,
            page: int,
            size: int,
        ) -> list[dict[str, int]]:
            self.return_calls.append((shop_id, page, size))
            self.started.add("return")
            if self.fail:
                raise RuntimeError("boom")
            return []

        async def get_fbo_invoice_products(
            self,
            shop_id: int,
            invoice_id: int,
        ) -> list[dict[str, int]]:
            del shop_id, invoice_id
            self.detail_calls += 1
            return []

    def setUp(self) -> None:
        clear_history_cache()

    async def test_loader_is_diagnostic_only(self) -> None:
        client = self.Client()
        result = await load_historical_fbo_losses(
            client,
            41000,
            [{"id": 1}],
        )
        self.assertEqual(result.rows, [])
        self.assertTrue(result.status["history_available"])
        self.assertFalse(result.status["history_authoritative"])

    async def test_loader_never_requests_invoice_details(self) -> None:
        client = self.Client()
        await load_historical_fbo_losses(client, 41000, [])
        self.assertEqual(client.detail_calls, 0)
        self.assertEqual(client.invoice_calls[0], (41000, 0, 50))
        self.assertEqual(client.return_calls[0], (41000, 0, 50))

    async def test_loader_marks_page_limit_as_unavailable(self) -> None:
        client = self.Client(full_first_page=True)
        result = await load_historical_fbo_losses(
            client,
            41000,
            [],
            max_pages=1,
        )
        self.assertFalse(result.status["history_available"])
        self.assertTrue(result.status["history_truncated"])
        self.assertEqual(result.status["history_error"], "history_page_limit")

    async def test_loader_fails_closed_on_api_error(self) -> None:
        client = self.Client(fail=True)
        result = await load_historical_fbo_losses(client, 41000, [])
        self.assertEqual(result.rows, [])
        self.assertFalse(result.status["history_available"])
        self.assertEqual(result.status["history_error"], "RuntimeError")

    async def test_cache_avoids_duplicate_scans(self) -> None:
        client = self.Client()
        await load_historical_fbo_losses(client, 41000, [])
        result = await load_historical_fbo_losses(client, 41000, [])
        self.assertEqual(len(client.invoice_calls), 1)
        self.assertEqual(len(client.return_calls), 1)
        self.assertTrue(result.status["history_cache_hit"])

    async def test_single_flight_avoids_duplicate_parallel_scans(self) -> None:
        client = self.Client()
        first, second = await asyncio.gather(
            load_historical_fbo_losses(client, 41000, []),
            load_historical_fbo_losses(client, 41000, []),
        )
        self.assertEqual(len(client.invoice_calls), 1)
        self.assertEqual(len(client.return_calls), 1)
        self.assertEqual(first.rows, [])
        self.assertEqual(second.rows, [])

    async def test_cache_is_scoped_by_token(self) -> None:
        one = self.Client(token="one")
        two = self.Client(token="two")
        await load_historical_fbo_losses(one, 41000, [])
        await load_historical_fbo_losses(two, 41000, [])
        self.assertEqual(len(one.invoice_calls), 1)
        self.assertEqual(len(two.invoice_calls), 1)

    async def test_cache_is_scoped_by_shop(self) -> None:
        client = self.Client()
        await load_historical_fbo_losses(client, 41000, [])
        await load_historical_fbo_losses(client, 41001, [])
        self.assertEqual(
            [call[0] for call in client.invoice_calls],
            [41000, 41001],
        )

    async def test_invoice_and_return_indexes_start_together(self) -> None:
        client = self.Client()
        await load_historical_fbo_losses(client, 41000, [])
        self.assertEqual(client.started, {"invoice", "return"})

    async def test_merge_never_adds_diagnostics_to_claim_rows(self) -> None:
        client = self.Client()
        status: dict[str, object] = {
            "missing_data_available": False,
            "missing_source": "unavailable",
        }
        merged: dict[str, dict[str, object]] = {}
        result = await merge_historical_fbo_fallback(
            client,
            41000,
            [],
            status,
            merged,
            lambda row: str(row),
        )
        self.assertEqual(result.rows, [])
        self.assertEqual(merged, {})
        self.assertFalse(status["missing_data_available"])
        self.assertEqual(status["missing_source"], "unavailable")
        self.assertFalse(status["history_authoritative"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
