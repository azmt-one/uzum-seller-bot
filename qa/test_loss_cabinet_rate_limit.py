"""Stop the current report's manager scan after exhausted HTTP 429 retries."""

from __future__ import annotations

import unittest
from contextlib import ExitStack, contextmanager
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

import loss_history
from test_connection_verification import main
from uzum_cabinet import CabinetApiError


def catalog(*, missing=None):
    sku = {"skuId": 91002, "quantityActive": 5, "quantityDefected": 0}
    if missing is not None:
        sku["quantityMissing"] = missing
    return [{"productId": 91001, "title": "QA product", "skuList": [sku]}]


async def preserve_unavailable(*args, **kwargs):
    return list(kwargs["unavailable_filters"])


@contextmanager
def report_context(cabinet):
    with ExitStack() as stack:
        for name in ("_LOSS_REPORT_CACHE", "_LOSS_REPORT_STATUS"):
            stack.enter_context(patch.dict(getattr(main, name), {}, clear=True))
        stack.enter_context(
            patch.object(
                main, "cabinet_loss_access_enabled_for_shop", return_value=True
            )
        )
        stack.enter_context(
            patch.object(main, "get_fbo_cabinet_client", return_value=cabinet)
        )
        seller = stack.enter_context(
            patch.object(main, "load_products", AsyncMock(return_value=catalog()))
        )
        history = stack.enter_context(
            patch.object(
                main,
                "merge_historical_fbo_report",
                AsyncMock(side_effect=preserve_unavailable),
            )
        )
        yield seller, history


class LossCabinetRateLimitTests(unittest.IsolatedAsyncioTestCase):
    async def test_all_429_stops_archive_and_manager_history_without_claiming_zero(
        self,
    ):
        client = main.UzumClient("qa-loss-rate-limit")
        cabinet = SimpleNamespace(
            get_loss_products_page=AsyncMock(
                side_effect=CabinetApiError(429, "limited", retry_after=180)
            )
        )
        with report_context(cabinet) as (seller, history):
            rows, unavailable = await main._load_all_time_loss_rows(client, 91000)
            status = main._loss_report_scan_status(client, 91000)
            cabinet.get_loss_products_page.assert_awaited_once()
            self.assertEqual(seller.await_count, len(main.LOSS_REPORT_FILTERS))
            history.assert_awaited_once()
            self.assertIs(history.await_args.args[0], client)
            self.assertIsNone(history.await_args.kwargs["cabinet_client"])
            self.assertEqual(unavailable, ["CABINET_ALL", "CABINET_ARCHIVED"])
            self.assertEqual(rows, [])
            self.assertTrue(status["cabinet_scan_deferred"])
            self.assertEqual(status["cabinet_fallback_error"], "cabinet_429_error")
            self.assertEqual(status["loss_truth_snapshot"].status.value, "INCOMPLETE")
            self.assertFalse(main._LOSS_REPORT_CACHE)

    async def test_archive_429_preserves_known_rows_but_keeps_result_incomplete(self):
        client = main.UzumClient("qa-loss-archive-limit")
        cabinet = SimpleNamespace(
            get_loss_products_page=AsyncMock(
                side_effect=[
                    {"payload": catalog(missing=3)},
                    CabinetApiError(429, "synthetic-upstream-secret"),
                ]
            )
        )
        with (
            report_context(cabinet) as (_, history),
            self.assertLogs(level="WARNING") as logs,
        ):
            rows, unavailable = await main._load_all_time_loss_rows(client, 91000)
            status = main._loss_report_scan_status(client, 91000)
            self.assertEqual(cabinet.get_loss_products_page.await_count, 2)
            self.assertIsNone(history.await_args.kwargs["cabinet_client"])
            self.assertEqual(unavailable, ["CABINET_ARCHIVED"])
            self.assertEqual(rows[0]["missing"], 3)
            self.assertEqual(status["loss_truth_snapshot"].status.value, "INCOMPLETE")
            self.assertFalse(main._LOSS_REPORT_CACHE)
        self.assertIn("LOSS_MANAGER_SCAN_DEFERRED", "\n".join(logs.output))
        self.assertNotIn("synthetic-upstream-secret", "\n".join(logs.output))

    async def test_next_report_rechecks_manager_after_a_rate_limited_report(self):
        client = main.UzumClient("qa-loss-recovery")
        cabinet = SimpleNamespace(
            get_loss_products_page=AsyncMock(
                side_effect=[
                    CabinetApiError(429, "limited"),
                    {"payload": catalog(missing=0)},
                    {"payload": catalog(missing=3)},
                ]
            )
        )
        with report_context(cabinet) as (_, history):
            await main._load_all_time_loss_rows(client, 91000)
            rows, unavailable = await main._load_all_time_loss_rows(client, 91000)
            status = main._loss_report_scan_status(client, 91000)
            self.assertEqual(
                [
                    call.kwargs["product_filter"]
                    for call in cabinet.get_loss_products_page.await_args_list
                ],
                ["ALL", "ALL", "ARCHIVED"],
            )
            self.assertIsNone(history.await_args_list[0].kwargs["cabinet_client"])
            self.assertIs(history.await_args_list[1].kwargs["cabinet_client"], cabinet)
            self.assertEqual(unavailable, [])
            self.assertEqual(rows[0]["missing"], 3)
            self.assertFalse(status["cabinet_scan_deferred"])
            self.assertEqual(
                status["loss_truth_snapshot"].status.value, "SUCCESS_WITH_DATA"
            )

    async def test_filter_specific_400_still_checks_archive(self):
        client = main.UzumClient("qa-loss-filter-error")
        cabinet = SimpleNamespace(
            get_loss_products_page=AsyncMock(
                side_effect=[
                    CabinetApiError(400, "invalid filter"),
                    {"payload": catalog(missing=3)},
                ]
            )
        )
        with report_context(cabinet) as (_, history):
            rows, unavailable = await main._load_all_time_loss_rows(client, 91000)
            self.assertEqual(cabinet.get_loss_products_page.await_count, 2)
            self.assertIs(history.await_args.kwargs["cabinet_client"], cabinet)
            self.assertEqual(unavailable, ["CABINET_ALL"])
            self.assertEqual(rows[0]["missing"], 3)

    async def test_real_history_merge_keeps_personal_scan_and_skips_official_manager_read(
        self,
    ):
        client = main.UzumClient("qa-loss-history-deferred")
        cabinet = SimpleNamespace(
            get_loss_products_page=AsyncMock(
                side_effect=CabinetApiError(429, "limited")
            )
        )
        movement = AsyncMock(side_effect=preserve_unavailable)
        official = AsyncMock(side_effect=AssertionError("manager read after 429"))
        with (
            report_context(cabinet),
            patch.object(
                main,
                "merge_historical_fbo_report",
                loss_history.merge_historical_fbo_report,
            ),
            patch.object(
                loss_history, "_merge_historical_fbo_movement_report", movement
            ),
            patch.object(
                loss_history._r110_official_left_out,
                "try_merge_official_left_out",
                official,
            ),
        ):
            await main._load_all_time_loss_rows(client, 91000)
            movement.assert_awaited_once()
            self.assertIs(movement.await_args.args[0], client)
            self.assertIsNone(movement.await_args.kwargs["cabinet_client"])
            official.assert_not_awaited()


if __name__ == "__main__":
    unittest.main()
