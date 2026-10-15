"""R132: slow a throttled manager session without weakening shop ownership."""

from __future__ import annotations

import asyncio
import math
import unittest
from contextlib import contextmanager
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock, patch

from test_connection_verification import client_with, connection_context, main

import uzum_cabinet
from app import request_scheduler
from app.request_scheduler import (
    PriorityRequestScheduler,
    request_priority,
    request_priority_scope,
)
from uzum_cabinet import CabinetApiError, UzumCabinetClient


@contextmanager
def virtual_scheduler_clock():
    clock = [1000.0]
    real_sleep = asyncio.sleep

    async def sleep(seconds):
        if seconds > 0:
            clock[0] = math.nextafter(clock[0] + seconds, math.inf)
        await real_sleep(0)

    with (
        patch.object(
            request_scheduler, "time", SimpleNamespace(monotonic=lambda: clock[0])
        ),
        patch.object(request_scheduler.asyncio, "sleep", sleep),
    ):
        yield clock


class ManagerPacingTests(unittest.IsolatedAsyncioTestCase):
    async def test_manager_stays_slower_after_cooldown_and_recovers_without_new_429(
        self,
    ):
        scheduler = PriorityRequestScheduler(min_interval=0.35)
        with virtual_scheduler_clock() as clock:
            scheduler.cooldown("manager", 180, reduce_rate=True)
            await scheduler.wait("manager", priority=0)
            self.assertGreaterEqual(clock[0], 1180.0)
            first = clock[0]
            await scheduler.wait("manager", priority=0)
            self.assertAlmostEqual(clock[0] - first, 1.0)

            # Personal API keys keep their configured rate.
            await scheduler.wait("personal", priority=0)
            personal_first = clock[0]
            await scheduler.wait("personal", priority=0)
            self.assertAlmostEqual(clock[0] - personal_first, 0.35)

            clock[0] += 301.0
            await scheduler.wait("manager", priority=0)
            recovered_first = clock[0]
            await scheduler.wait("manager", priority=0)
            self.assertAlmostEqual(clock[0] - recovered_first, 0.35)

    async def test_repeated_429s_reduce_rate_with_a_cap(self):
        scheduler = PriorityRequestScheduler(min_interval=0.35)
        with virtual_scheduler_clock() as clock:
            for expected in (1.0, 2.0, 4.0, 5.0, 5.0):
                scheduler.cooldown("manager", 0, reduce_rate=True)
                await scheduler.wait("manager", priority=0)
                first = clock[0]
                await scheduler.wait("manager", priority=0)
                self.assertAlmostEqual(clock[0] - first, expected)

    async def test_an_operator_slower_interval_is_preserved(self):
        scheduler = PriorityRequestScheduler(min_interval=10.0)
        with virtual_scheduler_clock() as clock:
            scheduler.cooldown("manager", 1, reduce_rate=True)
            await scheduler.wait("manager", priority=0)
            first = clock[0]
            await scheduler.wait("manager", priority=0)
            self.assertAlmostEqual(clock[0] - first, 10.0)

    async def test_ordinary_cooldown_does_not_enable_adaptive_rate(self):
        scheduler = PriorityRequestScheduler(min_interval=0.35)
        with virtual_scheduler_clock() as clock:
            scheduler.cooldown("personal", 10)
            await scheduler.wait("personal", priority=0)
            first = clock[0]
            await scheduler.wait("personal", priority=0)
            self.assertAlmostEqual(clock[0] - first, 0.35)

    async def test_connection_overtakes_background_work_but_honors_cooldown(self):
        scheduler = PriorityRequestScheduler(min_interval=0.35)
        order = []
        with virtual_scheduler_clock() as clock:
            scheduler.cooldown("manager", 10, reduce_rate=True)

            async def wait_for(label, priority):
                await scheduler.wait("manager", priority=priority)
                self.assertGreaterEqual(clock[0], 1010.0)
                order.append(label)

            background = asyncio.create_task(wait_for("background", 20))
            connection = asyncio.create_task(wait_for("connection", 0))
            await asyncio.gather(background, connection)
        self.assertEqual(order, ["connection", "background"])

    async def test_priority_scope_is_task_local_and_resets_after_errors(self):
        original = request_priority("/seller/shop/")

        async def scoped(priority):
            with request_priority_scope(priority):
                await asyncio.sleep(0)
                return request_priority("/seller/shop/")

        self.assertEqual(await asyncio.gather(scoped(0), scoped(20)), [0, 20])
        with self.assertRaisesRegex(RuntimeError, "test"), request_priority_scope(0):
            raise RuntimeError("test")
        self.assertEqual(request_priority("/seller/shop/"), original)

    async def test_every_production_429_reduces_rate_including_final_failure(self):
        scheduler = SimpleNamespace(
            token_key=lambda _: "manager",
            wait=AsyncMock(),
            cooldown=Mock(),
            cooldown_remaining=Mock(return_value=0.0),
        )
        client = UzumCabinetClient("test-access", "test-refresh")
        for method, path, expected_calls in (
            ("GET", "/seller/shop/", 1),
            ("POST", "/seller/product-reviews/reply", 1),
        ):
            scheduler.cooldown.reset_mock()
            transport = AsyncMock(
                side_effect=CabinetApiError(
                    429,
                    "limited",
                    retryable=True,
                    retry_after=180,
                )
            )
            with (
                patch.object(uzum_cabinet, "_CABINET_API_SCHEDULER", scheduler),
                patch.object(client, "_request_async", transport),
                self.assertRaises(CabinetApiError),
            ):
                await client.request(method, path)
            self.assertEqual(transport.await_count, expected_calls)
            self.assertEqual(scheduler.cooldown.call_count, expected_calls)
            for call in scheduler.cooldown.call_args_list:
                self.assertGreaterEqual(call.args[1], 180)
                self.assertTrue(call.kwargs["reduce_rate"])


class ShopDirectoryTests(unittest.IsolatedAsyncioTestCase):
    async def test_one_list_resolves_review_sellers_for_all_visible_shops(self):
        cabinet = SimpleNamespace(
            get_shops=AsyncMock(
                return_value={
                    "payload": [
                        {"id": 123197, "sellerId": 42},
                        {"shopId": "123519", "seller": {"id": 43}},
                        {"id": 124675, "ownerId": 44},
                        {"id": 125323, "merchantId": 45},
                    ]
                }
            )
        )
        with patch.dict(main._CABINET_REVIEW_SELLER_CACHE, {}, clear=True):
            for shop, seller in (
                (123197, "42"),
                (123519, "43"),
                (124675, "44"),
                (125323, "45"),
            ):
                self.assertEqual(
                    await main._cabinet_seller_id_for_shop(cabinet, shop), seller
                )
        cabinet.get_shops.assert_awaited_once()

    async def test_shop_list_429_does_not_cache_guessed_seller_ids(self):
        cabinet = SimpleNamespace(
            get_shops=AsyncMock(side_effect=CabinetApiError(429, "limited"))
        )
        with patch.dict(main._CABINET_REVIEW_SELLER_CACHE, {}, clear=True):
            with self.assertRaises(CabinetApiError):
                await main._cabinet_seller_id_for_shop(cabinet, 123519)
            self.assertEqual(main._CABINET_REVIEW_SELLER_CACHE, {})

    async def test_review_metadata_cannot_authorize_a_shop_missing_from_live_manager_list(
        self,
    ):
        priorities = []

        async def shops():
            priorities.append(request_priority("/seller/shop/"))
            return {"payload": []}

        cabinet = SimpleNamespace(get_shops=AsyncMock(side_effect=shops))
        with (
            patch.dict(main._CABINET_REVIEW_SELLER_CACHE, {123519: "42"}, clear=True),
            patch.object(main, "get_fbo_cabinet_client", return_value=cabinet),
            request_priority_scope(20),
        ):
            self.assertIsNone(await main._cabinet_shop_visible(123519))
            self.assertEqual(request_priority("/seller/shop/"), 20)
        cabinet.get_shops.assert_awaited_once()
        self.assertEqual(priorities, [0])

    async def test_connection_does_not_cache_a_previously_visible_manager_shop(self):
        cabinet = SimpleNamespace(
            get_shops=AsyncMock(
                side_effect=[
                    {"payload": [{"id": 123519}]},
                    {"payload": []},
                ]
            )
        )
        with patch.object(main, "get_fbo_cabinet_client", return_value=cabinet):
            self.assertEqual((await main._cabinet_shop_visible(123519))["id"], 123519)
            self.assertIsNone(await main._cabinet_shop_visible(123519))
        self.assertEqual(cabinet.get_shops.await_count, 2)


class Connection429Tests(unittest.IsolatedAsyncioTestCase):
    async def test_initial_and_final_manager_429_keep_retry_state_and_do_not_grant_access(
        self,
    ):
        for lang in ("ru", "uz"):
            for final_check in (False, True):
                with (
                    self.subTest(lang=lang, final=final_check),
                    connection_context(
                        client_with([{"id": 123519}]), lang=lang
                    ) as mocks,
                ):
                    error = CabinetApiError(429, "synthetic-upstream-value")
                    mocks["_cabinet_shop_visible"].side_effect = (
                        [{"id": 123519}, error] if final_check else error
                    )
                    with self.assertLogs(level="WARNING") as logs:
                        await main.connect_shop_by_staff(
                            mocks["message"], "123519", mocks["state"]
                        )
                    mocks["set_shop_connection_mode"].assert_not_called()
                    mocks["_upsert_connected_shop"].assert_not_called()
                    mocks["state"].clear.assert_not_called()
                    mocks["save_staff_shop_status"].assert_called_with(
                        131001,
                        123519,
                        "verification_failed",
                        "manager_rate_limited",
                    )
                    text = mocks["answer_message"].call_args.args[1]
                    self.assertIn(
                        "hali yakunlanmadi" if lang == "uz" else "пока не завершено",
                        text,
                    )
                    self.assertNotIn("фоновые проверки", text)
                    self.assertNotIn("fon tekshiruvlarini", text)
                    self.assertNotIn(
                        "synthetic-upstream-value", text + "\n".join(logs.output)
                    )
                    self.assertIn("endpoint=/seller/shop/", "\n".join(logs.output))


    async def test_shop_directory_fails_fast_during_existing_cooldown(self):
        scheduler = SimpleNamespace(
            token_key=lambda _: "manager",
            wait=AsyncMock(),
            cooldown=Mock(),
            cooldown_remaining=Mock(side_effect=[0.0, 45.0]),
        )
        client = UzumCabinetClient("test-access", "test-refresh")
        transport = AsyncMock(
            side_effect=CabinetApiError(
                429, "limited", retryable=True, retry_after=10,
            )
        )
        with (
            patch.object(uzum_cabinet, "_CABINET_API_SCHEDULER", scheduler),
            patch.object(client, "_request_async", transport),
        ):
            with self.assertRaises(CabinetApiError) as first:
                await client.request("GET", "/seller/shop/")
            self.assertEqual(first.exception.status, 429)
            with self.assertRaises(CabinetApiError) as repeated:
                await client.request("GET", "/seller/shop/")

        self.assertEqual(repeated.exception.code, "rate_limit_cooldown")
        self.assertEqual(repeated.exception.retry_after, 45.0)
        self.assertEqual(transport.await_count, 1)
        self.assertEqual(scheduler.cooldown.call_count, 1)
        self.assertEqual(scheduler.wait.await_count, 1)


if __name__ == "__main__":
    unittest.main()
