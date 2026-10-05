"""R139: defer throttled review reads and recover without refresh bursts."""
from __future__ import annotations

import asyncio
import io
import unittest
import urllib.error
from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from test_manager_connection_throttle import main, virtual_scheduler_clock
from test_review_flow import FakeEditableMessage

import uzum_cabinet
from app.request_scheduler import PriorityRequestScheduler
from uzum_cabinet import CabinetApiError, UzumCabinetClient, _retry_after_seconds
from uzum_reviews import ReviewFetchCoalescer


class RetryAfterTests(unittest.TestCase):
    def test_numeric_and_invalid_values(self) -> None:
        for value, expected in (("180", 180.0), ("0", 0.0), ("-1", 0.0)):
            with self.subTest(value=value):
                self.assertEqual(_retry_after_seconds(value), expected)
        for value in (None, "", "not-a-date", "nan", "inf", "-inf"):
            with self.subTest(value=value):
                self.assertIsNone(_retry_after_seconds(value))

    def test_http_date_and_expired_date(self) -> None:
        now = datetime(2026, 10, 5, 12, 0, tzinfo=timezone.utc)
        with patch.object(uzum_cabinet, "datetime", wraps=datetime) as clock:
            clock.now.return_value = now
            self.assertEqual(
                _retry_after_seconds(format_datetime(now + timedelta(seconds=180), usegmt=True)),
                180.0,
            )
            self.assertEqual(
                _retry_after_seconds(format_datetime(now - timedelta(seconds=10), usegmt=True)),
                0.0,
            )

    def test_sync_transport_preserves_http_date_retry_after(self) -> None:
        now = datetime(2026, 10, 5, 12, 0, tzinfo=timezone.utc)
        headers = {"retry-after": format_datetime(now + timedelta(seconds=180), usegmt=True)}
        error = urllib.error.HTTPError("https://api-seller.uzum.uz/api/seller/product-reviews", 429,
                                       "limited", headers, io.BytesIO(b"{}"))
        client = UzumCabinetClient("test-access", "test-refresh")
        with (
            patch.object(uzum_cabinet, "datetime", wraps=datetime) as clock,
            patch.object(uzum_cabinet.urllib.request, "urlopen", side_effect=error),
            self.assertRaises(CabinetApiError) as caught,
        ):
            clock.now.return_value = now
            client._open("POST", "/seller/product-reviews")
        self.assertEqual(caught.exception.retry_after, 180.0)


class ReviewRateLimitTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        self.scheduler = PriorityRequestScheduler(min_interval=0.35)
        self.client = UzumCabinetClient("test-access", "test-refresh")
        self.transport = AsyncMock(side_effect=CabinetApiError(429, "limited", retryable=True))
        for target, name, value in (
            (uzum_cabinet, "_CABINET_API_SCHEDULER", self.scheduler),
            (uzum_cabinet, "_CABINET_API_429_BASE_DELAY_SECONDS", 10.0),
            (uzum_cabinet, "_CABINET_API_429_MAX_DELAY_SECONDS", 60.0),
            (self.client, "_request_async", self.transport),
        ):
            patched = patch.object(target, name, value)
            patched.start()
            self.addCleanup(patched.stop)
        self.token_key = self.scheduler.token_key("test-refresh")

    async def request_reviews(self, shop_id: int = 5937, *, method: str = "POST"):
        return await self.client.request(method, "/seller/product-reviews?page=0&size=20",
                                         {"shopIds": [shop_id], "filter": "ALL"})

    async def test_first_429_defers_both_supported_review_read_methods(self) -> None:
        for method in ("POST", "GET"):
            with self.subTest(method=method), virtual_scheduler_clock():
                self.scheduler._gates.clear()
                before = self.transport.await_count
                with self.assertRaises(CabinetApiError) as caught:
                    await self.request_reviews(method=method)
                self.assertEqual(self.transport.await_count - before, 1)
                self.assertEqual(caught.exception.retry_after, 60.0)
                self.assertAlmostEqual(self.scheduler.cooldown_remaining(self.token_key), 60.0)

    async def test_repeated_clicks_and_sibling_shop_do_not_extend_pause(self) -> None:
        with virtual_scheduler_clock() as clock:
            with self.assertRaises(CabinetApiError):
                await self.request_reviews()
            clock[0] += 10.0
            for shop_id in (5937, 113982, 47427, 5937):
                with self.assertRaises(CabinetApiError) as caught:
                    await self.request_reviews(shop_id)
                self.assertEqual(caught.exception.code, "rate_limit_cooldown")
                self.assertAlmostEqual(caught.exception.retry_after, 50.0)
            self.assertEqual(self.transport.await_count, 1)
            self.assertEqual(clock[0], 1010.0)
            self.assertAlmostEqual(self.scheduler.cooldown_remaining(self.token_key), 50.0)

    async def test_pause_is_shared_with_another_client_using_same_session(self) -> None:
        sibling = UzumCabinetClient("rotated-access", "test-refresh")
        sibling_transport = AsyncMock(return_value={"payload": []})
        with virtual_scheduler_clock(), patch.object(sibling, "_request_async", sibling_transport):
            with self.assertRaises(CabinetApiError):
                await self.request_reviews()
            with self.assertRaises(CabinetApiError):
                await sibling.request("POST", "/seller/product-reviews", {"shopIds": [47427]})
            sibling_transport.assert_not_awaited()

    async def test_long_server_retry_after_is_honored_and_recovers(self) -> None:
        self.transport.side_effect = CabinetApiError(429, "limited", retryable=True, retry_after=180)
        with virtual_scheduler_clock() as clock:
            with self.assertRaises(CabinetApiError) as caught:
                await self.request_reviews()
            self.assertEqual(caught.exception.retry_after, 180.0)
            clock[0] += 179.0
            with self.assertRaises(CabinetApiError):
                await self.request_reviews()
            self.assertEqual(self.transport.await_count, 1)
            clock[0] += 2.0
            self.transport.side_effect = None
            self.transport.return_value = {"payload": [{"id": "recovered"}]}
            result = await self.request_reviews()
            self.assertEqual(result["payload"][0]["id"], "recovered")
            self.assertEqual(self.transport.await_count, 2)

    async def test_pause_is_rechecked_after_waiting_for_transport_permit(self) -> None:
        permit = asyncio.Semaphore(0)
        self.client._async_read_semaphore = permit
        with virtual_scheduler_clock():
            task = asyncio.create_task(self.request_reviews())
            for _ in range(4):
                await asyncio.sleep(0)
            self.scheduler.cooldown(self.token_key, 180, reduce_rate=True)
            permit.release()
            with self.assertRaises(CabinetApiError) as caught:
                await task
            self.assertEqual(caught.exception.code, "rate_limit_cooldown")
            self.transport.assert_not_awaited()
            self.assertAlmostEqual(self.scheduler.cooldown_remaining(self.token_key), 180.0)

    async def test_other_session_can_fetch_reviews_during_pause(self) -> None:
        independent = UzumCabinetClient("other-access", "other-refresh")
        transport = AsyncMock(return_value={"payload": []})
        with virtual_scheduler_clock(), patch.object(independent, "_request_async", transport):
            with self.assertRaises(CabinetApiError):
                await self.request_reviews()
            result = await independent.request("POST", "/seller/product-reviews", {"shopIds": [47427]})
            self.assertEqual(result, {"payload": []})
            transport.assert_awaited_once()

    async def test_503_still_retries_safe_review_read(self) -> None:
        self.transport.side_effect = [CabinetApiError(503, "temporary", retryable=True), {"payload": []}]
        with virtual_scheduler_clock():
            self.assertEqual(await self.request_reviews(), {"payload": []})
        self.assertEqual(self.transport.await_count, 2)

    async def test_async_transport_preserves_http_date_retry_after(self) -> None:
        now = datetime(2026, 10, 5, 12, 0, tzinfo=timezone.utc)
        response = SimpleNamespace(status_code=429, content=b"{}", json=lambda: {},
                                   headers={"retry-after": format_datetime(now + timedelta(seconds=180), usegmt=True)})
        http_client = SimpleNamespace(request=AsyncMock(return_value=response))
        with (
            patch.object(uzum_cabinet, "datetime", wraps=datetime) as clock,
            patch.object(self.client, "_shared_client", return_value=http_client),
            self.assertRaises(CabinetApiError) as caught,
        ):
            clock.now.return_value = now
            await self.client._open_async("POST", "/seller/product-reviews")
        self.assertEqual(caught.exception.retry_after, 180.0)

    async def test_force_refresh_different_page_size_and_language_cannot_bypass_pause(self) -> None:
        with (
            virtual_scheduler_clock(),
            patch.object(main, "get_fbo_cabinet_client", return_value=self.client),
            patch.object(main, "CABINET_REVIEWS_ENABLED", True),
            patch.object(main, "CABINET_REVIEWS_LIST_PATH", ""),
            patch.object(main, "CABINET_REVIEWS_LIST_METHOD", ""),
            patch.object(main, "_CABINET_REVIEW_FETCHER", ReviewFetchCoalescer()),
        ):
            first = await main.get_all_reviews_from_cabinet(5937, size=20, max_pages=1, lang="ru")
            second = await main.get_all_reviews_from_cabinet(5937, size=50, lang="uz", force_refresh=True)
            self.assertIn("429", first[2])
            self.assertIn("rate_limit_cooldown", second[2])
            self.assertEqual(self.transport.await_count, 1)

    async def test_saved_reviews_remain_visible_during_forced_refresh(self) -> None:
        main.init_cabinet_review_tables()
        user, shop = 794139, 139139
        main._upsert_cabinet_review_record(user, shop, {"id": "saved-r139", "rating": 5,
                                                      "comment": "Сохранённый отзыв"},
                                          seller_id=None, source_path="/seller/product-reviews",
                                          mark_seen=True)
        target = FakeEditableMessage()
        with (
            virtual_scheduler_clock(),
            patch.object(main, "get_fbo_cabinet_client", return_value=self.client),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "CABINET_REVIEWS_ENABLED", True),
            patch.object(main, "CABINET_REVIEWS_LIST_PATH", ""),
            patch.object(main, "CABINET_REVIEWS_LIST_METHOD", ""),
            patch.object(main, "_CABINET_REVIEW_FETCHER", ReviewFetchCoalescer()),
        ):
            await main.get_all_reviews_from_cabinet(shop, force_refresh=True)
            await main._render_reviews_menu(target, user, shop, edit=True, force_refresh=True)
        self.assertIn("ранее загруженные отзывы", target.text)
        self.assertNotIn("Отзывы пока не найдены", target.text)
        self.assertEqual(self.transport.await_count, 1)
