from __future__ import annotations

import asyncio
import os
import unittest
from datetime import date, datetime, time, timedelta, timezone
from typing import Any
from unittest.mock import AsyncMock, patch

import uzum_cabinet
from uzum_cabinet import (
    CabinetApiError,
    UzumCabinetClient,
    filter_time_slots,
    same_slot_time,
)


UZT = timezone(timedelta(hours=5))


def _epoch_ms(value: datetime) -> int:
    return int(value.timestamp() * 1000)


class CaptureClient(UzumCabinetClient):
    def __init__(self, response: Any) -> None:
        super().__init__("access", "refresh")
        self.response = response
        self.calls: list[tuple[str, str, Any]] = []

    async def request(
        self,
        method: str,
        path: str,
        payload: Any | None = None,
        **kwargs: Any,
    ) -> Any:
        del kwargs
        self.calls.append((method, path, payload))
        return self.response


class RefreshClient(UzumCabinetClient):
    def __init__(self, saver) -> None:
        super().__init__("expired", "refresh-old", token_saver=saver)
        self.calls: list[tuple[str, str]] = []

    def _open(
        self,
        method: str,
        path: str,
        *,
        body: bytes | None = None,
        content_type: str = "application/json",
        authenticated: bool = True,
    ) -> Any:
        self.calls.append((method, path))
        if path == "/oauth/token":
            return {
                "access_token": "access-new",
                "refresh_token": "refresh-new",
            }
        if self.access_token == "expired":
            raise CabinetApiError(401, "expired", code="unauthorized")
        return {"payload": {"id": 77}}


class RejectedRefreshClient(RefreshClient):
    def _open(
        self,
        method: str,
        path: str,
        *,
        body: bytes | None = None,
        content_type: str = "application/json",
        authenticated: bool = True,
    ) -> Any:
        if path == "/oauth/token":
            raise CabinetApiError(400, "invalid refresh", code="invalid_grant")
        raise CabinetApiError(401, "expired", code="unauthorized")


class AsyncProbeClient(UzumCabinetClient):
    def __init__(self, audit_saver=None) -> None:
        super().__init__(
            "access",
            "refresh",
            audit_saver=audit_saver,
        )
        self.active_reads = 0
        self.active_writes = 0
        self.max_reads = 0
        self.max_writes = 0
        self.accept_languages: list[str | None] = []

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
        self.accept_languages.append(accept_language)
        operation = self._operation_class(method, path)
        if operation == "write":
            self.active_writes += 1
            self.max_writes = max(self.max_writes, self.active_writes)
        else:
            self.active_reads += 1
            self.max_reads = max(self.max_reads, self.active_reads)
        try:
            await asyncio.sleep(0.02)
            return {"ok": True}
        finally:
            if operation == "write":
                self.active_writes -= 1
            else:
                self.active_reads -= 1


class CabinetClientTests(unittest.TestCase):
    def test_production_client_defers_review_read_after_first_429(self) -> None:
        class SchedulerProbe:
            def __init__(self) -> None:
                self.waits: list[tuple[str, int]] = []
                self.cooldowns: list[tuple[str, float]] = []

            @staticmethod
            def token_key(token: str) -> str:
                return f"key:{token}"

            async def wait(self, token_key: str, *, priority: int) -> None:
                self.waits.append((token_key, priority))

            def cooldown_remaining(self, token_key: str) -> float:
                return 0.0

            def cooldown(
                self, token_key: str, seconds: float, *, reduce_rate: bool = False,
            ) -> None:
                assert reduce_rate
                self.cooldowns.append((token_key, seconds))

        scheduler = SchedulerProbe()
        client = UzumCabinetClient("access", "refresh")
        transport = AsyncMock(
            side_effect=[
                CabinetApiError(
                    429,
                    "Too Many Requests",
                    retryable=True,
                    retry_after=2,
                ),
                {"payload": []},
            ]
        )

        with patch.object(
            uzum_cabinet,
            "_CABINET_API_SCHEDULER",
            scheduler,
        ), patch.object(client, "_request_async", transport), self.assertRaises(CabinetApiError):
            asyncio.run(
                client.request(
                    "POST",
                    "/seller/product-reviews?page=0&size=20",
                    {"shopIds": [5937]},
                )
            )

        self.assertEqual(transport.await_count, 1)
        self.assertEqual(len(scheduler.waits), 1)
        self.assertEqual(scheduler.waits[0][0], "key:refresh")
        self.assertEqual(len(scheduler.cooldowns), 1)
        self.assertGreaterEqual(
            scheduler.cooldowns[0][1],
            uzum_cabinet._CABINET_API_429_BASE_DELAY_SECONDS,
        )

    def test_request_propagates_per_call_language(self) -> None:
        client = AsyncProbeClient()

        async def scenario() -> None:
            await client.request(
                "POST",
                "/seller/product-reviews?page=0&size=20",
                {"shopIds": [5937], "filter": "ALL"},
                accept_language="ru",
            )
            await client.request(
                "POST",
                "/seller/product-reviews?page=0&size=20",
                {"shopIds": [5937], "filter": "ALL"},
                accept_language="uz",
            )

        asyncio.run(scenario())

        self.assertEqual(client.accept_languages, ["ru", "uz"])
        self.assertEqual(
            UzumCabinetClient._accept_language("ru"),
            "ru-RU",
        )
        self.assertEqual(
            UzumCabinetClient._accept_language("uz"),
            "uz-UZ",
        )

    def test_filters_slots_in_tashkent_date_and_time(self) -> None:
        slots = [
            {
                "timeFrom": _epoch_ms(datetime(2026, 7, 28, 4, 0, tzinfo=timezone.utc)),
                "timeTo": _epoch_ms(datetime(2026, 7, 28, 5, 0, tzinfo=timezone.utc)),
            },
            {
                "timeFrom": _epoch_ms(datetime(2026, 7, 28, 12, 0, tzinfo=timezone.utc)),
                "timeTo": _epoch_ms(datetime(2026, 7, 28, 13, 0, tzinfo=timezone.utc)),
            },
        ]
        matches = filter_time_slots(
            slots,
            date_from=date(2026, 7, 28),
            date_to=date(2026, 7, 28),
            time_from=time(8, 0),
            time_to=time(12, 0),
            local_tz=UZT,
        )
        self.assertEqual(len(matches), 1)
        self.assertEqual(matches[0]["timeFrom"], slots[0]["timeFrom"])

    def test_slot_must_end_inside_selected_window(self) -> None:
        crossing = {
            "timeFrom": _epoch_ms(datetime(2026, 7, 28, 6, 30, tzinfo=timezone.utc)),
            "timeTo": _epoch_ms(datetime(2026, 7, 28, 7, 30, tzinfo=timezone.utc)),
        }
        matches = filter_time_slots(
            [crossing],
            date_from=date(2026, 7, 28),
            date_to=date(2026, 7, 28),
            time_from=time(8, 0),
            time_to=time(12, 0),
            local_tz=UZT,
        )
        self.assertEqual(matches, [])

    def test_loss_products_use_current_cabinet_endpoint(self) -> None:
        response = {
            "payload": {
                "productList": [
                    {
                        "productId": 10,
                        "skuList": [{"skuId": 20, "quantityMissing": 3}],
                    }
                ],
                "totalProductsAmount": 1,
            }
        }
        client = CaptureClient(response)
        result = asyncio.run(
            client.get_loss_products_page(
                41000,
                page=0,
                # main.py used this legacy spelling in r44.  The client must
                # normalize it to the enum accepted by the live endpoint.
                product_filter="ARCHIVED",
            )
        )
        self.assertEqual(result, response["payload"])
        self.assertEqual(len(client.calls), 1)
        method, path, payload = client.calls[0]
        self.assertEqual(method, "GET")
        self.assertIsNone(payload)
        self.assertTrue(
            path.startswith(
                "/seller/shop/41000/product/getProducts?"
            )
        )
        self.assertIn("page=0", path)
        self.assertIn("size=100", path)
        self.assertIn("filter=ARCHIVE", path)
        self.assertNotIn("filter=ARCHIVED", path)
        self.assertIn("sortBy=id", path)
        self.assertIn("order=descending", path)

    def test_manager_fbs_history_uses_cabinet_order_contract(self) -> None:
        response = {"payload": {"orders": [], "totalElements": 0}}
        client = CaptureClient(response)
        result = asyncio.run(
            client.get_fbs_orders(
                41000,
                page=2,
                size=50,
                status="COMPLETED",
                scheme="FBS",
            )
        )

        self.assertEqual(result, response)
        method, path, payload = client.calls[0]
        self.assertEqual(method, "GET")
        self.assertIsNone(payload)
        self.assertTrue(path.startswith("/seller/fbs/v2/orders?"))
        self.assertIn("page=2", path)
        self.assertIn("size=50", path)
        self.assertIn("shopIds=41000", path)
        self.assertIn("statuses=COMPLETED", path)
        self.assertIn("scheme=FBS", path)
        self.assertIn("places=STOCK%2CDROP_OFF", path)
        self.assertIn("sortBy=CREATED_DATE", path)
        self.assertIn("sortOrder=DESC", path)

    def test_manager_finance_history_uses_narrow_cross_host_endpoint(self) -> None:
        response = {"orderItems": [], "totalElements": 0}
        client = CaptureClient(response)
        result = asyncio.run(
            client.get_finance_orders(
                shop_id=41000,
                page=3,
                size=100,
                group=False,
            )
        )

        self.assertEqual(result, response)
        method, path, payload = client.calls[0]
        self.assertEqual(method, "GET")
        self.assertIsNone(payload)
        self.assertTrue(
            path.startswith(
                "https://api.uzum.uz/api/seller/finance/orders?"
            )
        )
        self.assertIn("page=3", path)
        self.assertIn("size=100", path)
        self.assertIn("shopIds=41000", path)
        self.assertEqual(
            UzumCabinetClient._audit_endpoint(path),
            "/api/seller/finance/orders",
        )

    def test_manager_bearer_cannot_be_routed_to_arbitrary_absolute_host(self) -> None:
        client = UzumCabinetClient("access", "refresh")
        with self.assertRaises(CabinetApiError) as caught:
            client._request_url(
                "https://attacker.example/api/seller/finance/orders"
            )
        self.assertEqual(caught.exception.code, "endpoint_not_allowed")

        self.assertEqual(
            client._request_url(
                "https://api.uzum.uz/api/seller/finance/orders?page=0"
            ),
            "https://api.uzum.uz/api/seller/finance/orders?page=0",
        )

    def test_get_slots_uses_current_batch_endpoint_and_exact_values(self) -> None:
        response = {
            "payload": {
                "timeSlots": [
                    {"timeFrom": 1785200400000, "timeTo": 1785204000000}
                ]
            }
        }
        client = CaptureClient(response)
        slots = asyncio.run(
            client.get_time_slots(5937, [12345], "FBO", 1785196800000)
        )
        self.assertEqual(slots, response["payload"]["timeSlots"])
        self.assertEqual(
            client.calls,
            [
                (
                    "POST",
                    "/seller/shop/5937/v2/invoice/time-slot/get",
                    {
                        "invoiceIds": [12345],
                        "poolSource": "FBO",
                        "timeFrom": 1785196800000,
                    },
                )
            ],
        )

    def test_set_slot_sends_original_time_from(self) -> None:
        client = CaptureClient({"success": True})
        asyncio.run(
            client.set_time_slot(
                5937,
                12345,
                stock_id=88,
                pool_source="FBO",
                time_from="2026-07-28T09:00:00Z",
            )
        )
        self.assertEqual(
            client.calls[0][2],
            {
                "timeFrom": "2026-07-28T09:00:00Z",
                "invoiceIds": [12345],
                "stockId": 88,
                "poolSource": "FBO",
            },
        )

    def test_get_shops_uses_manager_cabinet_endpoint(self) -> None:
        response = {"payload": [{"id": 5937, "title": "NOORZA"}]}
        client = CaptureClient(response)
        result = asyncio.run(client.get_shops())
        self.assertEqual(result, response)
        self.assertEqual(
            client.calls,
            [("GET", "/seller/shop/", None)],
        )

    def test_401_refreshes_once_and_persists_rotated_tokens(self) -> None:
        saved: list[tuple[str, str]] = []
        client = RefreshClient(lambda access, refresh: saved.append((access, refresh)))
        result = asyncio.run(client.get_invoice(5937, 77))
        self.assertEqual(result["id"], 77)
        self.assertEqual(saved, [("access-new", "refresh-new")])
        self.assertEqual(
            client.calls,
            [
                ("GET", "/seller/shop/5937/invoice/77"),
                ("POST", "/oauth/token"),
                ("GET", "/seller/shop/5937/invoice/77"),
            ],
        )

    def test_rejected_refresh_is_classified_as_reconnect_required(self) -> None:
        client = RejectedRefreshClient(lambda access, refresh: None)
        with self.assertRaises(CabinetApiError) as caught:
            asyncio.run(client.get_invoice(5937, 77))
        self.assertEqual(caught.exception.status, 401)
        self.assertEqual(caught.exception.code, "invalid_grant")

    def test_reads_are_concurrent_but_writes_are_serialized(self) -> None:
        async def scenario() -> tuple[int, int]:
            with patch.dict(
                os.environ,
                {
                    "CABINET_READ_CONCURRENCY": "4",
                    "CABINET_WRITE_CONCURRENCY": "1",
                },
                clear=False,
            ):
                client = AsyncProbeClient()
                await asyncio.gather(
                    *[
                        client.request(
                            "POST",
                            f"/seller/product-reviews?page={index}",
                            {"shopIds": [5900 + index]},
                        )
                        for index in range(4)
                    ]
                )
                await asyncio.gather(
                    *[
                        client.request(
                            "POST",
                            "/seller/product-reviews/reply/create",
                            [{"reviewId": str(index), "content": "Спасибо"}],
                            audit_shop_id=5900 + index,
                        )
                        for index in range(4)
                    ]
                )
                return client.max_reads, client.max_writes

        max_reads, max_writes = asyncio.run(scenario())
        self.assertGreater(max_reads, 1)
        self.assertEqual(max_writes, 1)

    def test_audit_records_sanitized_endpoint_and_exact_shop_scope(self) -> None:
        audit_rows: list[dict[str, Any]] = []
        client = AsyncProbeClient(
            audit_saver=lambda **values: audit_rows.append(values)
        )

        asyncio.run(
            client.request(
                "POST",
                "/seller/product-reviews/reply/create?debug=1",
                [{"reviewId": "987654", "content": "Спасибо"}],
                audit_shop_id=5937,
            )
        )

        self.assertEqual(len(audit_rows), 1)
        self.assertEqual(audit_rows[0]["shop_id"], 5937)
        self.assertEqual(
            audit_rows[0]["endpoint"],
            "/seller/product-reviews/reply/create",
        )
        self.assertEqual(audit_rows[0]["operation_class"], "write")
        self.assertEqual(audit_rows[0]["outcome"], "ok")

    def test_shop_scope_recognizes_review_shop_ids_payload(self) -> None:
        audit_rows: list[dict[str, Any]] = []
        client = AsyncProbeClient(
            audit_saver=lambda **values: audit_rows.append(values)
        )
        asyncio.run(
            client.request(
                "POST",
                "/seller/product-reviews",
                {"shopIds": [7364], "filter": "ALL"},
            )
        )
        self.assertEqual(audit_rows[0]["shop_id"], 7364)

    def test_same_slot_time_accepts_iso_and_epoch_equivalent(self) -> None:
        iso = "2026-07-28T09:00:00Z"
        epoch = _epoch_ms(datetime(2026, 7, 28, 9, 0, tzinfo=timezone.utc))
        self.assertTrue(same_slot_time(iso, epoch))


if __name__ == "__main__":
    unittest.main(verbosity=2)


class SlotResponseRegression(unittest.TestCase):
    def test_bad_payload_never_looks_empty(self) -> None:
        for payload in ({}, {"data": {"slots": []}}, {"success": False, "payload": []},
                        {"payload": {"success": False, "timeSlots": []}},
                        [None], [{"timeFrom": 123}], [{"timeFrom": 123, "timeTo": 122}]):
            with self.subTest(payload=payload), self.assertRaises(CabinetApiError):
                asyncio.run(CaptureClient(payload).get_time_slots(1, [2], "FBO", 1))
        for payload in ([], {"payload": {"timeSlots": []}}, {"data": {"timeSlots": []}}):
            self.assertEqual(asyncio.run(CaptureClient(payload).get_time_slots(1, [2], "FBO", 1)), [])

    def test_mixed_past_and_future(self) -> None:
        now = datetime(2026, 12, 20, 18, 21, tzinfo=UZT)
        future = {"timeFrom": "2026-12-21T04:00:00Z", "timeTo": "2026-12-21T16:00:00Z"}
        past = {"timeFrom": "2026-12-17T04:00:00Z", "timeTo": "2026-12-17T16:00:00Z"}
        payload = {"timeSlots": [past, None, future, dict(future, timeFrom=now.isoformat())]}
        slots = asyncio.run(CaptureClient(payload).get_time_slots(1, [2], "FBO", 1))
        skipped: list[str] = []
        self.assertEqual(filter_time_slots(
            slots, date_from=date(2026, 12, 16), date_to=date(2026, 12, 22),
            time_from=time.min, time_to=time(23, 59), local_tz=UZT, now=now,
            rejected=skipped.append,
        ), [future])
        self.assertEqual(skipped, ["past", "invalid", "past"])


if __name__ == "__main__":
    unittest.main()
