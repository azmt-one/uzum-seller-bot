from __future__ import annotations

import __future__
import ast
import asyncio
import hashlib
import json
import logging
import sqlite3
import tempfile
import time
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock, patch

import uzum_cabinet
from app.data_integrity import DataValidationError, IncompleteDataError, PaginationEvidence
from app.logistics_scan import commit_reminder_window, scan_reminder_window
from app.review_menu import ReviewMenuRefresh, render_reviews_menu
from uzum_cabinet import CabinetApiError, UzumCabinetClient
from uzum_reviews import ReviewFetchCoalescer, review_menu_summary_text


class LogisticsWindowTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.path = Path(self.temporary.name) / "scan.db"
        self.calls = []

    def tearDown(self):
        self.temporary.cleanup()

    def connect(self):
        return sqlite3.connect(self.path)

    async def request(self, page, size):
        self.calls.append(page)
        return {"content": [{"id": page * size + n + 1} for n in range(size)]}

    async def scan(self, **overrides):
        kwargs = dict(watch_key="shop-token-ru", kind="supply", request_page=self.request,
                      extract_rows=lambda data: data["content"], identity=lambda row: row.get("id"),
                      max_pages=5, page_size=20)
        kwargs.update(overrides)
        return await scan_reminder_window(self.connect, **kwargs)

    async def test_full_first_window_is_useful_but_does_not_claim_complete_snapshot(self):
        window = await self.scan()
        self.assertEqual(len(window.rows), 100)
        self.assertEqual(window.pages, (0, 1, 2, 3, 4))
        self.assertEqual(window.next_page, 5)
        self.assertFalse(hasattr(window, "complete"))

    async def test_cursor_survives_reopen_and_head_is_revisited(self):
        first = await self.scan()
        commit_reminder_window(self.connect, first)
        second = await self.scan()
        self.assertEqual(second.pages, (0, 5, 6, 7, 8))
        self.assertEqual(second.next_page, 9)

    async def test_failed_enqueue_does_not_advance_cursor(self):
        first = await self.scan()  # No commit: caller failed before durable enqueue.
        retry = await self.scan()
        self.assertEqual(first.pages, retry.pages)

    async def test_failed_api_does_not_advance_cursor(self):
        first = await self.scan()
        commit_reminder_window(self.connect, first)

        async def failing(page, size):
            if page > 0:
                raise TimeoutError()
            return await self.request(page, size)

        with self.assertRaises(TimeoutError):
            await self.scan(request_page=failing)
        self.assertEqual((await self.scan()).pages, (0, 5, 6, 7, 8))

    async def test_terminal_metadata_stops_exactly_full_page(self):
        async def last(page, size):
            result = await self.request(page, size)
            result["last"] = True
            return result

        window = await self.scan(request_page=last)
        self.assertEqual(window.pages, (0,))
        self.assertEqual(len(window.rows), 20)
        self.assertEqual(window.next_page, 1)

    async def test_end_of_archive_resets_cursor(self):
        commit_reminder_window(self.connect, await self.scan())

        async def tail(page, size):
            return {"content": []} if page >= 6 else await self.request(page, size)

        window = await self.scan(request_page=tail)
        self.assertEqual(window.pages, (0, 5, 6))
        self.assertEqual(window.next_page, 1)

    async def test_repeated_page_is_not_accepted(self):
        async def stalled(page, size):
            return await self.request(0, size)

        with self.assertRaises(DataValidationError):
            await self.scan(request_page=stalled)

    async def test_conflicting_or_unidentified_document_is_not_notified(self):
        async def payload(page, size):
            return {"content": [{"id": 1, "status": "CREATED"},
                                {"id": 1, "status": "ACCEPTED"}, {}, {"id": 2}]}

        window = await self.scan(request_page=payload)
        self.assertEqual(window.rows, [{"id": 2}])

    async def test_language_and_document_kind_cursors_are_isolated(self):
        commit_reminder_window(self.connect, await self.scan())
        for overrides in ({"watch_key": "shop-token-uz"}, {"kind": "return"}):
            self.assertEqual((await self.scan(**overrides)).pages, (0, 1, 2, 3, 4))

    async def test_acceptance_never_initializes_from_invalid_documents(self):
        async def invalid(page, size):
            return {"content": [{"id": 1, "status": "CREATED"}, {"id": 1, "status": "ACCEPTED"}]}

        with self.assertRaises(DataValidationError):
            await self.scan(kind="acceptance", request_page=invalid)

    async def test_contradictory_end_is_not_trusted(self):
        async def contradictory(page, size):
            return {"content": [{"id": 1}], "last": True, "totalPages": 100}

        with self.assertRaises(DataValidationError):
            await self.scan(request_page=contradictory)


class LogisticsRuntimeTests(unittest.IsolatedAsyncioTestCase):
    """Execute the actual entrypoint functions in an isolated fake runtime.

    No import of main's live config/bootstrap, real user DB, or HTTP clients.
    """
    @classmethod
    def setUpClass(cls):
        source = (Path(__file__).resolve().parents[1] / "main.py").read_text()
        wanted = {"_load_fbo_invoices", "check_logistics_reminders_once", "check_fbo_acceptance_once"}
        tree = ast.Module(body=[node for node in ast.parse(source).body
                               if isinstance(node, ast.AsyncFunctionDef) and node.name in wanted], type_ignores=[])
        cls.code = compile(tree, "main.py", "exec", flags=__future__.annotations.compiler_flag)

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.path = Path(self.temporary.name) / "runtime.db"
        self.now = datetime(2026, 9, 5, tzinfo=timezone.utc)
        self.group = {"shop_id": 77, "telegram_ids": [501], "uzum_token_encrypted": "fake"}
        self.events = {}
        self.scope = dict(
            asyncio=asyncio, hashlib=hashlib, json=json, logging=logging, time=time,
            PaginationEvidence=PaginationEvidence, DataValidationError=DataValidationError,
            db=SimpleNamespace(connect=self.connect), cipher=SimpleNamespace(decrypt=lambda _: "fake"),
            _utc_now=lambda: self.now, connected_watch_groups=lambda *a: [self.group],
            _watcher_access_is_paused=lambda *a: False, _watcher_access_resume=lambda *a: None,
            _watch_group_key=lambda g: "test-scope", _uzum_client_for_group=lambda *a: object(),
            _handle_watcher_api_failure=AsyncMock(side_effect=AssertionError("unexpected watcher failure")),
            _extract_list_any=lambda data: data["content"], _invoice_id=lambda row: row["id"],
            _invoice_number=lambda row: str(row["id"]), _invoice_status=lambda row: row["status"],
            _return_id=lambda row: row["id"], get_user_language=lambda _: "ru",
            _deliver_pending_notifications=AsyncMock(), _enqueue_notification=self.enqueue,
        )
        exec(self.code, self.scope)

    def tearDown(self):
        self.temporary.cleanup()

    def connect(self):
        return sqlite3.connect(self.path)

    def enqueue(self, event_type, user_id, shop_id, key, payload):
        identity = (event_type, user_id, shop_id, key)
        self.events.setdefault(identity, payload)
        return True

    async def test_large_reminder_archive_delivers_without_duplicates(self):
        calls = []

        async def request(client, shop, *, page, size):
            calls.append(page)
            return {"content": [{"id": page * size + n + 1, "status": "CREATED"} for n in range(size)]}

        self.scope.update(
            _request_fbo_invoices=request, LOGISTICS_REMINDER_INVOICE_PAGES=5,
            LOGISTICS_REMINDER_RETURN_PAGES=5,
            product_setting_enabled=lambda user, field: field == "notify_supply_reminders",
            _logistics_is_terminal=lambda status: status == "ACCEPTED",
            _invoice_slot=lambda row: (self.now + timedelta(hours=2), None),
            supply_reminder_bucket=lambda *a: "2h", build_supply_reminder_message=lambda *a, **k: "reminder",
        )
        await self.scope["check_logistics_reminders_once"]()
        self.assertEqual(len(self.events), 100)
        await self.scope["check_logistics_reminders_once"]()
        self.assertEqual(calls, [0, 1, 2, 3, 4, 0, 5, 6, 7, 8])
        self.assertEqual(len(self.events), 180)  # Revisited head has the same durable keys.

    async def test_complete_loader_still_rejects_truncation(self):
        async def request(client, shop, *, page, size):
            return {"content": [{"id": page * size + n + 1} for n in range(size)]}

        self.scope["_request_fbo_invoices"] = request
        with self.assertRaises(IncompleteDataError):
            await self.scope["_load_fbo_invoices"](object(), 77, max_pages=5)
        rows, _ = await self.scope["_load_fbo_invoices"](object(), 77, max_pages=5, allow_partial=True)
        self.assertEqual(len(rows), 100)

    async def test_complete_loader_honors_explicit_end_without_extra_request(self):
        request = AsyncMock(return_value={"content": [{"id": n} for n in range(20)], "last": True})
        self.scope["_request_fbo_invoices"] = request
        rows, _ = await self.scope["_load_fbo_invoices"](object(), 77, max_pages=5)
        self.assertEqual(len(rows), 20)
        self.assertEqual(request.await_count, 1)

    async def test_acceptance_baseline_waits_for_archive_end_then_fast_checks_work(self):
        initialized = set()
        states = {}
        calls = []

        async def request(client, shop, *, page, size):
            calls.append(page)
            return {"content": [{"id": page * size + n + 1, "status": "ACCEPTED"} for n in range(size)],
                    "last": page == 2, "totalPages": 3}

        def save(user, shop, key, **kwargs):
            previous = states.get(key, {})
            states[key] = {"notified_at": "baseline" if kwargs.get("baseline_notified") else previous.get("notified_at")}

        self.scope.update(
            _request_fbo_invoices=request, operational_watcher_initialized=lambda *a: 501 in initialized,
            mark_operational_watcher_initialized=lambda *a: initialized.add(501),
            _fbo_full_scan_at_by_group={}, FBO_ACCEPTANCE_FULL_SCAN_INTERVAL_SECONDS=3600,
            FBO_ACCEPTANCE_INVOICE_PAGES=2, FBO_ACCEPTANCE_FAST_PAGES=1,
            list_due_fbo_acceptance_totals=lambda *a: [], _fbo_invoice_watch_key=lambda row: str(row["id"]),
            _fbo_invoice_quantities=lambda row: (1, 1, 0, 0),
            fbo_invoice_acceptance_is_terminal=lambda row: True,
            save_fbo_acceptance_watch_state=save, get_fbo_acceptance_watch_state=lambda user, shop, key: states.get(key),
        )
        await self.scope["check_fbo_acceptance_once"]()
        self.assertEqual(len(states), 40)
        self.assertEqual(initialized, set())
        await self.scope["check_fbo_acceptance_once"]()
        self.assertEqual(len(states), 60)
        self.assertEqual(initialized, {501})
        await self.scope["check_fbo_acceptance_once"]()
        self.assertEqual(calls, [0, 1, 0, 2, 0])
        self.assertEqual(self.events, {})  # Historical accepted invoices do not spam clients.


class ReviewMenuTests(unittest.IsolatedAsyncioTestCase):
    async def test_cached_menu_does_not_wait_and_coalesces_clicks(self):
        refresh = ReviewMenuRefresh(wait_seconds=.01)
        release = asyncio.Event()
        calls = []

        async def load():
            calls.append(1)
            await release.wait()
            return [{"id": 1}], None

        for _ in range(10):
            result = await asyncio.wait_for(refresh.load((1, 2, "ru"), load, cached=True, force=False), .05)
            self.assertEqual(result, ([], "review_refresh_pending"))
        self.assertEqual(len(refresh.tasks), 1)
        release.set()
        await asyncio.gather(*list(refresh.tasks.values()))
        self.assertEqual(len(calls), 1)
        self.assertEqual(refresh.tasks, {})

    async def test_force_wait_is_bounded_but_shared_refresh_keeps_running(self):
        refresh = ReviewMenuRefresh(wait_seconds=.01)
        release = asyncio.Event()

        async def load():
            await release.wait()
            return [{"id": 3}], None

        result = await refresh.load((1, 2), load, cached=True, force=True)
        self.assertEqual(result[1], "review_refresh_pending")
        task = next(iter(refresh.tasks.values()))
        self.assertFalse(task.cancelled())
        release.set()
        self.assertEqual(await task, ([{"id": 3}], None))

    async def test_background_refresh_has_hard_timeout_and_shutdown(self):
        refresh = ReviewMenuRefresh(wait_seconds=.1, timeout_seconds=.01)
        blocked = asyncio.Event()

        async def load():
            await blocked.wait()
            return [], None

        result = await refresh.load((1, 2), load, cached=False, force=False)
        self.assertEqual(result, ([], "review_refresh_timeout"))
        await refresh.load((1, 3), load, cached=True, force=False)
        await refresh.close()
        self.assertEqual(refresh.tasks, {})

    async def test_inflight_bound_and_shop_isolation(self):
        refresh = ReviewMenuRefresh(max_inflight=1)
        blocked = asyncio.Event()

        async def load():
            await blocked.wait()
            return [], None

        await refresh.load((1, 2), load, cached=True, force=False)
        result = await refresh.load((1, 3), load, cached=True, force=False)
        self.assertEqual(result, ([], "review_refresh_busy"))
        await refresh.close()

    async def test_ui_requests_only_one_page_and_never_calls_pending_empty(self):
        refresh = ReviewMenuRefresh(wait_seconds=.01)
        blocked = asyncio.Event()
        calls = []

        async def load(*args, **kwargs):
            calls.append(kwargs)
            await blocked.wait()
            return [], None

        runtime = {
            "get_user_language": lambda _: "ru",
            "_review_records_for_shop": lambda *a, **k: [],
            "_cabinet_review_scope_initialized": lambda *a: False,
            "_load_and_store_reviews": load,
            "_review_queue_records": lambda *a: [],
            "_reviews_menu_markup": lambda *a: "refresh-button",
        }
        target = Mock(edit_text=AsyncMock())
        await render_reviews_menu(runtime, refresh, target, 1, 2, edit=True)
        self.assertEqual(calls[0]["max_pages"], 1)
        text = target.edit_text.call_args.args[0]
        self.assertIn("Ожидаю ответ Uzum", text)
        self.assertNotIn("не найдены", text)
        await refresh.close()

    async def test_cached_inbox_keeps_refresh_status_visible(self):
        refresh = ReviewMenuRefresh(wait_seconds=.01)
        blocked = asyncio.Event()

        async def load(*args, **kwargs):
            await blocked.wait()
            return [], None

        records = [{"id": 1}]
        answer = AsyncMock()
        answer.return_value = Mock(edit_text=AsyncMock())
        queue = AsyncMock()
        runtime = {
            "get_user_language": lambda _: "ru",
            "_review_records_for_shop": lambda *a, **k: records,
            "_cabinet_review_scope_initialized": lambda *a: True,
            "_load_and_store_reviews": load,
            "_review_queue_records": lambda rows, name: rows if name == "pending" else [],
            "_review_reply_preferences": lambda *a: {},
            "_reviews_menu_markup": lambda *a: "refresh-button",
            "answer_message": answer,
            "_render_review_queue": queue,
        }
        await render_reviews_menu(runtime, refresh, Mock(), 1, 2)
        self.assertIn("обновление выполняется в фоне", answer.call_args.args[1])
        self.assertEqual(answer.call_args.kwargs["reply_markup"], "refresh-button")
        queue.assert_not_awaited()
        await refresh.close()

    async def test_simultaneous_forced_fetches_share_one_request(self):
        fetcher = ReviewFetchCoalescer()
        calls = []

        async def load():
            calls.append(1)
            await asyncio.sleep(.01)
            return [], "/reviews", None, "42"

        await asyncio.gather(*[fetcher.load((1,), load, force_refresh=True) for _ in range(10)])
        self.assertEqual(len(calls), 1)
        await fetcher.load((1,), load, force_refresh=True)
        self.assertEqual(len(calls), 2)

    def test_summary_does_not_claim_archive_exhausted_or_zero(self):
        for lang in ("ru", "uz"):
            text = review_menu_summary_text(lang=lang, shop_id=2, pending_count=0,
                                           critical_count=0, answered_count=36, auto_enabled=False,
                                           partial_window=True)
            self.assertNotIn("закончились", text)
            self.assertNotIn("tugadi", text)
            self.assertIn("36", text)


class CabinetFinalCooldownTests(unittest.IsolatedAsyncioTestCase):
    async def test_first_429_cools_down_and_respects_long_retry_after(self):
        scheduler = Mock(wait=AsyncMock(), token_key=lambda _: "safe-key")
        client = UzumCabinetClient("access", "refresh")
        transport = AsyncMock(side_effect=CabinetApiError(429, "limited", retryable=True, retry_after=180))
        with patch.object(uzum_cabinet, "_CABINET_API_SCHEDULER", scheduler), \
                patch.object(client, "_request_async", transport):
            with self.assertRaises(CabinetApiError):
                await client.request("GET", "/seller/test")
        self.assertEqual(transport.await_count, 1)
        self.assertEqual(scheduler.cooldown.call_count, 1)
        self.assertGreaterEqual(scheduler.cooldown.call_args.args[1], 180)

    async def test_429_write_is_not_retried_but_cools_down_next_request(self):
        scheduler = Mock(wait=AsyncMock(), token_key=lambda _: "safe-key")
        client = UzumCabinetClient("access", "refresh")
        transport = AsyncMock(side_effect=CabinetApiError(429, "limited", retryable=True))
        with patch.object(uzum_cabinet, "_CABINET_API_SCHEDULER", scheduler), \
                patch.object(client, "_request_async", transport):
            with self.assertRaises(CabinetApiError):
                await client.request("POST", "/seller/product-reviews/reply", {"reply": "test"})
        self.assertEqual(transport.await_count, 1)
        self.assertEqual(scheduler.cooldown.call_count, 1)
