"""Offline R141 regressions. Use synthetic invoices and temporary SQLite only."""

import asyncio
import os
import sqlite3
import tempfile
import threading
import unittest
from contextlib import closing
from datetime import UTC, datetime
from pathlib import Path
from unittest.mock import AsyncMock, patch

from test_connection_verification import main
from test_fbo_booking_flow import _new_request

import loss_history
import seller_reports
from app import healthcheck
from app.logistics_scan import commit_reminder_window, scan_reminder_window
from app.reliability import prune_audit, reject_streak, serialize_loss_reads


class Reliability(unittest.IsolatedAsyncioTestCase):
    def test_commission_once(self):
        for rate in (20, 0.2, 0):
            row = {
                "missing": 2,
                "price": 100000,
                "commission": rate,
                "sku_id": "123",
                "confirmed_loss": True,
                "claim_eligible": True,
                "reconciliation_complete": True,
                "evidence_level": "historical_fbo_reconciliation",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["FBO_FLOW"],
                "accepted": 8,
                "accounted": 6,
                "gap": 2,
                "fbo_sold": 5,
                "current_stock": 1,
                "seller_returns": 0,
                "buyer_returns_in_transit": 0,
                "compensated": 0,
            }
            for _ in range(2):
                loss_history._apply_compensation_pricing({"a": row})
                rows, _ = seller_reports.prepare_compensation_rows([row], kind="loss")
                self.assertEqual(rows[0]["total"], 160000 if rate else 200000)

    def test_negative_evidence(self):
        for source in ("mixed", "manager_cabinet", "seller_openapi"):
            row = {"missing": 2, "missing_source": source}
            self.assertTrue(main._loss_row_is_confirmed_exact(row))
            for flag in ("claim_eligible", "confirmed_loss"):
                denied = {**row, flag: False}
                self.assertFalse(main._loss_row_is_confirmed_exact(denied))
                self.assertFalse(
                    seller_reports.prepare_compensation_rows([denied], kind="loss")[0]
                )

    async def test_one_page(self):
        pages = []

        async def fetch(p, size):
            pages.append(p)
            return {"items": [{"id": p + 1}], "hasNext": p < 2}

        with sqlite3.connect(":memory:") as db:
            for i in range(4):
                window = await scan_reminder_window(
                    lambda: db,
                    watch_key="w",
                    kind="supply",
                    request_page=fetch,
                    extract_rows=lambda r: r["items"],
                    identity=lambda r: r["id"],
                    max_pages=1,
                    page_size=1,
                )
                self.assertEqual(len(pages), i + 1)
                commit_reminder_window(lambda: db, window)
        self.assertEqual(pages, [0, 1, 2, 0])

    async def test_serialized_and_cancel_safe(self):
        gate = asyncio.Event()
        seen = []

        @serialize_loss_reads(lambda client, shop: (client, shop))
        async def load(client, shop, *, telegram_id, force_refresh):
            seen.append((client, shop, telegram_id))
            await gate.wait()

        tasks = [
            asyncio.create_task(load(a, b, telegram_id=c))
            for a, b, c in [(1, 1, 1), (1, 1, 1), (1, 2, 1), (1, 1, 2), (2, 1, 1)]
        ]
        await asyncio.sleep(0)
        self.assertEqual(len(seen), 4)
        tasks[0].cancel()
        with self.assertRaises(asyncio.CancelledError):
            await tasks[0]
        gate.set()
        await asyncio.wait_for(asyncio.gather(*tasks[1:]), 2)
        self.assertEqual(len(seen), 5)

    def test_prune(self):
        with sqlite3.connect(":memory:") as c:
            c.execute(
                "CREATE TABLE cabinet_api_audit(id INTEGER PRIMARY KEY, created_at TEXT)"
            )
            c.executemany(
                "INSERT INTO cabinet_api_audit(created_at) VALUES (?)",
                [("2026-01-01",)] * 600 + [("2026-12-25",)],
            )
            prune_audit(c, "2026-11-01")
            self.assertEqual(
                c.execute("SELECT COUNT(*) FROM cabinet_api_audit").fetchone()[0], 89
            )
            prune_audit(c, "2026-11-01")
            self.assertEqual(
                c.execute("SELECT created_at FROM cabinet_api_audit").fetchall(),
                [("2026-12-25",)],
            )

    async def test_claim_off_loop(self):
        loop_thread = threading.get_ident()

        def claim(limit):
            self.assertNotEqual(threading.get_ident(), loop_thread)
            return []

        with (
            patch.object(main, "FBO_BOOKING_ENABLED", True),
            patch.object(main, "claim_due_fbo_slot_requests", claim),
        ):
            await main.check_fbo_slot_requests_once()

    async def test_repeated_rejections(self):
        main.init_language_tables()
        for code in (400, 404):
            row = _new_request(971000 + code)
            with patch.object(
                main, "_notify_fbo_user", new_callable=AsyncMock
            ) as notify:
                for i in range(3):
                    main.update_fbo_slot_request(row["id"], status="checking")
                    await main._handle_fbo_search_error(
                        main.get_fbo_slot_request(row["id"]),
                        main.CabinetApiError(code, "invalid"),
                    )
                    latest = main.get_fbo_slot_request(row["id"])
                    self.assertEqual(
                        latest["status"], "failed" if i == 2 else "searching"
                    )
                    self.assertEqual(latest["write_attempts"], 0)
                notify.assert_awaited_once()

    def test_streak_isolated(self):
        row = {"status": "checking", "last_error": "search_rejected:400:2"}
        self.assertEqual(reject_streak(row, 404), 1)
        self.assertEqual(reject_streak(row, 429), 0)
        self.assertEqual(reject_streak(dict(row, write_attempts=1), 400), 0)
        self.assertEqual(reject_streak(dict(row, status="booking"), 400), 0)

    async def test_403_probe(self):
        main.init_language_tables()
        row = _new_request(972403)
        main.update_fbo_slot_request(
            row["id"], status="paused", last_error="status=403 code=test"
        )
        client = AsyncMock()
        client.get_shops.return_value = {"shops": [{"id": 5937}]}
        client.get_invoice.return_value = {"id": 972403, "shopId": 5937}
        client.get_time_slots.side_effect = [main.CabinetApiError(403, "denied"), []]
        with (
            patch.object(main, "get_fbo_cabinet_client", return_value=client),
            patch.object(main, "_fbo_seller_access_active", return_value=True),
            patch.object(main, "manager_features_enabled_for_shop", return_value=True),
        ):
            for expected in ("paused", "searching"):
                await main._manager_session_check_once()
                self.assertEqual(
                    main.get_fbo_slot_request(row["id"])["status"], expected
                )
            client.set_time_slot.assert_not_called()
            main.update_fbo_slot_request(row["id"], status="cancelled")

    def test_conditional_health(self):
        with (
            tempfile.TemporaryDirectory() as td,
            patch.dict(os.environ, {}, clear=True),
            patch.object(
                healthcheck,
                "configured_database_path",
                return_value=str(Path(td) / "db"),
            ),
            closing(sqlite3.connect(healthcheck.configured_database_path())) as c,
        ):
            c.executescript(
                "CREATE TABLE schema_migrations(version); CREATE TABLE worker_health(worker_name,state,updated_at);"
            )
            c.executemany(
                "INSERT INTO schema_migrations VALUES (?)",
                [(i,) for i in range(3401, 3407)],
            )
            c.executemany(
                "INSERT INTO worker_health VALUES (?,'healthy',?)",
                [
                    (n, datetime.now(UTC).isoformat())
                    for n in healthcheck.DEFAULT_REQUIRED_WORKERS
                ],
            )
            c.commit()
            self.assertEqual(healthcheck.main(), 0)
            os.environ["FBO_BOOKING_ENABLED"] = "1"
            self.assertEqual(healthcheck.main(), 1)
            os.environ["FBO_BOOKING_ENABLED"] = "0"
            c.executescript(
                "CREATE TABLE fbo_cabinet_session(id); INSERT INTO fbo_cabinet_session VALUES(1);"
            )
            self.assertEqual(healthcheck.main(), 1)
            os.environ["HEALTH_REQUIRED_WORKERS"] = "sales_watch"
            self.assertEqual(healthcheck.main(), 0)

    async def test_parallel_loss_loader(self):
        client = main.UzumClient("synthetic-offline")
        calls = []

        async def products(*args, product_filter, **kwargs):
            calls.append(product_filter)
            await asyncio.sleep(0)
            return [
                {
                    "productId": 551,
                    "title": "QA",
                    "skuList": [
                        {
                            "skuId": 552,
                            "barcode": 1000000000552,
                            "price": 100000,
                            "commission": 10,
                            "quantityMissing": 2,
                            "quantityDefected": 0,
                        }
                    ],
                }
            ]

        with (
            patch.object(main, "load_products", products),
            patch.object(main, "_LOSS_REPORT_CACHE", {}),
            patch.object(main, "_LOSS_REPORT_STATUS", {}),
            patch.object(
                main, "cabinet_loss_access_enabled_for_shop", return_value=False
            ),
            patch.object(
                main, "merge_historical_fbo_report", AsyncMock(return_value=[])
            ) as history,
        ):
            results = await asyncio.gather(
                *(
                    main._load_all_time_loss_rows(
                        client, 141022, telegram_id=141, force_refresh=True
                    )
                    for _ in range(10)
                )
            )
            self.assertEqual(calls, list(main.LOSS_REPORT_FILTERS))
            history.assert_awaited_once()
            results[0][0][0]["missing"] = 99
            self.assertEqual(results[1][0][0]["missing"], 2)
