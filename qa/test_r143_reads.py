"""Offline R143 tests with synthetic seller data and disposable SQLite."""

import asyncio
import sqlite3
import tempfile
import threading
import unittest
from contextlib import closing
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from test_connection_verification import main

import seller_reports
from app import verified_reads as reads
from app.data_integrity import CONFIRMED_STATUSES, DataStatus

START = 1700000000000
END = START + 86400000


def line(n):
    return {
        "shopId": 12,
        "orderId": n,
        "amount": 1,
        "price": 30000,
        "date": START + 12000,
    }


class Reads(unittest.IsolatedAsyncioTestCase):
    async def test_real_finance_overlap(self):
        pages = AsyncMock(
            side_effect=[
                {"items": [line(1), line(2)], "totalElements": 4},
                {"items": [line(2), line(3)], "totalElements": 4},
            ]
        )
        with (
            patch.object(main, "_finance_orders_request_extra", pages),
            self.assertRaises(reads.FinanceCoverageError),
        ):
            await main._load_finance_range_flexible(
                main.UzumClient("fake"), 12, START, END, page_size=2
            )
        self.assertEqual(pages.await_count, 2)

    async def test_concurrent_reports_share_only_while_active(self):
        async def page(*args, **kwargs):
            await asyncio.sleep(0.01)
            return {"items": [line(1)], "totalElements": 1}

        pages = AsyncMock(side_effect=page)
        with patch.object(main, "_finance_orders_request_extra", pages):

            async def fetch():
                return await main._load_finance_range_flexible(
                    main.UzumClient("fake"), 12, START, END
                )

            results = await asyncio.gather(*(fetch() for _ in range(12)))
            self.assertEqual(pages.await_count, 1)
            results[0][0][0]["amount"] = 500
            self.assertEqual(results[1][0][0]["amount"], 1)
            await fetch()
            self.assertEqual(pages.await_count, 2)

    async def test_read_scope(self):
        loader = AsyncMock(return_value=[])
        read = reads.share_finance_read(loader)
        await asyncio.gather(
            *(
                read(
                    main.UzumClient(key, language=lang),
                    shop,
                    START,
                    end,
                    page_size=size,
                )
                for key, lang, shop, end, size in [
                    ("a", "ru", 1, END, 50),
                    ("b", "ru", 1, END, 50),
                    ("a", "uz", 1, END, 50),
                    ("a", "ru", 2, END, 50),
                    ("a", "ru", 1, END + 1, 50),
                    ("a", "ru", 1, END, 100),
                ]
            )
        )
        self.assertEqual(loader.await_count, 6)

    async def test_cancel_one_reader(self):
        gate = asyncio.Event()

        async def load(*a, **kw):
            await gate.wait()
            return ["ok"]

        loader = AsyncMock(side_effect=load)
        read = reads.share_finance_read(loader)
        client = main.UzumClient("synthetic")
        a, b = [asyncio.create_task(read(client, 12, START, END)) for _ in range(2)]
        await asyncio.sleep(0)
        a.cancel()
        with self.assertRaises(asyncio.CancelledError):
            await a
        gate.set()
        self.assertEqual(await asyncio.wait_for(b, 1), ["ok"])
        self.assertEqual(loader.await_count, 1)

    async def test_failed_calls_not_cached(self):
        load = AsyncMock(side_effect=[TimeoutError(), ["new"]])
        read = reads.share_finance_read(load)
        client = main.UzumClient("synthetic")
        with self.assertRaises(TimeoutError):
            await read(client, 1, START, END)
        self.assertEqual(await read(client, 1, START, END), ["new"])

    async def test_user_write_does_not_block_loop(self):
        with (
            tempfile.TemporaryDirectory() as td,
            closing(sqlite3.connect(Path(td) / "test.db")) as db,
        ):
            db.execute("CREATE TABLE visits(id INTEGER)")
            db.execute("BEGIN IMMEDIATE")
            entered = threading.Event()

            def write(_message):
                entered.set()
                with closing(
                    sqlite3.connect(Path(td) / "test.db", timeout=1)
                ) as writer:
                    writer.execute("INSERT INTO visits VALUES(1)")
                    writer.commit()
                return 1

            with (
                patch.object(main, "upsert_from_message", write),
                patch.object(main, "has_active_subscription", return_value=True),
            ):
                task = asyncio.create_task(main.require_premium_subscription(object()))
                try:
                    self.assertTrue(await asyncio.to_thread(entered.wait, 0.7))
                    await asyncio.sleep(0.02)
                    self.assertFalse(task.done())
                finally:
                    db.rollback()
                    await task
                self.assertEqual(
                    db.execute("SELECT COUNT(*) FROM visits").fetchone()[0], 1
                )

    def test_loss_block_does_not_hide_damage(self):
        row = {
            "sku_id": 3,
            "missing": 4,
            "defected": 2,
            "price": 100000,
            "commission": 20,
            "missing_source": "historical_fbo_reconciliation",
            "confirmed_loss": True,
            "claim_eligible": True,
            "reconciliation_complete": True,
        }
        status = {
            "history_r97_registry_exact_ready": False,
            "history_authoritative": True,
            "history_scope_complete": True,
            "missing_data_available": True,
            "sku_rows_scanned": 1,
            "seller_missing_field_rows": 1,
            "seller_defected_field_rows": 1,
            "defected_data_available": True,
        }
        reads.constrain_movement([row], status)
        with patch.object(
            main, "cabinet_loss_access_enabled_for_shop", return_value=False
        ):

            def truth(kind):
                return main._build_loss_truth_snapshot(
                    [row],
                    scan_status=status,
                    kind=kind,
                    shop_id=12,
                    telegram_id=9,
                    unavailable_filters=[],
                )

            self.assertNotIn(truth("loss").status, CONFIRMED_STATUSES)
            self.assertEqual(truth("damage").total("quantity"), 2)
        self.assertEqual(
            seller_reports.prepare_compensation_rows([row], kind="loss")[0], []
        )
        self.assertEqual(
            seller_reports.prepare_compensation_rows([row], kind="damage")[1][
                "quantity"
            ],
            2,
        )

    def test_direct_evidence_preserved(self):
        for source in ("seller_openapi", "manager_cabinet", "official_left_out_report"):
            row = {
                "missing_source": source,
                "confirmed_loss": True,
                "claim_eligible": True,
            }
            original = row.copy()
            reads.constrain_movement([row], {"history_r97_registry_exact_ready": False})
            self.assertEqual(row, original)

    def test_missing_evidence_does_not_prove_zero(self):
        status = {
            "history_zero_authoritative": True,
            "history_r97_registry_exact_ready": False,
        }
        reads.constrain_movement([], status)
        self.assertTrue(reads.movement_blocked(status))
        status.update(sku_rows_scanned=3, seller_missing_field_rows=3)
        self.assertFalse(reads.movement_blocked(status))

    def test_worker_cache_only_for_recent_verified_pair(self):
        valid = SimpleNamespace(status=DataStatus.SUCCESS_WITH_DATA)
        state = {"loss_truth_snapshot": valid, "damage_truth_snapshot": valid}
        self.assertFalse(reads.watcher_needs_scan((0, [1], []), state, 120, 1800))
        self.assertTrue(reads.watcher_needs_scan((0, [1], []), state, 301, 1800))
        state["loss_truth_snapshot"] = SimpleNamespace(status=DataStatus.INCOMPLETE)
        self.assertTrue(reads.watcher_needs_scan((0, [1], []), state, 120, 1800))
