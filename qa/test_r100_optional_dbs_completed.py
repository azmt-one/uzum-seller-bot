from __future__ import annotations

import asyncio
import unittest
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from loss_history import r75_flow_reconciliation as r75
from loss_history import r100_optional_dbs_completed as r100


class _Http400(RuntimeError):
    status = 400


class R100OptionalDbsCompletedTests(unittest.TestCase):
    def setUp(self) -> None:
        r100._DBS_UNAVAILABLE_SHOPS.clear()

    def tearDown(self) -> None:
        r100._DBS_UNAVAILABLE_SHOPS.clear()

    def test_dbs_completed_http_400_becomes_partial_scope(self) -> None:
        failing = AsyncMock(side_effect=_Http400("bad request"))
        with patch.object(
            r100,
            "_ORIGINAL_LOAD_MANAGER_FBS_SCOPE",
            new=failing,
        ):
            rows, truncated, pages, mode = asyncio.run(
                r100.load_manager_fbs_scope(
                    SimpleNamespace(),
                    SimpleNamespace(),
                    41000,
                    scheme="DBS",
                    status="COMPLETED",
                )
            )

        self.assertEqual(rows, [])
        self.assertFalse(truncated)
        self.assertEqual(pages, 0)
        self.assertEqual(mode, r100.DBS_UNAVAILABLE_MODE)
        self.assertIn(41000, r100._DBS_UNAVAILABLE_SHOPS)

    def test_fbs_completed_http_400_still_fails_closed(self) -> None:
        failing = AsyncMock(side_effect=_Http400("bad request"))
        with patch.object(
            r100,
            "_ORIGINAL_LOAD_MANAGER_FBS_SCOPE",
            new=failing,
        ):
            with self.assertRaises(_Http400):
                asyncio.run(
                    r100.load_manager_fbs_scope(
                        SimpleNamespace(),
                        SimpleNamespace(),
                        41000,
                        scheme="FBS",
                        status="COMPLETED",
                    )
                )

    def test_dbs_400_marks_snapshot_incomplete_and_evicts_cache(self) -> None:
        snapshot = r75.AuxiliarySnapshot(
            returns=(),
            fbs_orders=({"id": "1", "scheme": "FBS", "status": "COMPLETED"},),
            finance_orders=(),
            complete=True,
            status={},
        )

        async def fake_r98(*_args: object, **_kwargs: object):
            r100._DBS_UNAVAILABLE_SHOPS.add(41000)
            return snapshot, False

        cache_key = ("manager", 41000, "ru")
        r75._AUX_CACHE[cache_key] = (0.0, snapshot)
        with (
            patch.object(
                r100,
                "_R98_LOAD_MANAGER_AUXILIARY_SNAPSHOT",
                new=fake_r98,
            ),
            patch.object(r75, "_cache_key", return_value=cache_key),
            patch.object(r75, "_cache_put") as cache_put,
        ):
            upgraded, cache_hit = asyncio.run(
                r100.load_manager_auxiliary_snapshot(
                    r75,
                    SimpleNamespace(),
                    SimpleNamespace(language="ru"),
                    41000,
                )
            )

        self.assertFalse(cache_hit)
        self.assertFalse(upgraded.complete)
        self.assertTrue(upgraded.status["history_r100_dbs_completed_unavailable"])
        self.assertTrue(upgraded.status["history_r100_partial_fbo_allowed"])
        self.assertFalse(upgraded.status["history_r100_exact_zero_allowed"])
        self.assertTrue(upgraded.status["history_aux_truncated"])
        self.assertEqual(
            upgraded.status["history_fbs_source_mode"],
            r100.DBS_UNAVAILABLE_MODE,
        )
        cache_put.assert_not_called()
        self.assertNotIn(cache_key, r75._AUX_CACHE)

    def test_successful_snapshot_keeps_exact_authority_and_cache(self) -> None:
        snapshot = r75.AuxiliarySnapshot(
            returns=(),
            fbs_orders=(),
            finance_orders=(),
            complete=True,
            status={},
        )

        async def fake_r98(*_args: object, **_kwargs: object):
            return snapshot, True

        cache_key = ("manager", 41000, "ru")
        with (
            patch.object(
                r100,
                "_R98_LOAD_MANAGER_AUXILIARY_SNAPSHOT",
                new=fake_r98,
            ),
            patch.object(r75, "_cache_key", return_value=cache_key),
            patch.object(r75, "_cache_put") as cache_put,
        ):
            upgraded, cache_hit = asyncio.run(
                r100.load_manager_auxiliary_snapshot(
                    r75,
                    SimpleNamespace(),
                    SimpleNamespace(language="ru"),
                    41000,
                )
            )

        self.assertTrue(cache_hit)
        self.assertTrue(upgraded.complete)
        self.assertFalse(upgraded.status["history_r100_dbs_completed_unavailable"])
        self.assertFalse(upgraded.status["history_r100_partial_fbo_allowed"])
        self.assertTrue(upgraded.status["history_r100_exact_zero_allowed"])
        cache_put.assert_called_once_with(cache_key, upgraded)


if __name__ == "__main__":
    unittest.main()
