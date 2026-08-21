from __future__ import annotations

import os
import tempfile
import unittest
from unittest.mock import AsyncMock, patch

import admin_loss_diagnostics as diagnostics
from app.loss_observation_store import LossObservationStore


class R100AdminObservationCaptureTests(unittest.IsolatedAsyncioTestCase):
    async def test_direct_missing_is_persisted_before_history_failure(self) -> None:
        product = {
            "productId": 1001,
            "title": "Product",
            "skuList": [
                {
                    "skuId": 5760608,
                    "barcode": "478000000001",
                    "skuTitle": "SKU",
                    "quantityMissing": 10,
                }
            ],
        }
        status: dict[str, object] = {}

        with tempfile.TemporaryDirectory() as folder:
            db_path = os.path.join(folder, "bot.db")
            with patch.dict(os.environ, {"DB_PATH": db_path}, clear=False):
                with patch.object(
                    diagnostics,
                    "_ORIGINAL_MANAGER_HISTORY_MERGE",
                    new=AsyncMock(side_effect=RuntimeError("history failed")),
                ):
                    with self.assertRaisesRegex(RuntimeError, "history failed"):
                        await diagnostics._merge_manager_history_with_observation(
                            object(),
                            41000,
                            [product],
                            status,
                            {},
                            lambda row: str(row),
                            successful_filters=1,
                            total_filters=2,
                            unavailable_filters=[],
                            cabinet_client=None,
                        )

                episodes = LossObservationStore(db_path).list_episodes(41000)

        self.assertTrue(status["history_r100_observation_attempted"])
        self.assertTrue(status["history_r100_observation_ok"])
        self.assertEqual(status["history_r100_observations"], 1)
        self.assertEqual(status["history_r100_opened"], 1)
        self.assertEqual(len(episodes), 1)
        self.assertEqual(episodes[0]["sku_key"], "5760608")
        self.assertEqual(episodes[0]["max_missing"], 10)
        self.assertEqual(episodes[0]["source"], "manager_cabinet")

    async def test_calculated_gap_without_quantity_missing_is_not_persisted(self) -> None:
        product = {
            "productId": 1001,
            "title": "Product",
            "skuList": [
                {
                    "skuId": 5760608,
                    "quantityCreated": 10,
                    "quantityActive": 9,
                    "quantitySold": 0,
                }
            ],
        }
        status: dict[str, object] = {}

        with tempfile.TemporaryDirectory() as folder:
            db_path = os.path.join(folder, "bot.db")
            with patch.dict(os.environ, {"DB_PATH": db_path}, clear=False):
                with patch.object(
                    diagnostics,
                    "_ORIGINAL_MANAGER_HISTORY_MERGE",
                    new=AsyncMock(return_value=[]),
                ):
                    await diagnostics._merge_manager_history_with_observation(
                        object(),
                        41000,
                        [product],
                        status,
                        {},
                        lambda row: str(row),
                        successful_filters=1,
                        total_filters=2,
                        unavailable_filters=[],
                        cabinet_client=None,
                    )
                episodes = LossObservationStore(db_path).list_episodes(41000)

        self.assertTrue(status["history_r100_observation_ok"])
        self.assertEqual(status["history_r100_observations"], 0)
        self.assertEqual(episodes, [])


if __name__ == "__main__":
    unittest.main()
