from __future__ import annotations

import os
import tempfile
import unittest

from app.loss_observation_store import (
    LossObservationStore,
    MissingObservation,
)


class LossObservationStoreTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.temp.name, "loss.db")
        self.store = LossObservationStore(self.path)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def observation(self, quantity: int, *, source: str = "manager_cabinet") -> MissingObservation:
        return MissingObservation(
            sku_key="5760608",
            quantity=quantity,
            source=source,
            product_id="1001",
            sku_id="5760608",
            barcode="478000000001",
            product_title="Test product",
            sku_title="Test SKU",
        )

    def test_repeated_positive_snapshot_does_not_double_count(self) -> None:
        first = self.store.record_scan(
            41000,
            [self.observation(10)],
            observed_at="2026-08-21T10:00:00+00:00",
        )
        second = self.store.record_scan(
            41000,
            [self.observation(10)],
            observed_at="2026-08-21T10:30:00+00:00",
        )

        self.assertEqual(first["opened"], 1)
        self.assertEqual(second["unchanged"], 1)
        episodes = self.store.list_episodes(41000)
        self.assertEqual(len(episodes), 1)
        self.assertEqual(episodes[0]["max_missing"], 10)
        self.assertEqual(episodes[0]["latest_missing"], 10)
        self.assertIsNone(episodes[0]["closed_at"])

    def test_zero_closes_episode_without_erasing_historical_maximum(self) -> None:
        self.store.record_scan(
            41000,
            [self.observation(10)],
            observed_at="2026-08-21T10:00:00+00:00",
        )
        result = self.store.record_scan(
            41000,
            [self.observation(0)],
            observed_at="2026-08-21T11:00:00+00:00",
        )

        self.assertEqual(result["closed"], 1)
        episodes = self.store.list_episodes(41000)
        self.assertEqual(len(episodes), 1)
        self.assertEqual(episodes[0]["max_missing"], 10)
        self.assertEqual(episodes[0]["latest_missing"], 0)
        self.assertEqual(
            episodes[0]["close_reason"],
            "official_quantityMissing_zero",
        )
        self.assertIsNotNone(episodes[0]["closed_at"])

    def test_new_positive_after_zero_opens_new_episode(self) -> None:
        self.store.record_scan(41000, [self.observation(10)], observed_at="2026-08-21T10:00:00+00:00")
        self.store.record_scan(41000, [self.observation(0)], observed_at="2026-08-21T11:00:00+00:00")
        result = self.store.record_scan(41000, [self.observation(3)], observed_at="2026-08-22T10:00:00+00:00")

        self.assertEqual(result["opened"], 1)
        episodes = self.store.list_episodes(41000)
        self.assertEqual(len(episodes), 2)
        self.assertEqual([row["max_missing"] for row in episodes], [10, 3])
        self.assertIsNotNone(episodes[0]["closed_at"])
        self.assertIsNone(episodes[1]["closed_at"])

    def test_untrusted_calculated_source_is_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "untrusted"):
            self.store.record_scan(
                41000,
                [self.observation(7, source="calculated_fbo_balance")],
            )
        self.assertEqual(self.store.list_episodes(41000), [])

    def test_conflicting_duplicate_observations_are_not_persisted(self) -> None:
        result = self.store.record_scan(
            41000,
            [self.observation(10), self.observation(8)],
        )
        self.assertEqual(result["conflicts"], 1)
        self.assertEqual(result["observations"], 0)
        self.assertEqual(self.store.list_episodes(41000), [])

    def test_coverage_starts_at_first_trusted_observation(self) -> None:
        self.store.record_scan(
            41000,
            [self.observation(0)],
            observed_at="2026-08-21T12:00:00+00:00",
        )
        coverage = self.store.coverage(41000)
        self.assertIsNotNone(coverage)
        assert coverage is not None
        self.assertEqual(coverage["first_observed_at"], "2026-08-21T12:00:00+00:00")
        self.assertEqual(coverage["last_observed_at"], "2026-08-21T12:00:00+00:00")
        self.assertEqual(coverage["source_field"], "quantityMissing")


if __name__ == "__main__":
    unittest.main()
