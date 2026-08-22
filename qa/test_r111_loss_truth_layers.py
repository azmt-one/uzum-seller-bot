from __future__ import annotations

import unittest
from unittest.mock import patch

import loss_history


class ManagerClient:
    history_source_kind = "manager_cabinet"


class R111LossTruthLayerTests(unittest.IsolatedAsyncioTestCase):
    async def test_movement_candidates_are_preserved_before_official_overlay(self) -> None:
        merged: dict[str, dict[str, object]] = {}
        status: dict[str, object] = {}

        async def movement(
            client,
            shop_id,
            products,
            scan_status,
            target,
            row_key,
            **kwargs,
        ):
            del client, shop_id, products, row_key, kwargs
            target["sku:GAP"] = {
                "sku_id": "GAP",
                "missing": 7,
                "confirmed_loss": False,
            }
            scan_status.update(
                {
                    "history_attempted": True,
                    "history_available": True,
                    "history_authoritative": False,
                    "history_partial_verified": True,
                    "history_candidate_rows": 1,
                    "history_candidate_units": 7,
                    "history_error": "flow_sources_incomplete",
                }
            )
            return ["HISTORY_INCOMPLETE"]

        async def official(
            cabinet,
            shop_id,
            *,
            scan_status,
            merged,
            row_key,
        ):
            del cabinet, shop_id, row_key
            merged["sku:GAP"]["missing"] = 0
            merged["sku:GAP"]["confirmed_loss"] = False
            merged["sku:OFFICIAL"] = {
                "sku_id": "OFFICIAL",
                "missing": 2,
                "confirmed_loss": True,
            }
            scan_status.update(
                {
                    "history_left_out_rows": 1,
                    "history_left_out_units": 2,
                    "history_authoritative": True,
                    "history_candidate_rows": 1,
                    "history_candidate_units": 2,
                }
            )
            return True, {
                "positive_rows": 1,
                "positive_units": 2,
                "positive_authoritative": True,
            }

        with (
            patch.object(
                loss_history,
                "_merge_historical_fbo_movement_report",
                new=movement,
            ),
            patch.object(
                loss_history._r110_official_left_out,
                "try_merge_official_left_out",
                new=official,
            ),
        ):
            remaining = await loss_history.merge_historical_fbo_report(
                ManagerClient(),
                41000,
                [],
                status,
                merged,
                lambda row: f"sku:{row.get('sku_id')}",
                successful_filters=1,
                total_filters=1,
                unavailable_filters=[],
                cabinet_client=None,
            )

        self.assertEqual(remaining, [])
        self.assertEqual(status["history_truth_layers_version"], 111)
        self.assertEqual(status["history_movement_candidate_rows"], 1)
        self.assertEqual(status["history_movement_candidate_units"], 7)
        self.assertEqual(status["history_left_out_rows"], 1)
        self.assertEqual(status["history_left_out_units"], 2)
        self.assertEqual(status["history_truth_result_layer"], "official_confirmed")
        self.assertFalse(merged["sku:GAP"]["confirmed_loss"])
        self.assertTrue(merged["sku:OFFICIAL"]["confirmed_loss"])

    async def test_no_official_rows_keeps_gap_diagnostic_and_incomplete_filter(self) -> None:
        status: dict[str, object] = {}

        async def movement(*args, **kwargs):
            scan_status = args[3]
            scan_status.update(
                {
                    "history_attempted": True,
                    "history_available": True,
                    "history_authoritative": False,
                    "history_partial_verified": True,
                    "history_candidate_rows": 2,
                    "history_candidate_units": 9,
                    "history_error": "flow_sources_incomplete",
                }
            )
            return ["HISTORY_INCOMPLETE"]

        async def no_official(*args, **kwargs):
            return False, {"positive_rows": 0, "positive_units": 0}

        with (
            patch.object(
                loss_history,
                "_merge_historical_fbo_movement_report",
                new=movement,
            ),
            patch.object(
                loss_history._r110_official_left_out,
                "try_merge_official_left_out",
                new=no_official,
            ),
        ):
            remaining = await loss_history.merge_historical_fbo_report(
                ManagerClient(),
                41000,
                [],
                status,
                {},
                lambda row: "row",
                successful_filters=1,
                total_filters=1,
                unavailable_filters=[],
            )

        self.assertEqual(remaining, ["HISTORY_INCOMPLETE"])
        self.assertEqual(status["history_truth_result_layer"], "movement_gap")
        self.assertEqual(status["history_movement_candidate_units"], 9)


if __name__ == "__main__":
    unittest.main()
