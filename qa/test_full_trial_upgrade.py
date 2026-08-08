from __future__ import annotations

import ast
import inspect
import unittest
from pathlib import Path

import trial_upgrade

ROOT = Path(__file__).resolve().parents[1]
SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")
TREE = ast.parse(SOURCE)


def function_source(name: str) -> str:
    nodes = [
        node
        for node in TREE.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name
    ]
    if not nodes:
        raise AssertionError(f"missing function: {name}")
    return ast.get_source_segment(SOURCE, nodes[-1]) or ""


class FullTrialUpgradeTests(unittest.TestCase):
    def test_active_trial_has_full_feature_entitlement(self) -> None:
        source = function_source("feature_access_allowed")
        self.assertIn('{"admin", "paid", "trial"}', source)
        self.assertNotIn("TRIAL_ALLOWED_FEATURES", source)

    def test_active_trial_does_not_use_any_restricted_trial_menu(self) -> None:
        runtime_trial_menu_refs: list[tuple[str, str]] = []
        for node in TREE.body:
            if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                continue
            for child in ast.walk(node):
                if (
                    isinstance(child, ast.Name)
                    and isinstance(child.ctx, ast.Load)
                    and child.id.startswith("TRIAL_")
                    and "MENU" in child.id
                ):
                    runtime_trial_menu_refs.append((node.name, child.id))
        self.assertEqual(runtime_trial_menu_refs, [])

    def test_legacy_trial_reset_is_durable_paid_safe_and_three_days(self) -> None:
        source = inspect.getsource(trial_upgrade.apply_full_trial_reset_once)
        self.assertEqual(
            trial_upgrade.MIGRATION_KEY,
            "full_trial_reset_2026_08_08",
        )
        self.assertEqual(trial_upgrade.TRIAL_RESET_DAYS, 3)
        self.assertIn(
            "CREATE TABLE IF NOT EXISTS trial_upgrade_migrations",
            source,
        )
        self.assertIn("paid_until > now", source)
        self.assertIn("is_admin(telegram_id)", source)
        self.assertIn("day_before_notice_sent_at = NULL", source)
        self.assertIn("expired_notice_sent_at = NULL", source)
        self.assertIn("required_tables", source)

    def test_trial_reset_is_called_on_startup(self) -> None:
        source = function_source("main")
        self.assertIn("apply_full_trial_reset_once(", source)
        self.assertIn(
            "db, _utc_now, _dt_to_db, _dt_from_db, is_admin",
            source,
        )


if __name__ == "__main__":
    unittest.main()
