from __future__ import annotations

import ast
import inspect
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
    assert nodes, f"missing function: {name}"
    return ast.get_source_segment(SOURCE, nodes[-1]) or ""


def test_active_trial_has_full_feature_entitlement() -> None:
    source = function_source("feature_access_allowed")
    assert '{"admin", "paid", "trial"}' in source
    assert "TRIAL_ALLOWED_FEATURES" not in source


def test_active_trial_does_not_use_any_restricted_trial_menu() -> None:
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
    assert runtime_trial_menu_refs == []


def test_legacy_trial_reset_is_durable_paid_safe_and_three_days() -> None:
    source = inspect.getsource(trial_upgrade.apply_full_trial_reset_once)
    assert trial_upgrade.MIGRATION_KEY == "full_trial_reset_2026_08_08"
    assert trial_upgrade.TRIAL_RESET_DAYS == 3
    assert "CREATE TABLE IF NOT EXISTS trial_upgrade_migrations" in source
    assert "paid_until > now" in source
    assert "is_admin(telegram_id)" in source
    assert "day_before_notice_sent_at = NULL" in source
    assert "expired_notice_sent_at = NULL" in source
    assert "required_tables" in source


def test_trial_reset_is_called_on_startup() -> None:
    source = function_source("main")
    assert "apply_full_trial_reset_once(" in source
    assert "db, _utc_now, _dt_to_db, _dt_from_db, is_admin" in source
