from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")
TREE = ast.parse(SOURCE)


def function_source(name: str) -> str:
    nodes = [
        node for node in TREE.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name
    ]
    assert nodes, f"missing function: {name}"
    return ast.get_source_segment(SOURCE, nodes[-1]) or ""


def test_active_trial_has_full_feature_entitlement() -> None:
    source = function_source("feature_access_allowed")
    assert '{"admin", "paid", "trial"}' in source
    assert "TRIAL_ALLOWED_FEATURES" not in source


def test_trial_does_not_use_restricted_main_menu() -> None:
    source = function_source("main_menu_for_user")
    assert "TRIAL_MAIN_MENU" not in source


def test_legacy_trial_reset_is_durable_and_paid_safe() -> None:
    source = function_source("apply_full_trial_reset_once")
    assert "full_trial_reset_2026_08_08" in source
    assert "CREATE TABLE IF NOT EXISTS app_migrations" in source
    assert "paid_until > now" in source
    assert "timedelta(days=max(1" in source
    assert "day_before_notice_sent_at = NULL" in source
    assert "expired_notice_sent_at = NULL" in source


def test_trial_reset_is_called_on_startup() -> None:
    assert SOURCE.count("apply_full_trial_reset_once()") >= 2
