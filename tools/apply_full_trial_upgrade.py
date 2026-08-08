from __future__ import annotations

import ast
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
QA = ROOT / "qa" / "test_full_trial_upgrade.py"
MARKER = "full_trial_reset_2026_08_08"


def replace_feature_gate(source: str) -> tuple[str, bool]:
    old = '''def feature_access_allowed(telegram_id: int, feature: str) -> bool:\n    level = subscription_access_level(telegram_id)\n    if level in {"admin", "paid"}:\n        return True\n    return level == "trial" and str(feature) in TRIAL_ALLOWED_FEATURES\n'''
    new = '''def feature_access_allowed(telegram_id: int, feature: str) -> bool:\n    # Active trial is a time-limited FULL entitlement. Keep the distinct\n    # access level for expiry/statistics, but do not restrict product features.\n    del feature\n    return subscription_access_level(telegram_id) in {"admin", "paid", "trial"}\n'''
    if new in source:
        return source, False
    if old not in source:
        raise RuntimeError("feature_access_allowed has unexpected shape; refusing blind patch")
    return source.replace(old, new, 1), True


def remove_trial_menu_branches(source: str) -> tuple[str, int]:
    # Only remove branches whose sole purpose is returning a TRIAL_*_MENU.
    # Trial status/expiry/message logic elsewhere is deliberately preserved.
    pattern = re.compile(
        r'(?m)^(?P<indent>[ \t]*)if (?P<name>access_level|level) == ["\']trial["\']:\n'
        r'(?P=indent)    return TRIAL_[A-Z0-9_]*MENU[A-Z0-9_]*\n'
    )
    source, count = pattern.subn("", source)
    return source, count


def migration_source() -> str:
    return f'''\n\ndef apply_full_trial_reset_once() -> int:\n    \"\"\"Give historical demo users one fresh full 3-day trial, exactly once.\n\n    Active paid subscriptions are never changed.  The durable migration marker\n    makes this safe across process and BotHost restarts.\n    \"\"\"\n    migration_key = "{MARKER}"\n    now = _utc_now()\n    now_text = _dt_to_db(now) or ""\n    trial_until = now + timedelta(days=max(1, int(globals().get("TRIAL_DAYS", 3))))\n    trial_until_text = _dt_to_db(trial_until) or ""\n\n    conn = db.connect()\n    try:\n        conn.execute("BEGIN IMMEDIATE")\n        conn.execute(\n            \"\"\"\n            CREATE TABLE IF NOT EXISTS app_migrations (\n                key TEXT PRIMARY KEY,\n                applied_at TEXT NOT NULL\n            )\n            \"\"\"\n        )\n        already = conn.execute(\n            "SELECT 1 FROM app_migrations WHERE key = ?",\n            (migration_key,),\n        ).fetchone()\n        if already:\n            conn.commit()\n            return 0\n\n        # Backfill legacy users that had demo state before the dedicated\n        # subscriptions table existed.  Users with no historical demo remain\n        # untouched and will receive their normal trial on first connection.\n        try:\n            legacy_rows = conn.execute(\n                \"\"\"\n                SELECT telegram_id, trial_started_at, trial_until, trial_used\n                FROM users\n                WHERE trial_started_at IS NOT NULL\n                   OR trial_until IS NOT NULL\n                   OR COALESCE(trial_used, 0) = 1\n                \"\"\"\n            ).fetchall()\n        except sqlite3.OperationalError:\n            legacy_rows = []\n\n        for legacy in legacy_rows:\n            telegram_id = int(legacy["telegram_id"])\n            created = now_text\n            conn.execute(\n                \"\"\"\n                INSERT OR IGNORE INTO subscriptions (\n                    telegram_id, trial_started_at, trial_until,\n                    subscription_until, blocked, created_at, updated_at\n                ) VALUES (?, ?, ?, NULL, 0, ?, ?)\n                \"\"\",\n                (\n                    telegram_id,\n                    legacy["trial_started_at"] or now_text,\n                    legacy["trial_until"] or now_text,\n                    created,\n                    now_text,\n                ),\n            )\n\n        rows = conn.execute(\n            \"\"\"\n            SELECT telegram_id, trial_started_at, trial_until, subscription_until\n            FROM subscriptions\n            WHERE trial_started_at IS NOT NULL OR trial_until IS NOT NULL\n            \"\"\"\n        ).fetchall()\n\n        reset_ids: list[int] = []\n        admin_check = globals().get("is_admin")\n        for raw in rows:\n            row = dict(raw)\n            telegram_id = int(row["telegram_id"])\n            paid_until = _dt_from_db(row.get("subscription_until"))\n            if paid_until is not None and paid_until > now:\n                continue\n            if callable(admin_check) and bool(admin_check(telegram_id)):\n                continue\n            reset_ids.append(telegram_id)\n\n        for telegram_id in reset_ids:\n            conn.execute(\n                \"\"\"\n                UPDATE subscriptions\n                SET trial_started_at = ?, trial_until = ?, blocked = 0, updated_at = ?\n                WHERE telegram_id = ?\n                \"\"\",\n                (now_text, trial_until_text, now_text, telegram_id),\n            )\n            conn.execute(\n                \"\"\"\n                INSERT INTO trial_redemptions (telegram_id, started_at, trial_until)\n                VALUES (?, ?, ?)\n                ON CONFLICT(telegram_id) DO UPDATE SET\n                    started_at = excluded.started_at,\n                    trial_until = excluded.trial_until\n                \"\"\",\n                (telegram_id, now_text, trial_until_text),\n            )\n            conn.execute(\n                \"\"\"\n                INSERT INTO trial_notice_state (telegram_id, updated_at)\n                VALUES (?, ?)\n                ON CONFLICT(telegram_id) DO UPDATE SET\n                    connected_notice_sent_at = NULL,\n                    day_before_notice_sent_at = NULL,\n                    expired_notice_sent_at = NULL,\n                    updated_at = excluded.updated_at\n                \"\"\",\n                (telegram_id, now_text),\n            )\n            # Keep legacy columns consistent for code/tools that still inspect\n            # users directly.  Missing legacy columns are tolerated.\n            try:\n                conn.execute(\n                    \"\"\"\n                    UPDATE users\n                    SET trial_started_at = ?, trial_until = ?, trial_used = 1, updated_at = ?\n                    WHERE telegram_id = ?\n                    \"\"\",\n                    (now_text, trial_until_text, now_text, telegram_id),\n                )\n            except sqlite3.OperationalError:\n                pass\n\n        conn.execute(\n            "INSERT INTO app_migrations (key, applied_at) VALUES (?, ?)",\n            (migration_key, now_text),\n        )\n        conn.commit()\n        return len(reset_ids)\n    except Exception:\n        conn.rollback()\n        raise\n    finally:\n        conn.close()\n'''


def add_migration(source: str) -> tuple[str, bool]:
    if f'migration_key = "{MARKER}"' in source:
        return source, False

    anchor = re.search(r'(?m)^def get_subscription_row\(', source)
    if not anchor:
        raise RuntimeError("get_subscription_row anchor not found; refusing blind migration injection")
    source = source[: anchor.start()] + migration_source() + "\n\n" + source[anchor.start():]
    return source, True


def add_startup_call(source: str) -> tuple[str, bool]:
    call = "apply_full_trial_reset_once()"
    if re.search(r'(?m)^\s*apply_full_trial_reset_once\(\)\s*$', source):
        return source, False

    tree = ast.parse(source)
    lines = source.splitlines(keepends=True)

    # Prefer the async application entrypoint.  By then all module-level\n    # helpers (including is_admin) have been defined, so admins can be skipped.
    candidates = [
        node for node in tree.body
        if isinstance(node, (ast.AsyncFunctionDef, ast.FunctionDef))
        and node.name in {"main", "run", "run_bot", "start_bot"}
    ]
    for node in reversed(candidates):
        body = list(node.body)
        if not body:
            continue
        insert_after = node.lineno
        if (
            isinstance(body[0], ast.Expr)
            and isinstance(body[0].value, ast.Constant)
            and isinstance(body[0].value.value, str)
        ):
            insert_after = body[0].end_lineno or body[0].lineno
        else:
            insert_after = node.lineno
        indent = " " * (node.col_offset + 4)
        lines.insert(insert_after, f"{indent}apply_full_trial_reset_once()\n")
        return "".join(lines), True

    # Fallback: place it immediately before the polling call if no conventional\n    # entrypoint name exists.
    polling = re.search(r'(?m)^(?P<indent>[ \t]*).*start_polling\(', source)
    if polling:
        pos = polling.start()
        indent = polling.group("indent")
        source = source[:pos] + f"{indent}apply_full_trial_reset_once()\n" + source[pos:]
        return source, True
    raise RuntimeError("No safe startup anchor found; refusing blind patch")


def write_qa() -> None:
    QA.parent.mkdir(parents=True, exist_ok=True)
    QA.write_text(
        '''from __future__ import annotations\n\nimport ast\nfrom pathlib import Path\n\nROOT = Path(__file__).resolve().parents[1]\nSOURCE = (ROOT / "main.py").read_text(encoding="utf-8")\nTREE = ast.parse(SOURCE)\n\n\ndef function_source(name: str) -> str:\n    nodes = [\n        node for node in TREE.body\n        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name\n    ]\n    assert nodes, f"missing function: {name}"\n    return ast.get_source_segment(SOURCE, nodes[-1]) or ""\n\n\ndef test_active_trial_has_full_feature_entitlement() -> None:\n    source = function_source("feature_access_allowed")\n    assert '{"admin", "paid", "trial"}' in source\n    assert "TRIAL_ALLOWED_FEATURES" not in source\n\n\ndef test_trial_does_not_use_restricted_main_menu() -> None:\n    source = function_source("main_menu_for_user")\n    assert "TRIAL_MAIN_MENU" not in source\n\n\ndef test_legacy_trial_reset_is_durable_and_paid_safe() -> None:\n    source = function_source("apply_full_trial_reset_once")\n    assert "full_trial_reset_2026_08_08" in source\n    assert "CREATE TABLE IF NOT EXISTS app_migrations" in source\n    assert "paid_until > now" in source\n    assert "timedelta(days=max(1" in source\n    assert "day_before_notice_sent_at = NULL" in source\n    assert "expired_notice_sent_at = NULL" in source\n\n\ndef test_trial_reset_is_called_on_startup() -> None:\n    assert SOURCE.count("apply_full_trial_reset_once()") >= 2\n''',
        encoding="utf-8",
    )


def main() -> None:
    source = MAIN.read_text(encoding="utf-8")
    original = source

    source, gate_changed = replace_feature_gate(source)
    source, menu_count = remove_trial_menu_branches(source)
    source, migration_changed = add_migration(source)
    source, startup_changed = add_startup_call(source)

    # Guardrails before writing the large file.
    ast.parse(source)
    if "subscription_access_level(telegram_id) in {\"admin\", \"paid\", \"trial\"}" not in source:
        raise RuntimeError("full trial entitlement postcondition failed")
    if MARKER not in source:
        raise RuntimeError("migration postcondition failed")

    if source != original:
        MAIN.write_text(source, encoding="utf-8")
    write_qa()

    print(
        "full-trial upgrade:",
        f"feature_gate_changed={gate_changed}",
        f"restricted_menu_branches_removed={menu_count}",
        f"migration_added={migration_changed}",
        f"startup_call_added={startup_changed}",
    )


if __name__ == "__main__":
    main()
