from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
TRIAL_IMPORT = "from trial_upgrade import apply_full_trial_reset_once\n"
TASK_IMPORT = "from app.task_registry import worker_callback_tasks\n"
OLD_CALL = "    apply_full_trial_reset_once()\n"
NEW_CALL = "    apply_full_trial_reset_once(db, _utc_now, _dt_to_db, _dt_from_db, is_admin)\n"


def _defined_names(tree: ast.Module) -> set[str]:
    names: set[str] = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            names.add(node.name)
        elif isinstance(node, (ast.Assign, ast.AnnAssign)):
            targets = node.targets if isinstance(node, ast.Assign) else [node.target]
            for target in targets:
                if isinstance(target, ast.Name):
                    names.add(target.id)
    return names


def _absolute_offset(source: str, lineno: int, col: int) -> int:
    lines = source.splitlines(keepends=True)
    return sum(len(line) for line in lines[: lineno - 1]) + col


def _call_name(node: ast.Call) -> str:
    current: ast.AST = node.func
    parts: list[str] = []
    while isinstance(current, ast.Attribute):
        parts.append(current.attr)
        current = current.value
    if isinstance(current, ast.Name):
        parts.append(current.id)
    return ".".join(reversed(parts))


def ensure_import(source: str, import_line: str) -> str:
    if import_line in source:
        return source
    parsed = ast.parse(source)
    imports = [
        node for node in parsed.body if isinstance(node, (ast.Import, ast.ImportFrom))
    ]
    if not imports:
        raise RuntimeError("No import anchor found")
    last_import = imports[-1]
    insertion = int(last_import.end_lineno or last_import.lineno)
    lines = source.splitlines(keepends=True)
    lines.insert(insertion, import_line)
    return "".join(lines)


def replace_runtime_trial_menus(source: str) -> tuple[str, int]:
    """Route any loaded TRIAL_*MENU* identifier to its full-access peer."""
    tree = ast.parse(source)
    defined = _defined_names(tree)
    replacements: list[tuple[int, int, str, str]] = []

    for function in tree.body:
        if not isinstance(function, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        for node in ast.walk(function):
            if not (
                isinstance(node, ast.Name)
                and isinstance(node.ctx, ast.Load)
                and node.id.startswith("TRIAL_")
                and "MENU" in node.id
            ):
                continue
            replacement = node.id.removeprefix("TRIAL_")
            if replacement not in defined:
                raise RuntimeError(
                    f"Full-access menu counterpart is missing: {node.id} -> {replacement}"
                )
            start = _absolute_offset(source, node.lineno, node.col_offset)
            end = start + len(node.id)
            replacements.append((start, end, node.id, replacement))

    for start, end, old, new in sorted(replacements, reverse=True):
        if source[start:end] != old:
            raise RuntimeError(f"Menu replacement offset mismatch for {old}")
        source = source[:start] + new + source[end:]

    return source, len(replacements)


def remove_redundant_trial_menu_branches(source: str) -> tuple[str, int]:
    """Remove branches that became identical to the normal full menu."""
    count = 0
    sales = '''def sales_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:\n    if telegram_id is not None and subscription_access_level(int(telegram_id)) == "trial":\n        return SALES_MENU_UZ if get_user_language(telegram_id) == "uz" else SALES_MENU_RU\n    return SALES_MENU_UZ if get_user_language(telegram_id) == "uz" else SALES_MENU_RU\n'''
    sales_clean = '''def sales_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:\n    return SALES_MENU_UZ if get_user_language(telegram_id) == "uz" else SALES_MENU_RU\n'''
    if sales in source:
        source = source.replace(sales, sales_clean, 1)
        count += 1

    settings = '''        if level == "trial":\n            return SETTINGS_MENU_UZ if get_user_language(telegram_id) == "uz" else SETTINGS_MENU_RU\n        if level in {"pending", "expired", "blocked"} and _user_has_uzum_connection(telegram_id):\n'''
    settings_clean = '''        if level in {"pending", "expired", "blocked"} and _user_has_uzum_connection(telegram_id):\n'''
    if settings in source:
        source = source.replace(settings, settings_clean, 1)
        count += 1
    return source, count


def retain_worker_callback_tasks(source: str) -> tuple[str, int]:
    """Wrap loop.create_task calls in the worker callback task registry."""
    tree = ast.parse(source)
    functions = [
        node
        for node in tree.body
        if isinstance(node, ast.FunctionDef) and node.name == "_worker_state_callback"
    ]
    if len(functions) != 1:
        raise RuntimeError("Expected exactly one _worker_state_callback")

    replacements: list[tuple[int, int, str]] = []
    for node in ast.walk(functions[0]):
        if not isinstance(node, ast.Call) or _call_name(node) != "loop.create_task":
            continue
        # Already retained when the loop.create_task call is nested inside
        # worker_callback_tasks.track(...).
        start = _absolute_offset(source, node.lineno, node.col_offset)
        end = _absolute_offset(
            source,
            int(node.end_lineno or node.lineno),
            int(node.end_col_offset or node.col_offset),
        )
        call_source = source[start:end]
        before = source[max(0, start - 40) : start]
        if "worker_callback_tasks.track(" in before:
            continue
        replacements.append(
            (start, end, f"worker_callback_tasks.track({call_source})")
        )

    for start, end, replacement in sorted(replacements, reverse=True):
        source = source[:start] + replacement + source[end:]
    return source, len(replacements)


def update_operational_trial_logs(source: str) -> tuple[str, int]:
    replacements = {
        'logging.info("DEMO_FEATURE_GATING_LOADED: sales today + sale alerts + yesterday report")':
            'logging.info("FULL_TRIAL_R47_LOADED: active_trial_full_access=True duration_days=3 legacy_reset_once=True")',
        'logging.info("DEMO_R23_LOADED: starts after verified connection + clear limits + one-time anti-abuse")':
            'logging.info("TRIAL_R47_LOADED: starts after verified connection + full access + one-time anti-abuse")',
    }
    count = 0
    for old, new in replacements.items():
        if old in source:
            source = source.replace(old, new, 1)
            count += 1
    return source, count


def main() -> None:
    source = MAIN.read_text(encoding="utf-8")
    tree = ast.parse(source)
    lines = source.splitlines(keepends=True)

    defs = [
        node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        and node.name == "apply_full_trial_reset_once"
    ]
    if len(defs) > 1:
        raise RuntimeError("Multiple apply_full_trial_reset_once definitions found")
    if defs:
        node = defs[0]
        del lines[node.lineno - 1 : int(node.end_lineno or node.lineno)]
        source = "".join(lines)

    source = ensure_import(source, TRIAL_IMPORT)
    source = ensure_import(source, TASK_IMPORT)

    if OLD_CALL in source:
        source = source.replace(OLD_CALL, NEW_CALL, 1)
    elif NEW_CALL not in source:
        raise RuntimeError("Startup trial-reset call not found")

    source, menu_replacements = replace_runtime_trial_menus(source)
    source, redundant_branches = remove_redundant_trial_menu_branches(source)
    source, retained_tasks = retain_worker_callback_tasks(source)
    source, log_updates = update_operational_trial_logs(source)

    shutdown_anchor = "        await _BACKGROUND_SUPERVISOR.shutdown()\n"
    drain_line = "        await worker_callback_tasks.shutdown()\n"
    if drain_line not in source:
        if shutdown_anchor not in source:
            raise RuntimeError("Background supervisor shutdown anchor not found")
        source = source.replace(shutdown_anchor, shutdown_anchor + drain_line, 1)

    # Production architecture gate allows at most 40k lines in main.py.
    line_count = len(source.splitlines())
    if line_count > 40000:
        raise RuntimeError(f"main.py still exceeds line budget: {line_count}")

    parsed = ast.parse(source)
    if source.count(TRIAL_IMPORT.strip()) != 1:
        raise RuntimeError("Trial-upgrade import postcondition failed")
    if source.count(TASK_IMPORT.strip()) != 1:
        raise RuntimeError("Task-registry import postcondition failed")
    if source.count(NEW_CALL.strip()) != 1:
        raise RuntimeError("Trial-upgrade startup call postcondition failed")
    if source.count(drain_line.strip()) != 1:
        raise RuntimeError("Worker callback drain postcondition failed")

    leftover_trial_menus: list[tuple[str, str]] = []
    bare_worker_tasks: list[int] = []
    for function in parsed.body:
        if not isinstance(function, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        for node in ast.walk(function):
            if (
                isinstance(node, ast.Name)
                and isinstance(node.ctx, ast.Load)
                and node.id.startswith("TRIAL_")
                and "MENU" in node.id
            ):
                leftover_trial_menus.append((function.name, node.id))
            if (
                function.name == "_worker_state_callback"
                and isinstance(node, ast.Expr)
                and isinstance(node.value, ast.Call)
                and _call_name(node.value) == "loop.create_task"
            ):
                bare_worker_tasks.append(node.lineno)
    if leftover_trial_menus:
        raise RuntimeError(f"Restricted trial menus remain reachable: {leftover_trial_menus}")
    if bare_worker_tasks:
        raise RuntimeError(f"Unretained worker callback tasks remain: {bare_worker_tasks}")

    MAIN.write_text(source, encoding="utf-8")
    print(
        f"main_lines={line_count} extracted_trial_reset=True "
        f"full_trial_menu_replacements={menu_replacements} "
        f"redundant_trial_branches_removed={redundant_branches} "
        f"worker_tasks_retained={retained_tasks} trial_logs_updated={log_updates}"
    )


if __name__ == "__main__":
    main()
