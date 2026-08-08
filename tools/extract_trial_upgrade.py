from __future__ import annotations

import ast
import re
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


def _function_segment(source: str, name: str) -> tuple[int, int, str]:
    tree = ast.parse(source)
    nodes = [
        node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name
    ]
    if len(nodes) != 1:
        raise RuntimeError(f"Expected one function {name}, found {len(nodes)}")
    node = nodes[0]
    lines = source.splitlines(keepends=True)
    start = sum(len(line) for line in lines[: node.lineno - 1])
    end_line = int(node.end_lineno or node.lineno)
    end = sum(len(line) for line in lines[:end_line])
    return start, end, source[start:end]


def _replace_function_segment(source: str, name: str, segment: str) -> str:
    start, end, _ = _function_segment(source, name)
    if not segment.endswith("\n"):
        segment += "\n"
    return source[:start] + segment + source[end:]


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


def enable_full_trial_premium_gate(source: str) -> tuple[str, int]:
    start, end, segment = _function_segment(source, "require_premium_subscription")
    old = '''    if level in {"admin", "paid"}:\n        return True\n    if level == "trial":\n        await send_trial_premium_locked(message, telegram_id)\n        return False\n'''
    new = '''    if level in {"admin", "paid", "trial"}:\n        return True\n'''
    if old in segment:
        segment = segment.replace(old, new, 1)
        segment = segment.replace(
            "Allow only a paid subscription or admin access. Trial users receive the plan selector, while expired/blocked users retain the existing access-ended screen.",
            "Allow admin, paid and active full-trial access. Expired/blocked users retain the existing access-ended screen.",
        )
        source = source[:start] + segment + source[end:]
        return source, 1
    if '{"admin", "paid", "trial"}' in segment and "send_trial_premium_locked" not in segment:
        return source, 0
    raise RuntimeError("Unexpected require_premium_subscription shape")


def enable_full_trial_help(source: str) -> tuple[str, int]:
    start, end, segment = _function_segment(source, "button_help")
    segment = segment.replace('    trial = access_level == "trial"\n', "")
    pattern = re.compile(
        r'(?ms)^(?P<indent>[ \t]+)if trial:\n.*?^(?P=indent)elif access_level in \{"admin", "paid"\}:\n'
    )
    segment, count = pattern.subn(
        lambda match: f'{match.group("indent")}if access_level in {{"admin", "paid", "trial"}}:\n',
        segment,
    )
    if count == 0:
        if 'access_level in {"admin", "paid", "trial"}' in segment and "if trial:" not in segment:
            return source, 0
        raise RuntimeError("Restricted trial help branches were not found")
    if count != 2:
        raise RuntimeError(f"Expected two RU/UZ trial help branches, replaced {count}")
    source = source[:start] + segment + source[end:]
    return source, count


def update_full_trial_copy(source: str) -> tuple[str, int]:
    replacements = {
        "Ограниченный бесплатный демо-доступ": "Полный бесплатный демо-доступ",
        "ограниченный бесплатный демо-доступ": "полный бесплатный демо-доступ",
        "ограниченного демо-доступа": "полного демо-доступа",
        "ограниченный демо-доступ": "полный демо-доступ",
        "Cheklangan bepul demo": "To‘liq bepul demo",
        "cheklangan bepul demo": "to‘liq bepul demo",
        "cheklangan demo": "to‘liq demo",
        "bugungi savdo, savdo xabarlari va kechagi hisobot ochiq.": "barcha funksiyalar cheklovsiz ochiq.",
        "сегодняшние продажи, уведомления о продажах и вчерашний отчёт доступны.": "все функции бота доступны без ограничений.",
        "продажи сегодня, уведомления о продажах и вчерашний отчёт доступны.": "все функции бота доступны без ограничений.",
        "сегодняшние продажи, уведомления о продажах и вчерашний отчёт открыты.": "все функции бота доступны без ограничений.",
    }
    count = 0
    for old, new in replacements.items():
        occurrences = source.count(old)
        if occurrences:
            source = source.replace(old, new)
            count += occurrences
    return source, count


def retain_worker_callback_tasks(source: str) -> tuple[str, int]:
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
        replacements.append((start, end, f"worker_callback_tasks.track({call_source})"))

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


def runtime_restriction_failures(source: str) -> list[str]:
    tree = ast.parse(source)
    failures: list[str] = []
    forbidden_text = (
        "Остальные возможности",
        "Qolgan imkoniyatlar",
        "ограниченного демо-доступа",
        "Ограниченный бесплатный демо-доступ",
        "Cheklangan bepul demo",
        "cheklangan demo",
    )
    for node in tree.body:
        if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        if node.name == "send_trial_premium_locked":
            continue
        segment = ast.get_source_segment(source, node) or ""
        for text in forbidden_text:
            if text in segment:
                failures.append(f"{node.name}: {text}")
        if node.name == "require_premium_subscription" and "send_trial_premium_locked" in segment:
            failures.append("require_premium_subscription still locks trial")
    return failures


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
    source, premium_gate_updates = enable_full_trial_premium_gate(source)
    source, help_updates = enable_full_trial_help(source)
    source, copy_updates = update_full_trial_copy(source)
    source, retained_tasks = retain_worker_callback_tasks(source)
    source, log_updates = update_operational_trial_logs(source)

    shutdown_anchor = "        await _BACKGROUND_SUPERVISOR.shutdown()\n"
    drain_line = "        await worker_callback_tasks.shutdown()\n"
    if drain_line not in source:
        if shutdown_anchor not in source:
            raise RuntimeError("Background supervisor shutdown anchor not found")
        source = source.replace(shutdown_anchor, shutdown_anchor + drain_line, 1)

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
    restrictions = runtime_restriction_failures(source)
    if restrictions:
        raise RuntimeError(f"Restricted active-trial runtime remains: {restrictions}")

    MAIN.write_text(source, encoding="utf-8")
    print(
        f"main_lines={line_count} extracted_trial_reset=True "
        f"full_trial_menu_replacements={menu_replacements} "
        f"redundant_trial_branches_removed={redundant_branches} "
        f"premium_gate_updates={premium_gate_updates} help_updates={help_updates} "
        f"copy_updates={copy_updates} worker_tasks_retained={retained_tasks} "
        f"trial_logs_updated={log_updates}"
    )


if __name__ == "__main__":
    main()
