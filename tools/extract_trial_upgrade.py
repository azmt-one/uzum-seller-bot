from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
IMPORT_LINE = "from trial_upgrade import apply_full_trial_reset_once\n"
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


def replace_runtime_trial_menus(source: str) -> tuple[str, int]:
    """Route active trial menu branches to the normal full-access menus.

    Only loaded TRIAL_*MENU* identifiers inside functions are replaced. Constant
    declarations remain untouched, so legacy names can stay available for old
    migrations/tests without being reachable by runtime feature menus.
    """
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

    if IMPORT_LINE not in source:
        parsed = ast.parse(source)
        imports = [
            node for node in parsed.body if isinstance(node, (ast.Import, ast.ImportFrom))
        ]
        if not imports:
            raise RuntimeError("No import anchor found")
        last_import = imports[-1]
        insertion = int(last_import.end_lineno or last_import.lineno)
        new_lines = source.splitlines(keepends=True)
        new_lines.insert(insertion, IMPORT_LINE)
        source = "".join(new_lines)

    if OLD_CALL in source:
        source = source.replace(OLD_CALL, NEW_CALL, 1)
    elif NEW_CALL not in source:
        raise RuntimeError("Startup trial-reset call not found")

    source, menu_replacements = replace_runtime_trial_menus(source)

    # Production architecture gate allows at most 40k lines in main.py.
    line_count = len(source.splitlines())
    if line_count > 40000:
        raise RuntimeError(f"main.py still exceeds line budget: {line_count}")

    parsed = ast.parse(source)
    if source.count(IMPORT_LINE.strip()) != 1:
        raise RuntimeError("Trial-upgrade import postcondition failed")
    if source.count(NEW_CALL.strip()) != 1:
        raise RuntimeError("Trial-upgrade startup call postcondition failed")

    leftover_trial_menus: list[tuple[str, str]] = []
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
    if leftover_trial_menus:
        raise RuntimeError(f"Restricted trial menus remain reachable: {leftover_trial_menus}")

    MAIN.write_text(source, encoding="utf-8")
    print(
        f"main_lines={line_count} extracted_trial_reset=True "
        f"full_trial_menu_replacements={menu_replacements}"
    )


if __name__ == "__main__":
    main()
