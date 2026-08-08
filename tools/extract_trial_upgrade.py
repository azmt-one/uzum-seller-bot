from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
IMPORT_LINE = "from trial_upgrade import apply_full_trial_reset_once\n"
OLD_CALL = "    apply_full_trial_reset_once()\n"
NEW_CALL = "    apply_full_trial_reset_once(db, _utc_now, _dt_to_db, _dt_from_db, is_admin)\n"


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

    # Production architecture gate allows at most 40k lines in main.py.
    line_count = len(source.splitlines())
    if line_count > 40000:
        raise RuntimeError(f"main.py still exceeds line budget: {line_count}")

    ast.parse(source)
    if source.count(IMPORT_LINE.strip()) != 1:
        raise RuntimeError("Trial-upgrade import postcondition failed")
    if source.count(NEW_CALL.strip()) != 1:
        raise RuntimeError("Trial-upgrade startup call postcondition failed")

    MAIN.write_text(source, encoding="utf-8")
    print(f"main_lines={line_count} extracted_trial_reset=True")


if __name__ == "__main__":
    main()

# Triggered after the workflow existed on the audit branch.
