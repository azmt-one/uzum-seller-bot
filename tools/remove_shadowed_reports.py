from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TARGET = ROOT / "seller_reports.py"
NAMES = {"build_daily_finance_workbook", "build_daily_finance_pdf"}


def main() -> None:
    source = TARGET.read_text(encoding="utf-8")
    tree = ast.parse(source)
    lines = source.splitlines(keepends=True)

    matches: dict[str, list[ast.FunctionDef | ast.AsyncFunctionDef]] = {name: [] for name in NAMES}
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name in NAMES:
            matches[node.name].append(node)

    removals: list[tuple[int, int, str]] = []
    for name, nodes in matches.items():
        if len(nodes) == 1:
            continue  # already cleaned; idempotent
        if len(nodes) != 2:
            raise RuntimeError(f"Expected exactly 2 definitions of {name}, found {len(nodes)}")
        old = nodes[0]
        start = old.lineno - 1
        end = int(old.end_lineno or old.lineno)
        removals.append((start, end, name))

    for start, end, _name in sorted(removals, reverse=True):
        del lines[start:end]

    updated = "".join(lines)
    updated_tree = ast.parse(updated)
    remaining = {
        name: sum(
            isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name
            for node in updated_tree.body
        )
        for name in NAMES
    }
    if any(count != 1 for count in remaining.values()):
        raise RuntimeError(f"Postcondition failed: {remaining}")

    if updated != source:
        TARGET.write_text(updated, encoding="utf-8")
    print(f"removed_shadowed={sorted(name for *_rest, name in removals)} remaining={remaining}")


if __name__ == "__main__":
    main()
