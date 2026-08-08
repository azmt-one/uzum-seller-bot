from __future__ import annotations

import ast
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
FILES = [ROOT / "main.py", ROOT / "db.py", ROOT / "app" / "release_r34.py"]


def dotted_name(node: ast.AST) -> str:
    parts: list[str] = []
    while isinstance(node, ast.Attribute):
        parts.append(node.attr)
        node = node.value
    if isinstance(node, ast.Name):
        parts.append(node.id)
    return ".".join(reversed(parts))


def main() -> None:
    for path in FILES:
        text = path.read_text(encoding="utf-8")
        lines = text.splitlines()
        tree = ast.parse(text, filename=str(path))
        parents: dict[ast.AST, ast.AST] = {}
        for node in ast.walk(tree):
            for child in ast.iter_child_nodes(node):
                parents[child] = node
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call) or not node.args:
                continue
            name = dotted_name(node.func)
            if not (name.endswith(".execute") or name.endswith(".executemany")):
                continue
            if not isinstance(node.args[0], ast.JoinedStr):
                continue
            current: ast.AST | None = node
            function = "<module>"
            while current is not None:
                if isinstance(current, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    function = current.name
                    break
                current = parents.get(current)
            start = max(1, int(node.lineno) - 2)
            end = min(len(lines), int(getattr(node, "end_lineno", node.lineno)) + 2)
            snippet = "\\n".join(
                f"{number}: {lines[number - 1]}" for number in range(start, end + 1)
            )
            print(
                f"SQL_CONTEXT file={path.relative_to(ROOT)} function={function} line={node.lineno}\\n{snippet}"
            )


if __name__ == "__main__":
    main()
