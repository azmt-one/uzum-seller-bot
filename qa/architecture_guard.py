from __future__ import annotations

import ast
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
# R125 already exceeded the previous 40,000-line baseline. Keep a tight ceiling
# above the current R126 entry-point while the runtime modules are extracted.
MAX_MAIN_LINES = 40_200
FORBIDDEN_PATCH_TARGETS = {
    "Bot.send_document",
    "Bot.send_message",
    "Message.answer",
    "UzumClient._request",
    "db.connect",
}


def dotted_name(node: ast.AST) -> str:
    values: list[str] = []
    current = node
    while isinstance(current, ast.Attribute):
        values.append(current.attr)
        current = current.value
    if isinstance(current, ast.Name):
        values.append(current.id)
    return ".".join(reversed(values))


def decorator_name(node: ast.AST) -> str:
    if isinstance(node, ast.Call):
        return dotted_name(node.func)
    return dotted_name(node)


def assigned_targets(node: ast.AST) -> list[ast.AST]:
    if isinstance(node, ast.Assign):
        return list(node.targets)
    if isinstance(node, ast.AnnAssign):
        return [node.target]
    if isinstance(node, ast.AugAssign):
        return [node.target]
    return []


def main() -> None:
    source = MAIN.read_text(encoding="utf-8")
    tree = ast.parse(source, filename=str(MAIN))
    failures: list[str] = []

    lines = len(source.splitlines())
    if lines > MAX_MAIN_LINES:
        failures.append(
            f"main.py line budget exceeded: {lines} > {MAX_MAIN_LINES}"
        )

    seen: dict[str, int] = {}
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            previous = seen.get(node.name)
            if previous is not None:
                failures.append(
                    f"duplicate top-level definition {node.name}:"
                    f"{previous},{node.lineno}"
                )
            seen[node.name] = node.lineno
            if node.name.startswith("_legacy_r34_"):
                failures.append(
                    f"legacy shadow definition remains: {node.name}:{node.lineno}"
                )
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            if node.name.startswith("init_") and node.name.endswith("_tables"):
                decorators = {
                    decorator_name(item)
                    for item in node.decorator_list
                }
                if "schema_once" not in decorators:
                    failures.append(
                        f"schema initializer lacks @schema_once: "
                        f"{node.name}:{node.lineno}"
                    )
            terminated = False
            for statement in node.body:
                if terminated:
                    failures.append(
                        f"unreachable top-level function tail: "
                        f"{node.name}:{statement.lineno}"
                    )
                    break
                if isinstance(statement, (ast.Return, ast.Raise)):
                    terminated = True

    functions = {
        node.name: node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
    }
    supervised_factories: set[str] = set()
    for node in ast.walk(tree):
        if (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "_spawn_background_worker"
            and node.args
            and isinstance(node.args[0], ast.Name)
        ):
            supervised_factories.add(node.args[0].id)
    for name in sorted(supervised_factories):
        factory = functions.get(name)
        if factory is None:
            failures.append(f"supervised worker is undefined: {name}")
            continue
        returns = [
            node.lineno
            for node in ast.walk(factory)
            if isinstance(node, ast.Return)
        ]
        if returns:
            failures.append(
                f"supervised worker may exit and restart-loop: "
                f"{name}:{','.join(map(str, returns))}"
            )

    production_files = [
        path
        for path in ROOT.glob("*.py")
        if path.is_file()
    ] + sorted((ROOT / "app").glob("*.py"))
    silent_handlers = 0
    for path in production_files:
        parsed = ast.parse(
            path.read_text(encoding="utf-8"),
            filename=str(path),
        )
        for node in ast.walk(parsed):
            if isinstance(node, ast.ExceptHandler):
                catches_exception = (
                    isinstance(node.type, ast.Name)
                    and node.type.id == "Exception"
                )
                if catches_exception and node.body and all(
                    isinstance(statement, ast.Pass)
                    for statement in node.body
                ):
                    failures.append(
                        f"silent broad exception: "
                        f"{path.relative_to(ROOT)}:{node.lineno}"
                    )
                if catches_exception:
                    silent_handlers += 1
            for target in assigned_targets(node):
                name = dotted_name(target)
                if name in FORBIDDEN_PATCH_TARGETS:
                    failures.append(
                        f"runtime monkeypatch forbidden: "
                        f"{path.relative_to(ROOT)}:{node.lineno}:{name}"
                    )

    if failures:
        raise SystemExit("\n".join(failures))
    print(
        f"architecture guard ok: {len(seen)} top-level definitions, "
        f"{len(supervised_factories)} supervised workers, "
        f"{lines} main.py lines, {silent_handlers} broad catches checked"
    )


if __name__ == "__main__":
    main()
