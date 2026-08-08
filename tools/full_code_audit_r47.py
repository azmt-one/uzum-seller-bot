from __future__ import annotations

import ast
import json
import re
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
SKIP_PARTS = {".git", ".venv", "venv", "__pycache__"}


def py_files() -> list[Path]:
    return sorted(
        path
        for path in ROOT.rglob("*.py")
        if not any(part in SKIP_PARTS for part in path.parts)
    )


def dotted_name(node: ast.AST) -> str:
    parts: list[str] = []
    current: ast.AST | None = node
    while isinstance(current, ast.Attribute):
        parts.append(current.attr)
        current = current.value
    if isinstance(current, ast.Name):
        parts.append(current.id)
    return ".".join(reversed(parts))


def line_count(node: ast.AST) -> int:
    start = int(getattr(node, "lineno", 0) or 0)
    end = int(getattr(node, "end_lineno", start) or start)
    return max(0, end - start + 1)


def audit_file(path: Path) -> dict[str, Any]:
    rel = str(path.relative_to(ROOT))
    text = path.read_text(encoding="utf-8")
    tree = ast.parse(text, filename=rel)
    findings: list[dict[str, Any]] = []
    broad_excepts = 0
    async_functions = 0
    long_functions: list[dict[str, Any]] = []

    parent: dict[ast.AST, ast.AST] = {}
    for node in ast.walk(tree):
        for child in ast.iter_child_nodes(node):
            parent[child] = node

    dangerous_calls = {
        "eval": "dynamic-code",
        "exec": "dynamic-code",
        "os.system": "shell-exec",
        "pickle.loads": "unsafe-deserialization",
        "pickle.load": "unsafe-deserialization",
        "subprocess.Popen": "subprocess",
        "subprocess.run": "subprocess",
        "subprocess.call": "subprocess",
        "urllib.request.urlopen": "sync-network",
        "urllib.request.Request": "sync-network",
        "time.sleep": "blocking-sleep",
    }
    async_blocking_prefixes = (
        "urllib.request.",
        "requests.",
        "subprocess.",
        "time.sleep",
    )

    async_ranges: list[tuple[int, int, str]] = []
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            size = line_count(node)
            if size >= 250:
                long_functions.append(
                    {"name": node.name, "line": node.lineno, "lines": size}
                )
            if isinstance(node, ast.AsyncFunctionDef):
                async_functions += 1
                async_ranges.append(
                    (
                        int(node.lineno),
                        int(getattr(node, "end_lineno", node.lineno)),
                        node.name,
                    )
                )
        if isinstance(node, ast.ExceptHandler):
            if node.type is None or (
                isinstance(node.type, ast.Name) and node.type.id == "Exception"
            ):
                broad_excepts += 1
        if isinstance(node, ast.Call):
            name = dotted_name(node.func)
            category = dangerous_calls.get(name)
            if category:
                findings.append(
                    {
                        "kind": category,
                        "line": node.lineno,
                        "call": name,
                    }
                )
            if name.startswith("subprocess."):
                for keyword in node.keywords:
                    if keyword.arg == "shell" and isinstance(keyword.value, ast.Constant) and keyword.value.value is True:
                        findings.append(
                            {
                                "kind": "shell-true",
                                "line": node.lineno,
                                "call": name,
                            }
                        )
            if name.endswith(".execute") or name.endswith(".executemany"):
                if node.args and isinstance(node.args[0], ast.JoinedStr):
                    findings.append(
                        {
                            "kind": "fstring-sql",
                            "line": node.lineno,
                            "call": name,
                        }
                    )

    for finding in findings:
        line = int(finding["line"])
        if finding["kind"] in {"sync-network", "blocking-sleep", "subprocess"}:
            for start, end, function_name in async_ranges:
                if start <= line <= end:
                    finding["inside_async"] = function_name
                    break

    secret_patterns = (
        re.compile(r"\b(?:sk-[A-Za-z0-9_-]{20,}|gh[pousr]_[A-Za-z0-9]{20,})\b"),
        re.compile(r"\b\d{8,10}:[A-Za-z0-9_-]{30,}\b"),
    )
    for index, line in enumerate(text.splitlines(), start=1):
        if any(pattern.search(line) for pattern in secret_patterns):
            findings.append({"kind": "possible-secret", "line": index})

    return {
        "file": rel,
        "lines": len(text.splitlines()),
        "async_functions": async_functions,
        "broad_excepts": broad_excepts,
        "long_functions": sorted(long_functions, key=lambda item: item["lines"], reverse=True),
        "findings": findings,
    }


def main() -> None:
    results = [audit_file(path) for path in py_files()]
    summary = {
        "python_files": len(results),
        "python_lines": sum(item["lines"] for item in results),
        "async_functions": sum(item["async_functions"] for item in results),
        "broad_excepts": sum(item["broad_excepts"] for item in results),
        "danger_findings": sum(len(item["findings"]) for item in results),
        "long_functions_250_plus": sum(len(item["long_functions"]) for item in results),
    }
    print("AUDIT_SUMMARY " + json.dumps(summary, ensure_ascii=False, sort_keys=True))

    for item in sorted(results, key=lambda value: value["lines"], reverse=True)[:20]:
        print(
            "AUDIT_FILE "
            + json.dumps(
                {
                    "file": item["file"],
                    "lines": item["lines"],
                    "async_functions": item["async_functions"],
                    "broad_excepts": item["broad_excepts"],
                },
                ensure_ascii=False,
                sort_keys=True,
            )
        )

    for item in results:
        for finding in item["findings"]:
            print(
                "AUDIT_FINDING "
                + json.dumps(
                    {"file": item["file"], **finding},
                    ensure_ascii=False,
                    sort_keys=True,
                )
            )
        for function in item["long_functions"][:10]:
            print(
                "AUDIT_LONG_FUNCTION "
                + json.dumps(
                    {"file": item["file"], **function},
                    ensure_ascii=False,
                    sort_keys=True,
                )
            )


if __name__ == "__main__":
    main()
