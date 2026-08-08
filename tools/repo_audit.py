from __future__ import annotations

import ast
import re
import subprocess
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
REPORT = ROOT / "AUDIT_REPORT.md"
SKIP_PARTS = {".git", ".venv", "venv", "__pycache__", "node_modules"}
NON_PRODUCTION_TOPLEVEL = {"qa", "tools"}


def py_files() -> list[Path]:
    return sorted(
        p for p in ROOT.rglob("*.py")
        if not any(part in SKIP_PARTS for part in p.parts)
    )


def rel(path: Path) -> str:
    return path.relative_to(ROOT).as_posix()


def is_production(path: Path) -> bool:
    relative = path.relative_to(ROOT)
    return not relative.parts or relative.parts[0] not in NON_PRODUCTION_TOPLEVEL


def line(node: ast.AST) -> int:
    return int(getattr(node, "lineno", 0) or 0)


def call_name(node: ast.Call) -> str:
    cur: ast.AST = node.func
    parts: list[str] = []
    while isinstance(cur, ast.Attribute):
        parts.append(cur.attr)
        cur = cur.value
    if isinstance(cur, ast.Name):
        parts.append(cur.id)
    return ".".join(reversed(parts))


def in_async(ancestors: list[ast.AST]) -> bool:
    return any(isinstance(x, ast.AsyncFunctionDef) for x in ancestors)


def enclosing_scope(ancestors: list[ast.AST]) -> str:
    for node in reversed(ancestors):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            return node.name
    return "<module>"


def compact_source(node: ast.AST) -> str:
    try:
        text = ast.unparse(node)
    except Exception:
        return ""
    return " ".join(text.split())[:220]


def walk_with_ancestors(root: ast.AST):
    stack: list[tuple[ast.AST, list[ast.AST]]] = [(root, [])]
    while stack:
        node, ancestors = stack.pop()
        yield node, ancestors
        children = list(ast.iter_child_nodes(node))
        for child in reversed(children):
            stack.append((child, ancestors + [node]))


def severity_key(item: tuple[str, str, int, str]) -> tuple[int, str, int]:
    sev, path, ln, _ = item
    order = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}
    return order.get(sev, 9), path, ln


def audit() -> tuple[list[tuple[str, str, int, str]], dict[str, int]]:
    findings: list[tuple[str, str, int, str]] = []
    stats = Counter()
    top_defs: dict[str, dict[str, list[int]]] = defaultdict(lambda: defaultdict(list))

    secret_re = re.compile(r"(?i)(bot[_-]?token|api[_-]?key|secret|password|encryption[_-]?key)")
    secret_value_re = re.compile(r"(?:\d{7,12}:[A-Za-z0-9_-]{25,}|sk-[A-Za-z0-9_-]{20,})")
    insecure_http_re = re.compile(r"http://(?!localhost|127\.0\.0\.1)")

    for path in py_files():
        text = path.read_text(encoding="utf-8", errors="replace")
        production = is_production(path)
        stats["python_files"] += 1
        stats["python_lines"] += text.count("\n") + 1
        if production:
            stats["production_python_files"] += 1
            stats["production_python_lines"] += text.count("\n") + 1
        try:
            tree = ast.parse(text, filename=str(path))
        except SyntaxError as exc:
            findings.append(("HIGH", rel(path), int(exc.lineno or 0), f"SyntaxError: {exc.msg}"))
            continue

        if production:
            for node in tree.body:
                if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                    top_defs[rel(path)][node.name].append(line(node))

        for node, ancestors in walk_with_ancestors(tree):
            scope = enclosing_scope(ancestors)
            if production and isinstance(node, ast.ExceptHandler):
                if node.type is None:
                    findings.append(("MEDIUM", rel(path), line(node), f"Bare except in `{scope}` catches BaseException/SystemExit/KeyboardInterrupt."))
                elif isinstance(node.type, ast.Name) and node.type.id == "Exception":
                    body_is_pass = len(node.body) == 1 and isinstance(node.body[0], ast.Pass)
                    if body_is_pass:
                        findings.append(("MEDIUM", rel(path), line(node), f"`except Exception: pass` in `{scope}` silently hides failures."))

            if isinstance(node, ast.Call):
                name = call_name(node)
                if production and in_async(ancestors):
                    if name == "time.sleep":
                        findings.append(("HIGH", rel(path), line(node), f"Blocking time.sleep() inside async `{scope}` blocks the Telegram event loop."))
                    if name.startswith("requests.") or name in {"urllib.request.urlopen", "subprocess.run", "subprocess.call", "subprocess.check_output"}:
                        findings.append(("MEDIUM", rel(path), line(node), f"Potential blocking `{name}()` inside async `{scope}`."))

                if production and name in {"eval", "exec"}:
                    findings.append(("HIGH", rel(path), line(node), f"Dynamic `{name}()` in production scope `{scope}`; command/code-injection risk if input is dynamic."))
                if production and name in {"subprocess.run", "subprocess.Popen", "subprocess.call", "os.system"}:
                    shell_true = any(
                        kw.arg == "shell" and isinstance(kw.value, ast.Constant) and kw.value.value is True
                        for kw in node.keywords
                    )
                    if name == "os.system" or shell_true:
                        findings.append(("HIGH", rel(path), line(node), f"Shell execution via `{name}` in `{scope}`; command-injection risk if any input is dynamic."))
                if production and name in {"asyncio.create_task", "loop.create_task"}:
                    parent = ancestors[-1] if ancestors else None
                    if isinstance(parent, ast.Expr):
                        findings.append(
                            (
                                "LOW",
                                rel(path),
                                line(node),
                                "Fire-and-forget task in "
                                f"`{scope}` is not retained; exceptions/lifecycle may be lost. "
                                f"Call: `{compact_source(node)}`",
                            )
                        )

            if isinstance(node, ast.Assign):
                for target in node.targets:
                    if isinstance(target, ast.Name) and secret_re.search(target.id):
                        if isinstance(node.value, ast.Constant) and isinstance(node.value.value, str) and secret_value_re.search(node.value.value):
                            findings.append(("HIGH", rel(path), line(node), f"Possible hard-coded credential in `{target.id}`."))

        if production:
            for match in insecure_http_re.finditer(text):
                ln = text.count("\n", 0, match.start()) + 1
                findings.append(("LOW", rel(path), ln, "Plain HTTP URL in production; verify transport does not carry credentials or seller data."))

    for path, names in top_defs.items():
        for name, lines in names.items():
            if len(lines) > 1:
                findings.append(("MEDIUM", path, lines[-1], f"Top-level `{name}` is defined {len(lines)} times at lines {lines}; later definition shadows earlier code."))

    findings.sort(key=severity_key)
    stats.update(Counter(sev for sev, *_ in findings))
    return findings, dict(stats)


def print_access_diagnostics() -> None:
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    source_lines = source.splitlines(keepends=True)
    tree = ast.parse(source)
    for node in tree.body:
        if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        end_line = int(node.end_lineno or node.lineno)
        segment = "".join(source_lines[node.lineno - 1 : end_line])
        lowered_name = node.name.casefold()
        if (
            node.name == "subscription_access_level"
            or (
                "blocked" in segment
                and any(key in lowered_name for key in ("subscription", "access", "block"))
            )
        ):
            print(
                "ACCESS_DIAGNOSTIC "
                f"function={node.name} line={node.lineno} "
                f"source={' '.join(segment.split())[:1800]}"
            )
        if "trial" in segment.casefold() and (
            "TRIAL_ALLOWED_FEATURES" in segment
            or "Остальные возможности" in segment
            or "после оплаты" in segment.casefold()
            or "qolgan imkoniyat" in segment.casefold()
        ):
            print(
                "TRIAL_RESTRICTION_DIAGNOSTIC "
                f"function={node.name} line={node.lineno} "
                f"source={' '.join(segment.split())[:1400]}"
            )


def run_command(command: list[str]) -> tuple[int, str]:
    proc = subprocess.run(command, cwd=ROOT, text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    output = proc.stdout or ""
    if len(output) > 30000:
        output = output[-30000:]
    return proc.returncode, output


def main() -> None:
    findings, stats = audit()
    compile_rc, compile_out = run_command(["python", "-m", "compileall", "-q", "."])

    for severity, path, lineno, message in findings:
        print(f"AUDIT_FINDING {severity} {path}:{lineno} {message}")
    print_access_diagnostics()

    lines = [
        "# Repository Audit Report",
        "",
        "Generated by `tools/repo_audit.py` on the trial/audit branch.",
        "",
        "## Scope",
        "",
        f"- Python files scanned: **{stats.get('python_files', 0)}**",
        f"- Python lines scanned: **{stats.get('python_lines', 0)}**",
        f"- Production Python files scanned: **{stats.get('production_python_files', 0)}**",
        f"- Production Python lines scanned: **{stats.get('production_python_lines', 0)}**",
        f"- Production static findings: HIGH **{stats.get('HIGH', 0)}**, MEDIUM **{stats.get('MEDIUM', 0)}**, LOW **{stats.get('LOW', 0)}**",
        f"- `compileall`: **{'PASS' if compile_rc == 0 else 'FAIL'}**",
        "",
        "## Production static findings",
        "",
    ]
    if not findings:
        lines.append("No rule-based production findings.")
    else:
        for sev, path, ln, message in findings[:250]:
            lines.append(f"- **{sev}** `{path}:{ln}` — {message}")
        if len(findings) > 250:
            lines.append(f"- … {len(findings) - 250} additional low-priority findings omitted.")

    lines.extend(["", "## Compile output", "", "```text", compile_out.strip() or "(no output)", "```", ""])
    REPORT.write_text("\n".join(lines), encoding="utf-8")
    print(f"audit findings={len(findings)} compile_rc={compile_rc} report={REPORT}")
    if compile_rc:
        raise SystemExit(compile_rc)


if __name__ == "__main__":
    main()
