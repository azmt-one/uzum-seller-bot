from __future__ import annotations

import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
ALLOWED_COPY_SOURCES = {
    "requirements.lock",
    "app/pillow_runtime.py",
    "main.py",
    "run_bot.py",
    "db.py",
    "formatters.py",
    "loss_history.py",
    "loss_monitoring.py",
    "review_auto_reply.py",
    "seller_pdf_report.py",
    "seller_reports.py",
    "seller_reports_legacy.py",
    "admin_loss_diagnostics.py",
    "admin_loss_source_probe.py",
    "admin_loss_diagnostics",
    "loss_history",
    "subscription_automation.py",
    "uzum_cabinet.py",
    "uzum_client.py",
    "uzum_finance.py",
    "uzum_reviews.py",
    "app",
}
FORBIDDEN_NAMES = {
    ".env",
    "bot.db",
    "data",
    "backup",
    "backups",
}
ACTION_SHA = re.compile(r"^[0-9a-f]{40}$")
REQUIRED_TOOL_PINS = {
    "pip==26.1.2",
    "pip-audit==2.10.1",
    "bandit==1.9.4",
    "ruff==0.16.0",
    "pytest==9.1.1",
    "pyright@1.1.411",
}
FORBIDDEN_BOTHOST_RUNTIME_NAMES = {
    "package.json",
}
FORBIDDEN_BOTHOST_RUNTIME_SUFFIXES = {
    ".cjs",
    ".js",
    ".mjs",
}


def docker_copy_sources(dockerfile: str) -> set[str]:
    sources: set[str] = set()
    logical = dockerfile.replace("\\\n", " ")
    for raw in logical.splitlines():
        line = raw.strip()
        if not line.startswith("COPY "):
            continue
        tokens = line.split()
        values = [token for token in tokens[1:] if not token.startswith("--")]
        sources.update(values[:-1])
    return sources


def pinned_actions(workflow: str) -> list[str]:
    actions: list[str] = []
    unpinned: list[str] = []
    for raw in workflow.splitlines():
        line = raw.strip()
        if not line.startswith(("uses:", "- uses:")):
            continue
        target = line.split("uses:", 1)[1].strip().split(maxsplit=1)[0]
        if "@" not in target:
            unpinned.append(target)
            continue
        action, revision = target.rsplit("@", 1)
        actions.append(action)
        if ACTION_SHA.fullmatch(revision) is None:
            unpinned.append(target)
    if unpinned:
        raise SystemExit(
            "GitHub Actions must be pinned to full commit SHAs: "
            + ", ".join(unpinned)
        )
    return actions


def main() -> None:
    dockerfile = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    sources = docker_copy_sources(dockerfile)
    unexpected = sorted(sources - ALLOWED_COPY_SOURCES)
    if unexpected:
        raise SystemExit("Docker copies unexpected paths: " + ", ".join(unexpected))
    if "COPY . ." in dockerfile or "ADD . " in dockerfile:
        raise SystemExit("Broad Docker build-context copy is forbidden")
    if "--require-hashes" not in dockerfile:
        raise SystemExit("Docker runtime dependencies are not hash-locked")

    lock = (ROOT / "requirements.lock").read_text(encoding="utf-8")
    requirements = [
        line
        for line in lock.splitlines()
        if line and not line.startswith((" ", "#"))
    ]
    if not requirements or any("--hash=sha256:" not in block for block in re.split(r"\n(?=[A-Za-z0-9])", lock)[1:]):
        raise SystemExit("requirements.lock contains an unhashed dependency")

    workflow = (ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8")
    actions = pinned_actions(workflow)
    missing_pins = sorted(
        pin for pin in REQUIRED_TOOL_PINS if pin not in workflow
    )
    if missing_pins:
        raise SystemExit(
            "CI tools must use explicit versions: " + ", ".join(missing_pins)
        )

    for path in ROOT.iterdir():
        name = path.name.lower()
        if name in FORBIDDEN_NAMES or name.endswith(
            (".db", ".sqlite", ".sqlite3", ".log")
        ):
            raise SystemExit(f"Forbidden release-context path: {path.name}")

    runtime_markers = sorted(
        path.relative_to(ROOT).as_posix()
        for path in ROOT.rglob("*")
        if path.is_file()
        and (
            path.name.lower() in FORBIDDEN_BOTHOST_RUNTIME_NAMES
            or path.suffix.lower() in FORBIDDEN_BOTHOST_RUNTIME_SUFFIXES
        )
    )
    if runtime_markers:
        raise SystemExit(
            "Node runtime marker can confuse BotHost entrypoint detection: "
            + ", ".join(runtime_markers)
        )
    print(
        f"release context ok: {len(sources)} allowlisted COPY sources, "
        f"{len(requirements)} locked requirements, "
        f"{len(actions)} SHA-pinned Actions"
    )


if __name__ == "__main__":
    main()
