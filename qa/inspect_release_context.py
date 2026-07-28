from __future__ import annotations

import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
ALLOWED_COPY_SOURCES = {
    "requirements.lock",
    "main.py",
    "db.py",
    "formatters.py",
    "seller_pdf_report.py",
    "seller_reports.py",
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

    for path in ROOT.iterdir():
        name = path.name.lower()
        if name in FORBIDDEN_NAMES or name.endswith(
            (".db", ".sqlite", ".sqlite3", ".log")
        ):
            raise SystemExit(f"Forbidden release-context path: {path.name}")
    print(
        f"release context ok: {len(sources)} allowlisted COPY sources, "
        f"{len(requirements)} locked requirements"
    )


if __name__ == "__main__":
    main()
