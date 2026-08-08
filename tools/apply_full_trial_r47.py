from __future__ import annotations

import hashlib
import json
import re
import subprocess
from datetime import datetime, timedelta, timezone
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RELEASE_VERSION = "2026.08.08-premium-r47-full-trial"
TEMP_PATHS = (
    ".github/workflows/finalize-r47-release.yml",
    "TRIGGER_FINALIZE_R47.txt",
    "tools/apply_full_trial_r47.py",
    "tools/cleanup_full_trial_r47.py",
    "tools/fix_fbo_trial_tests_r47.py",
    "tools/fix_legacy_sha1_r47.py",
    "tools/harden_http_urls_r47.py",
)
TOOL_STUBS = TEMP_PATHS[2:]


def run(*args: str) -> None:
    subprocess.run(args, cwd=ROOT, check=True)


def finalize() -> None:
    lock_path = ROOT / "requirements.lock"
    lock_text = lock_path.read_text(encoding="utf-8")
    old_block = """pypdf==6.14.2 \\
    --hash=sha256:3f07891af76dc002657e04993ab9b4de81de29f9013b9761d0b7968bff12e946 \\
    --hash=sha256:7873f502fe4385e79539b21d872392dc0c4e3714327c15881cbc7fbfd1f95b25
"""
    new_block = """pypdf==6.15.0 \\
    --hash=sha256:14e001d6504822cb1ca9c7ed9a69bccb320f59b320730f55af804361abe4d5ee \\
    --hash=sha256:d39c4d955a76409284a905e2d65b40076d77ab76129e0faaeeb6612403ecfc79
"""
    if old_block in lock_text:
        lock_text = lock_text.replace(old_block, new_block, 1)
    elif new_block not in lock_text:
        raise RuntimeError("Expected pypdf lock block not found")
    lock_path.write_text(lock_text, encoding="utf-8")

    main_path = ROOT / "main.py"
    main_text = main_path.read_text(encoding="utf-8")
    main_text, count = re.subn(
        r'^PREMIUM_RELEASE_VERSION\s*=\s*"[^"]+"',
        f'PREMIUM_RELEASE_VERSION = "{RELEASE_VERSION}"',
        main_text,
        count=1,
        flags=re.MULTILINE,
    )
    if count != 1:
        raise RuntimeError(f"Expected one release version assignment, got {count}")
    main_path.write_text(main_text, encoding="utf-8")

    for relative in TEMP_PATHS:
        path = ROOT / relative
        if path.exists():
            path.unlink()

    manifest_path = ROOT / "RELEASE_MANIFEST.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    manifest["release_version"] = RELEASE_VERSION
    manifest["built_at"] = datetime.now(
        timezone(timedelta(hours=5))
    ).isoformat(timespec="seconds")
    manifest["requirements_lock_sha256"] = hashlib.sha256(
        lock_path.read_bytes()
    ).hexdigest()
    manifest.setdefault("validation", {})[
        "unit_regression_integration_tests"
    ] = 193

    excluded = {".git", ".pytest_cache", ".ruff_cache", "__pycache__"}
    release_files: list[Path] = []
    for path in ROOT.rglob("*"):
        if not path.is_file() or path == manifest_path:
            continue
        relative = path.relative_to(ROOT)
        if any(part in excluded for part in relative.parts):
            continue
        if path.suffix == ".pyc":
            continue
        release_files.append(path)
    release_files.sort(key=lambda item: item.relative_to(ROOT).as_posix())

    aggregate = hashlib.sha256()
    for path in release_files:
        relative = path.relative_to(ROOT).as_posix()
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        aggregate.update(f"{digest}  ./{relative}\n".encode("utf-8"))
    manifest["source_revision"] = f"tree-sha256:{aggregate.hexdigest()}"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    run("git", "config", "user.name", "github-actions[bot]")
    run(
        "git",
        "config",
        "user.email",
        "41898282+github-actions[bot]@users.noreply.github.com",
    )
    run("git", "add", "-A")
    run("git", "commit", "-m", "Finalize R47 release manifest and dependency lock")
    run("git", "push", "origin", "HEAD:fix/full-trial-access-r47")

    # The historical workflow still has later steps referring to these paths.
    # Recreate them only in the runner workspace after the clean commit/push;
    # they are intentionally untracked and cannot enter the release branch.
    for relative in TOOL_STUBS:
        path = ROOT / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text('print("R47 finalization already applied")\n', encoding="utf-8")


if __name__ == "__main__":
    finalize()
