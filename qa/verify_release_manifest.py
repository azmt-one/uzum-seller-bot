from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
MANIFEST_PATH = ROOT / "RELEASE_MANIFEST.json"
EXCLUDED_DIRECTORIES = {
    ".git",
    ".pytest_cache",
    ".ruff_cache",
    "__pycache__",
}


def release_files() -> list[Path]:
    result: list[Path] = []
    for path in ROOT.rglob("*"):
        if not path.is_file():
            continue
        relative = path.relative_to(ROOT)
        if path == MANIFEST_PATH:
            continue
        if any(part in EXCLUDED_DIRECTORIES for part in relative.parts):
            continue
        if path.suffix == ".pyc":
            continue
        result.append(path)
    return sorted(result, key=lambda item: item.relative_to(ROOT).as_posix())


def source_tree_sha256() -> str:
    aggregate = hashlib.sha256()
    for path in release_files():
        relative = path.relative_to(ROOT).as_posix()
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        aggregate.update(f"{digest}  ./{relative}\n".encode("utf-8"))
    return aggregate.hexdigest()


def main() -> None:
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    expected_source = str(manifest.get("source_revision") or "")
    actual_source = f"tree-sha256:{source_tree_sha256()}"
    if expected_source != actual_source:
        # Surface the exact value as a GitHub annotation so release-manifest
        # updates remain auditable even when raw Actions logs are unavailable.
        print(
            "::error title=Release source hash mismatch::"
            f"expected {expected_source}, got {actual_source}"
        )
        raise SystemExit(
            "Release source hash mismatch: "
            f"expected {expected_source}, got {actual_source}"
        )

    lock_path = ROOT / "requirements.lock"
    actual_lock = hashlib.sha256(lock_path.read_bytes()).hexdigest()
    if manifest.get("requirements_lock_sha256") != actual_lock:
        raise SystemExit("requirements.lock does not match release manifest")

    main_source = (ROOT / "main.py").read_text(encoding="utf-8")
    version_match = re.search(
        r'^PREMIUM_RELEASE_VERSION\s*=\s*"([^"]+)"',
        main_source,
        re.MULTILINE,
    )
    if (
        version_match is None
        or version_match.group(1) != manifest.get("release_version")
    ):
        raise SystemExit("main.py release version does not match manifest")

    docker_first_line = (
        (ROOT / "Dockerfile")
        .read_text(encoding="utf-8")
        .splitlines()[0]
        .removeprefix("FROM ")
        .strip()
    )
    if docker_first_line != manifest.get("container_base"):
        raise SystemExit("Docker base image does not match release manifest")

    print(
        "release manifest ok: "
        f"{len(release_files())} files, {actual_source}"
    )


if __name__ == "__main__":
    main()
