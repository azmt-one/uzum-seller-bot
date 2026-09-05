"""Build a clean, deterministic BotHost ZIP outside the source tree."""
from __future__ import annotations

import argparse
import hashlib
import stat
import zipfile
from pathlib import Path

from verify_release_manifest import MANIFEST_PATH, ROOT, main as verify_manifest, release_files


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    output = args.output.resolve()
    if output.is_relative_to(ROOT):
        raise SystemExit("Release archive must be outside the source tree")
    verify_manifest()
    files = sorted([*release_files(), MANIFEST_PATH])
    for path in files:
        relative = path.relative_to(ROOT)
        if path.is_symlink() or any(part in {"data", "backup", "backups"} for part in relative.parts):
            raise SystemExit(f"Unsafe release path: {relative}")
        if (path.name.startswith(".env") and path.name != ".env.example"
                or path.suffix in {".db", ".sqlite", ".sqlite3", ".log", ".zip", ".pyc"}
                or ".db-" in path.name):
            raise SystemExit(f"Private/generated file in release: {relative}")
    with zipfile.ZipFile(output, "x", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        for path in files:
            entry = zipfile.ZipInfo(path.relative_to(ROOT).as_posix(), (2026, 9, 5, 0, 0, 0))
            entry.compress_type = zipfile.ZIP_DEFLATED
            mode = 0o755 if path.stat().st_mode & stat.S_IXUSR else 0o644
            entry.external_attr = (stat.S_IFREG | mode) << 16
            archive.writestr(entry, path.read_bytes())
    with zipfile.ZipFile(output) as archive:
        if archive.testzip() is not None:
            raise SystemExit("ZIP CRC verification failed")
    print(f"release ZIP ok: {len(files)} files, {output.stat().st_size} bytes")
    print(f"SHA256 {hashlib.sha256(output.read_bytes()).hexdigest()}")
    print(output)


if __name__ == "__main__":
    main()
