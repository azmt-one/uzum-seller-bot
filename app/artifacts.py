from __future__ import annotations

import os
import re
import tempfile
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

_SAFE_NAME = re.compile(r"[^A-Za-z0-9_.-]+")


def safe_public_filename(value: str, *, fallback: str = "artifact") -> str:
    """Return a short filename that cannot escape its private workspace."""

    name = Path(str(value or "")).name
    name = _SAFE_NAME.sub("_", name).strip("._")
    if not name:
        name = fallback
    return name[:180]


@contextmanager
def private_artifact_workspace(
    *,
    telegram_id: int,
    shop_id: int | None,
    purpose: str,
) -> Iterator[Path]:
    """Create a request-scoped, mode-0700 temporary directory.

    The random directory component prevents two simultaneous report requests
    from ever sharing a path.  ``TemporaryDirectory`` removes every generated
    file on normal completion and on exceptions.
    """

    safe_purpose = safe_public_filename(purpose, fallback="artifact")
    prefix = f"sellerpro_{int(telegram_id)}_{int(shop_id or 0)}_{safe_purpose}_"
    with tempfile.TemporaryDirectory(prefix=prefix) as raw:
        root = Path(raw)
        try:
            root.chmod(0o700)
        except OSError:
            pass
        yield root


def artifact_path(workspace: Path, public_name: str) -> Path:
    """Resolve an artifact path inside ``workspace`` and reserve mode 0600."""

    root = Path(workspace).resolve()
    target = root / safe_public_filename(public_name)
    resolved_parent = target.parent.resolve()
    if resolved_parent != root:
        raise ValueError("Artifact path escaped its private workspace")
    descriptor = os.open(
        target,
        os.O_WRONLY | os.O_CREAT | os.O_EXCL,
        0o600,
    )
    os.close(descriptor)
    return target


def enforce_private_file(path: str | Path) -> Path:
    target = Path(path)
    try:
        target.chmod(0o600)
    except OSError:
        pass
    return target

