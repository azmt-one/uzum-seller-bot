"""Remove unused ImageMath in isolated build environments until a fixed wheel exists."""
from importlib.metadata import version
from importlib.util import find_spec
from pathlib import Path


def check() -> None:
    if version("Pillow") != "13.0.0" or find_spec("PIL._imagingmath") is not None:
        raise RuntimeError("Review Pillow mitigation before release")


def remove_imagingmath() -> None:
    spec = find_spec("PIL._imagingmath")
    if version("Pillow") != "13.0.0" or not spec or not spec.origin:
        raise SystemExit("Unexpected Pillow build")
    binary = Path(spec.origin)
    if binary.parent.name != "PIL" or not binary.name.startswith("_imagingmath.") or binary.suffix != ".so":
        raise SystemExit("Unexpected Pillow extension path")
    binary.unlink()
    check()


if __name__ == "__main__":
    remove_imagingmath()
