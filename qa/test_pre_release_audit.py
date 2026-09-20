"""Keep real-dependency regressions in the ordinary pytest release gate."""
import os
import subprocess
import sys
from pathlib import Path


def test_real_dependency_pre_release_integration():
    root = Path(__file__).resolve().parents[1]
    environment = {key: value for key, value in os.environ.items()
                   if key in {"PATH", "LANG", "LC_ALL", "SYSTEMROOT"}}
    environment["PYTHONPATH"] = str(root)
    result = subprocess.run(
        [sys.executable, str(root / "qa/pre_release_integration.py")],
        cwd=root, env=environment, capture_output=True, text=True, timeout=90, check=False,
    )
    assert result.returncode == 0, result.stdout + result.stderr


def test_real_startup_with_clean_and_existing_database():
    root = Path(__file__).resolve().parents[1]
    result = subprocess.run(
        [sys.executable, str(root / "qa/startup_reopen_smoke.py")],
        cwd=root, capture_output=True, text=True, timeout=120, check=False,
    )
    assert result.returncode == 0, result.stdout + result.stderr
