"""Import only Docker COPY contents with real dependencies and no network.

The usual stub tests run from the complete repository; they cannot detect a
missing runtime file in the Docker allowlist. This gate deliberately can.
"""
from __future__ import annotations

import os
import shlex
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
PROBE = r'''
import asyncio
import builtins
import dis
import socket
import sys
import types
from pathlib import Path

def no_network(*args, **kwargs):
    raise AssertionError("packaged import attempted network access")

socket.socket.connect = no_network
socket.create_connection = no_network
import aiogram
import httpx
import main
import run_bot
import admin_loss_diagnostics
import loss_history
import seller_reports_legacy

assert "qa/stubs" not in aiogram.__file__
assert "qa/stubs" not in httpx.__file__
for module in (admin_loss_diagnostics, loss_history):
    assert Path(module.__file__).name == "__init__.py", module.__file__
    assert Path(module.__file__).parent.parent == Path.cwd()
run_bot.install_fsm_navigation_runtime(main)
assert callable(main.main)
assert main.dp.message.handlers
missing = set()
def check_code(code, namespace, module_name):
    for instruction in dis.get_instructions(code):
        if (instruction.opname == "LOAD_GLOBAL" and instruction.argval not in namespace
                and not hasattr(builtins, instruction.argval)):
            missing.add(f"{module_name}:{code.co_name}:{instruction.argval}")
    for child in code.co_consts:
        if isinstance(child, types.CodeType):
            check_code(child, namespace, module_name)

for name, module in list(sys.modules.items()):
    filename = getattr(module, "__file__", None)
    if not filename or not Path(filename).is_relative_to(Path.cwd()):
        continue
    for value in list(vars(module).values()):
        if isinstance(value, types.FunctionType):
            check_code(value.__code__, value.__globals__, name)
assert not missing, sorted(missing)
for font in main._fbo_pdf_font_paths():
    assert font.is_file(), font
asyncio.run(main.bot.session.close())
print("packaged import ok: real dependencies, patched loss packages, handlers, PDF fonts; no network")
'''


def main() -> None:
    with tempfile.TemporaryDirectory(prefix="sellerpro-package-smoke-") as temporary:
        stage = Path(temporary) / "app"
        stage.mkdir()
        for line in (ROOT / "Dockerfile").read_text().replace("\\\n", " ").splitlines():
            if not line.strip().startswith("COPY "):
                continue
            tokens = [token for token in shlex.split(line)[1:] if not token.startswith("--")]
            sources, destination = tokens[:-1], tokens[-1]
            if not destination.startswith("/app/"):
                raise AssertionError(f"Unrecognized runtime destination: {destination}")
            target = stage / destination.removeprefix("/app/")
            for source in sources:
                path = ROOT / source
                if path.is_dir():
                    shutil.copytree(path, target, dirs_exist_ok=True,
                                    ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
                else:
                    output = target / path.name if destination.endswith("/") else target
                    output.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(path, output)
        environment = {key: value for key, value in os.environ.items()
                       if key in {"PATH", "LANG", "LC_ALL", "SYSTEMROOT"}}
        environment.update({
            "TELEGRAM_BOT_TOKEN": "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
            "ENCRYPTION_KEY": "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA=",
            "DB_PATH": str(Path(temporary) / "smoke.db"),
            "PYTHONDONTWRITEBYTECODE": "1",
        })
        subprocess.run([sys.executable, "-c", PROBE], cwd=stage, env=environment,
                       check=True, timeout=60)


if __name__ == "__main__":
    main()
