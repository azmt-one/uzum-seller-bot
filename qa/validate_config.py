from __future__ import annotations

import argparse
import ast
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
EXTRA_KEYS = {
    "OWNER_IDS",
    "OWNER_TELEGRAM_ID",
    "OWNER_ID",
    "SECURITY_IDS",
    "BILLING_IDS",
    "OPERATIONS_IDS",
    "MANAGER_IDS",
    "ADMIN_IDS",
    "SUPPORT_IDS",
}


def source_keys() -> set[str]:
    result = set(EXTRA_KEYS)
    paths = [
        ROOT / "main.py",
        ROOT / "db.py",
        ROOT / "uzum_cabinet.py",
        *sorted((ROOT / "app").glob("*.py")),
    ]
    for path in paths:
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if (
                isinstance(node, ast.Call)
                and isinstance(node.func, ast.Attribute)
                and isinstance(node.func.value, ast.Name)
                and node.func.value.id == "os"
                and node.func.attr == "getenv"
                and node.args
                and isinstance(node.args[0], ast.Constant)
                and isinstance(node.args[0].value, str)
            ):
                result.add(node.args[0].value)
    return result


def parse_example(path: Path) -> dict[str, str]:
    result: dict[str, str] = {}
    for number, raw in enumerate(
        path.read_text(encoding="utf-8").splitlines(),
        start=1,
    ):
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        if "=" not in line:
            raise SystemExit(f"{path}:{number}: expected KEY=value")
        key, value = line.split("=", 1)
        if key in result:
            raise SystemExit(f"{path}:{number}: duplicate {key}")
        result[key] = value
    return result


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--schema", required=True)
    parser.add_argument("--example", required=True)
    args = parser.parse_args()
    schema = json.loads(Path(args.schema).read_text(encoding="utf-8"))
    properties = set(schema.get("properties") or {})
    missing = sorted(source_keys() - properties)
    if missing:
        raise SystemExit("Undocumented environment variables: " + ", ".join(missing))
    example = parse_example(Path(args.example))
    unknown = sorted(set(example) - properties)
    if unknown:
        raise SystemExit("Unknown example variables: " + ", ".join(unknown))
    missing_required = sorted(set(schema.get("required") or ()) - set(example))
    if missing_required:
        raise SystemExit("Missing canonical variables: " + ", ".join(missing_required))
    sensitive = set(schema.get("x-sensitive") or ())
    populated_secrets = sorted(
        key for key, value in example.items() if key in sensitive and value
    )
    if populated_secrets:
        raise SystemExit(
            "Secrets must be blank in .env.example: "
            + ", ".join(populated_secrets)
        )
    if example.get("FBO_BOOKING_LIVE_ENABLED") != "0":
        raise SystemExit("Live FBO booking must default to 0")
    if example.get("FBO_RESCHEDULE_ENABLED") != "0":
        raise SystemExit("Live FBO rescheduling must default to 0")
    print(
        f"configuration ok: {len(properties)} documented, "
        f"{len(example)} canonical examples"
    )


if __name__ == "__main__":
    main()
