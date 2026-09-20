"""Read-only Bothost diagnostics. No main import, migrations, tokens or HTTP.

Run: python -m app.preflight [--db /path/to/bot.db]
This checks storage evidence, not Uzum availability or release readiness.
"""
from __future__ import annotations

import argparse
import json
import sqlite3
import time
from contextlib import closing
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .database_config import database_path


def inspect_database(path: str | Path) -> dict[str, Any]:
    target = Path(path).resolve()
    result: dict[str, Any] = {"database_path": str(target), "read_only": True}
    if not target.is_file():
        return {**result, "status": "missing"}
    result["database_bytes"] = target.stat().st_size
    deadline = time.monotonic() + 5
    try:
        with closing(sqlite3.connect(f"{target.as_uri()}?mode=ro", uri=True, timeout=3)) as connection:
            connection.execute("PRAGMA query_only=ON")
            connection.set_progress_handler(lambda: int(time.monotonic() > deadline), 1000)
            integrity = connection.execute("PRAGMA quick_check").fetchone()
            result["status"] = "ok" if integrity and integrity[0] == "ok" else "integrity_failed"
            tables = {row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            counts = {"users": "SELECT COUNT(*) FROM users",
                      "shops": "SELECT COUNT(*) FROM shops",
                      "subscriptions": "SELECT COUNT(*) FROM subscriptions"}
            for name, query in counts.items():
                if name in tables:
                    result[f"{name}_count"] = connection.execute(query).fetchone()[0]
            if "schema_migrations" in tables:
                result["migrations"] = [row[0] for row in connection.execute("SELECT version FROM schema_migrations ORDER BY version")]
            if "notification_outbox" in tables:
                result["outbox"] = dict(connection.execute("SELECT status, COUNT(*) FROM notification_outbox GROUP BY status"))
            if "shop_connection_modes" in tables:
                result["connection_modes"] = dict(connection.execute("SELECT mode, COUNT(*) FROM shop_connection_modes GROUP BY mode"))
            if "worker_health" in tables:
                now = datetime.now(timezone.utc)
                workers = []
                for name, state, updated in connection.execute("SELECT worker_name, state, updated_at FROM worker_health"):
                    try:
                        stamp = datetime.fromisoformat(str(updated).replace("Z", "+00:00"))
                        age = (now - stamp.replace(tzinfo=stamp.tzinfo or timezone.utc)).total_seconds()
                    except (TypeError, ValueError):
                        age = None
                    workers.append({"worker": name, "state": state, "age_seconds": age})
                result["workers"] = workers
    except (OSError, sqlite3.Error) as error:
        # Error type is enough: never include raw SQLite records or error text.
        result.update(status="unavailable", error_type=type(error).__name__)
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--db", default=database_path())
    result = inspect_database(parser.parse_args().db)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["status"] == "ok" else 1


if __name__ == "__main__":
    raise SystemExit(main())
