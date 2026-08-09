from __future__ import annotations

import os
import sqlite3
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

LATEST_MIGRATION = 3405
DEFAULT_REQUIRED_WORKERS = {
    "order_watch",
    "low_stock_watch",
    "out_of_stock_watch",
    "sales_watch",
    "loss_defect_watch",
    "fbo_acceptance_watch",
    "logistics_reminder_watch",
    "daily_report",
    "demo_lifecycle",
    "reviews_watch",
    "broadcast_campaign",
}


def _env_int(name: str, default: int, minimum: int, maximum: int) -> int:
    """Read a bounded integer env value without making healthcheck crash."""

    raw = str(os.getenv(name, default)).strip()
    try:
        value = int(raw)
    except (TypeError, ValueError):
        value = default
    return max(minimum, min(maximum, value))


def _timestamp(value: object) -> datetime | None:
    try:
        parsed = datetime.fromisoformat(str(value or "").replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def main() -> int:
    database_path = Path(os.getenv("DB_PATH", "/app/data/bot.db"))
    if not database_path.is_file():
        return 1
    try:
        connection = sqlite3.connect(
            f"file:{database_path}?mode=ro",
            uri=True,
            timeout=3,
        )
        try:
            result = connection.execute("PRAGMA quick_check").fetchone()
            migrations = {
                int(row[0])
                for row in connection.execute(
                    """
                    SELECT version
                    FROM schema_migrations
                    WHERE version BETWEEN 3401 AND ?
                    """,
                    (LATEST_MIGRATION,),
                ).fetchall()
            }
            worker_rows = connection.execute(
                """
                SELECT worker_name, state, updated_at
                FROM worker_health
                """
            ).fetchall()
        finally:
            connection.close()
    except (OSError, sqlite3.Error):
        return 1
    if not result or result[0] != "ok":
        return 1
    if migrations != set(range(3401, LATEST_MIGRATION + 1)):
        return 1
    required = {
        value.strip()
        for value in os.getenv(
            "HEALTH_REQUIRED_WORKERS",
            ",".join(sorted(DEFAULT_REQUIRED_WORKERS)),
        ).split(",")
        if value.strip()
    }
    workers = {
        str(row[0]): (str(row[1]), _timestamp(row[2]))
        for row in worker_rows
    }
    now = datetime.now(timezone.utc)
    max_age = timedelta(
        seconds=_env_int(
            "HEALTH_WORKER_MAX_AGE_SECONDS",
            300,
            60,
            86_400,
        )
    )
    for name in required:
        state, updated_at = workers.get(name, ("missing", None))
        if state != "healthy" or updated_at is None or now - updated_at > max_age:
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
