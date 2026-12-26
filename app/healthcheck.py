from __future__ import annotations

import os
import sqlite3
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from .database_config import database_path as configured_database_path

LATEST_MIGRATION = 3406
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


def _timestamp(value: object) -> datetime | None:
    try:
        parsed = datetime.fromisoformat(str(value or "").replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def main() -> int:
    database_path = Path(configured_database_path()).resolve()
    if not database_path.is_file():
        return 1
    try:
        connection = sqlite3.connect(
            f"{database_path.as_uri()}?mode=ro",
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
            manager_active = bool(connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='fbo_cabinet_session'"
            ).fetchone() and connection.execute(
                "SELECT 1 FROM fbo_cabinet_session WHERE id=1"
            ).fetchone())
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
    if "HEALTH_REQUIRED_WORKERS" not in os.environ:
        if os.getenv("FBO_BOOKING_ENABLED", "0").strip().lower() in {"1", "true", "yes", "on", "да"}:
            required.add("fbo_slot_watch")
        if manager_active:
            required.add("manager_session_watch")
    workers = {
        str(row[0]): (str(row[1]), _timestamp(row[2]))
        for row in worker_rows
    }
    now = datetime.now(timezone.utc)
    max_age = timedelta(
        seconds=max(
            60,
            int(os.getenv("HEALTH_WORKER_MAX_AGE_SECONDS", "300") or "300"),
        )
    )
    for name in required:
        state, updated_at = workers.get(name, ("missing", None))
        if state != "healthy" or updated_at is None or now - updated_at > max_age:
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
