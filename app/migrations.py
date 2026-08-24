from __future__ import annotations

import sqlite3
import threading
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from datetime import datetime, timezone
from functools import wraps
from typing import Any

MigrationBody = Callable[[sqlite3.Connection], None]


def schema_once(function: Callable[..., Any]) -> Callable[..., Any]:
    """Run a schema initializer once per process and retry after failures."""

    completed = False
    lock = threading.Lock()

    @wraps(function)
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        nonlocal completed
        if completed:
            return None
        with lock:
            if completed:
                return None
            result = function(*args, **kwargs)
            completed = True
            return result

    return wrapper


def utc_now_text() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


@dataclass(frozen=True)
class Migration:
    version: int
    name: str
    apply: MigrationBody


def ensure_migration_table(connection: sqlite3.Connection) -> None:
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS schema_migrations (
            version INTEGER PRIMARY KEY,
            name TEXT NOT NULL,
            applied_at TEXT NOT NULL
        )
        """
    )


def apply_migrations(
    connection: sqlite3.Connection,
    migrations: Iterable[Migration],
) -> list[int]:
    """Apply every migration once inside an immediate transaction."""

    ensure_migration_table(connection)
    applied = {
        int(row[0])
        for row in connection.execute(
            "SELECT version FROM schema_migrations"
        ).fetchall()
    }
    completed: list[int] = []
    for migration in sorted(migrations, key=lambda item: item.version):
        if migration.version in applied:
            continue
        connection.execute("BEGIN IMMEDIATE")
        try:
            migration.apply(connection)
            connection.execute(
                """
                INSERT INTO schema_migrations (version, name, applied_at)
                VALUES (?, ?, ?)
                """,
                (migration.version, migration.name, utc_now_text()),
            )
            connection.commit()
        except Exception:
            connection.rollback()
            raise
        completed.append(migration.version)
        applied.add(migration.version)
    return completed
