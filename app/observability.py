from __future__ import annotations

import asyncio
import json
import logging
import sqlite3
import time
from collections.abc import Awaitable, Callable
from contextvars import ContextVar
from dataclasses import dataclass, field
from datetime import UTC, datetime
from typing import Any

from .security import redact_sensitive

TaskFactory = Callable[[], Awaitable[Any]]
StateCallback = Callable[[str, str, dict[str, Any]], None]


@dataclass
class Progress:
    deadline: float

    def advance(self, sleep: float = 0) -> None:
        self.deadline = time.monotonic() + max(0, sleep) + 900


_progress: ContextVar[Progress | None] = ContextVar("worker_progress", default=None)


async def worker_sleep(seconds: float) -> None:
    progress = _progress.get()
    if progress is not None:
        progress.advance(seconds)
    await asyncio.sleep(seconds)
    if progress is not None:
        progress.advance()


def utc_now_text() -> str:
    return datetime.now(UTC).isoformat(timespec="seconds")


def init_health_table(connection: sqlite3.Connection) -> None:
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS worker_health (
            worker_name TEXT PRIMARY KEY,
            state TEXT NOT NULL,
            restarts INTEGER NOT NULL DEFAULT 0,
            last_started_at TEXT,
            last_healthy_at TEXT,
            last_failed_at TEXT,
            last_error TEXT,
            updated_at TEXT NOT NULL
        )
        """
    )


def persist_worker_state(
    connect: Callable[[], sqlite3.Connection],
    name: str,
    state: str,
    details: dict[str, Any],
) -> None:
    now = utc_now_text()
    with connect() as connection:
        init_health_table(connection)
        current = connection.execute(
            "SELECT restarts FROM worker_health WHERE worker_name = ?",
            (str(name),),
        ).fetchone()
        previous_restarts = int(
            (current["restarts"] if hasattr(current, "keys") else current[0])
            if current
            else 0
        )
        restarts = max(previous_restarts, int(details.get("restarts") or 0))
        connection.execute(
            """
            INSERT INTO worker_health (
                worker_name, state, restarts, last_started_at,
                last_healthy_at, last_failed_at, last_error, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT (worker_name) DO UPDATE SET
                state = excluded.state,
                restarts = excluded.restarts,
                last_started_at = COALESCE(
                    excluded.last_started_at,
                    worker_health.last_started_at
                ),
                last_healthy_at = COALESCE(
                    excluded.last_healthy_at,
                    worker_health.last_healthy_at
                ),
                last_failed_at = COALESCE(
                    excluded.last_failed_at,
                    worker_health.last_failed_at
                ),
                last_error = excluded.last_error,
                updated_at = excluded.updated_at
            """,
            (
                str(name),
                str(state),
                restarts,
                now if state == "starting" else None,
                now if state == "healthy" else None,
                now if state == "failed" else None,
                str(details.get("error") or "")[:800] or None,
                now,
            ),
        )
        connection.commit()


@dataclass
class BackgroundSupervisor:
    state_callback: StateCallback | None = None
    logger: logging.Logger = field(default_factory=lambda: logging.getLogger(__name__))
    min_backoff: float = 1.0
    max_backoff: float = 300.0
    heartbeat_interval: float = 60.0
    tasks: dict[str, asyncio.Task[Any]] = field(default_factory=dict)
    stopping: bool = False

    def _state(self, name: str, state: str, **details: Any) -> None:
        payload = {"state": state, **details}
        self.logger.info(
            json.dumps(
                {"event": "worker_state", "worker": name, **payload},
                ensure_ascii=False,
                sort_keys=True,
            )
        )
        if self.state_callback is not None:
            try:
                self.state_callback(name, state, payload)
            except Exception:
                self.logger.exception("Worker health persistence failed name=%s", name)

    async def _run(self, name: str, factory: TaskFactory) -> None:
        restarts = 0
        while not self.stopping:
            self._state(name, "starting", restarts=restarts)
            started = time.monotonic()
            heartbeat: asyncio.Task[Any] | None = None
            token = _progress.set(Progress(started + 900))
            try:
                self._state(name, "healthy", restarts=restarts)
                heartbeat = asyncio.create_task(
                    self._heartbeat(name, restarts),
                    name=f"heartbeat:{name}",
                )
                await factory()
                if self.stopping:
                    break
                raise RuntimeError("worker returned unexpectedly")
            except asyncio.CancelledError:
                self._state(name, "stopped", restarts=restarts)
                raise
            # A supervisor is the final resilience boundary for arbitrary
            # worker implementations; cancellation is handled separately.
            except Exception as error:  # noqa: BLE001
                if heartbeat is not None:
                    heartbeat.cancel()
                    await asyncio.gather(heartbeat, return_exceptions=True)
                    heartbeat = None
                restarts += 1
                safe_error = redact_sensitive(
                    f"{type(error).__name__}: {error}",
                    limit=600,
                )
                self._state(
                    name,
                    "failed",
                    restarts=restarts,
                    error=safe_error,
                )
                self.logger.error(
                    "Background worker failed name=%s restart=%s error=%s",
                    name,
                    restarts,
                    safe_error,
                )
                lived = time.monotonic() - started
                if lived >= 300:
                    restarts = 1
                delay = min(
                    self.max_backoff,
                    self.min_backoff * (2 ** min(restarts - 1, 8)),
                )
                self._state(name, "delayed", restarts=restarts, retry_in=delay)
                await asyncio.sleep(delay)
            finally:
                _progress.reset(token)
                if heartbeat is not None:
                    heartbeat.cancel()
                    await asyncio.gather(heartbeat, return_exceptions=True)

    async def _heartbeat(self, name: str, restarts: int) -> None:
        interval = max(10.0, float(self.heartbeat_interval))
        while not self.stopping:
            await asyncio.sleep(interval)
            progress = _progress.get()
            if progress is not None and time.monotonic() > progress.deadline:
                self._state(name, "stalled", restarts=restarts, error="No loop checkpoint for 900s")
            else:
                self._state(name, "healthy", restarts=restarts)

    def start(self, name: str, factory: TaskFactory) -> asyncio.Task[Any]:
        if name in self.tasks and not self.tasks[name].done():
            raise RuntimeError(f"Worker already running: {name}")
        task = asyncio.create_task(self._run(name, factory), name=f"supervisor:{name}")
        self.tasks[name] = task
        return task

    async def shutdown(self) -> None:
        self.stopping = True
        tasks = list(self.tasks.values())
        for task in tasks:
            task.cancel()
        if tasks:
            await asyncio.gather(*tasks, return_exceptions=True)
        self.tasks.clear()
