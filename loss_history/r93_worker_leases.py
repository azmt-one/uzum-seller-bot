from __future__ import annotations

"""R93 cross-process singleton leases for supervised background workers.

Several legacy watchers send Telegram messages directly and persist their
snapshot only after a successful send. A second application process sharing the
same SQLite database can therefore read the same previous snapshot and send the
same change before either process stores the new one.

R93 keeps one active instance of each ``BackgroundSupervisor`` worker by a short
renewable SQLite lease. Standby processes do not execute the worker factory but
can take over automatically after the leader disappears and its lease expires.
The lease is advisory only for background workers; foreground bot handlers are
not blocked by it.
"""

import asyncio
import logging
import sys
import uuid
from typing import Any, Awaitable, Callable

from app.observability import BackgroundSupervisor

POLICY_VERSION = 93
LEASE_SECONDS = 150.0
HEARTBEAT_SECONDS = 45.0
STANDBY_RECHECK_SECONDS = 15.0
PROCESS_TOKEN = uuid.uuid4().hex
LOGGER = logging.getLogger("workers.lease.r93")

_INSTALLED = False
_TABLE_READY: set[int] = set()


def _runtime_module() -> Any | None:
    for module_name in ("__main__", "main"):
        module = sys.modules.get(module_name)
        if module is not None and hasattr(module, "db") and hasattr(module, "_utc_now"):
            return module
    return None


def _now_epoch(module: Any) -> float:
    return float(module._utc_now().timestamp())


def ensure_worker_lease_table(module: Any) -> None:
    db_key = id(module.db)
    if db_key in _TABLE_READY:
        return
    with module.db.connect() as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS worker_process_lease (
                worker_name TEXT PRIMARY KEY,
                owner_token TEXT NOT NULL,
                expires_at REAL NOT NULL,
                updated_at REAL NOT NULL
            )
            """
        )
        connection.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_worker_process_lease_expiry
            ON worker_process_lease (expires_at, worker_name)
            """
        )
        connection.commit()
    _TABLE_READY.add(db_key)


def acquire_worker_lease(
    module: Any,
    worker_name: str,
    *,
    owner_token: str = PROCESS_TOKEN,
    lease_seconds: float = LEASE_SECONDS,
) -> bool:
    """Atomically acquire an expired/free worker lease."""

    ensure_worker_lease_table(module)
    now = _now_epoch(module)
    expires = now + max(30.0, float(lease_seconds))
    with module.db.connect() as connection:
        connection.execute("BEGIN IMMEDIATE")
        row = connection.execute(
            """
            SELECT owner_token, expires_at
            FROM worker_process_lease
            WHERE worker_name = ?
            """,
            (str(worker_name),),
        ).fetchone()
        if row is not None:
            existing_owner = str(row["owner_token"] or "")
            existing_expiry = float(row["expires_at"] or 0.0)
            if existing_owner != str(owner_token) and existing_expiry > now:
                connection.commit()
                return False
        connection.execute(
            """
            INSERT INTO worker_process_lease (
                worker_name, owner_token, expires_at, updated_at
            ) VALUES (?, ?, ?, ?)
            ON CONFLICT(worker_name) DO UPDATE SET
                owner_token = excluded.owner_token,
                expires_at = excluded.expires_at,
                updated_at = excluded.updated_at
            """,
            (str(worker_name), str(owner_token), expires, now),
        )
        connection.commit()
    return True


def renew_worker_lease(
    module: Any,
    worker_name: str,
    *,
    owner_token: str = PROCESS_TOKEN,
    lease_seconds: float = LEASE_SECONDS,
) -> bool:
    ensure_worker_lease_table(module)
    now = _now_epoch(module)
    expires = now + max(30.0, float(lease_seconds))
    with module.db.connect() as connection:
        cursor = connection.execute(
            """
            UPDATE worker_process_lease
            SET expires_at = ?, updated_at = ?
            WHERE worker_name = ?
              AND owner_token = ?
            """,
            (expires, now, str(worker_name), str(owner_token)),
        )
        connection.commit()
        return bool(cursor.rowcount)


def release_worker_lease(
    module: Any,
    worker_name: str,
    *,
    owner_token: str = PROCESS_TOKEN,
) -> bool:
    ensure_worker_lease_table(module)
    with module.db.connect() as connection:
        cursor = connection.execute(
            """
            DELETE FROM worker_process_lease
            WHERE worker_name = ?
              AND owner_token = ?
            """,
            (str(worker_name), str(owner_token)),
        )
        connection.commit()
        return bool(cursor.rowcount)


async def run_factory_with_lease(
    module: Any,
    worker_name: str,
    factory: Callable[[], Awaitable[Any]],
) -> Any:
    """Run a supervised factory only while this process owns its DB lease."""

    standby_logged = False
    while True:
        acquired = await asyncio.to_thread(
            acquire_worker_lease,
            module,
            worker_name,
        )
        if not acquired:
            if not standby_logged:
                LOGGER.info("WORKER_LEASE_STANDBY worker=%s", worker_name)
                standby_logged = True
            await asyncio.sleep(STANDBY_RECHECK_SECONDS)
            continue

        standby_logged = False
        LOGGER.info("WORKER_LEASE_ACQUIRED worker=%s", worker_name)
        worker_task = asyncio.create_task(
            factory(),
            name=f"leased-worker:{worker_name}",
        )
        try:
            while True:
                done, _pending = await asyncio.wait(
                    {worker_task},
                    timeout=HEARTBEAT_SECONDS,
                )
                if worker_task in done:
                    return await worker_task
                renewed = await asyncio.to_thread(
                    renew_worker_lease,
                    module,
                    worker_name,
                )
                if not renewed:
                    worker_task.cancel()
                    await asyncio.gather(worker_task, return_exceptions=True)
                    raise RuntimeError(f"worker_process_lease_lost:{worker_name}")
        except asyncio.CancelledError:
            worker_task.cancel()
            await asyncio.gather(worker_task, return_exceptions=True)
            raise
        finally:
            try:
                await asyncio.to_thread(
                    release_worker_lease,
                    module,
                    worker_name,
                )
            except Exception:
                LOGGER.exception(
                    "WORKER_LEASE_RELEASE_FAILED worker=%s",
                    worker_name,
                )


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    previous_start = BackgroundSupervisor.start
    if getattr(previous_start, "_r93_worker_lease_hook", False):
        _INSTALLED = True
        return

    def start(self: Any, name: str, factory: Any):
        module = _runtime_module()
        if module is None:
            return previous_start(self, name, factory)

        async def leased_factory() -> Any:
            return await run_factory_with_lease(module, str(name), factory)

        return previous_start(self, name, leased_factory)

    start._r93_worker_lease_hook = True  # type: ignore[attr-defined]
    start._r93_previous = previous_start  # type: ignore[attr-defined]
    BackgroundSupervisor.start = start
    _INSTALLED = True
    LOGGER.info(
        "WORKER_LEASE_R93_LOADED: singleton_per_worker=True lease_seconds=%s heartbeat_seconds=%s",
        int(LEASE_SECONDS),
        int(HEARTBEAT_SECONDS),
    )


__all__ = [
    "HEARTBEAT_SECONDS",
    "LEASE_SECONDS",
    "POLICY_VERSION",
    "PROCESS_TOKEN",
    "acquire_worker_lease",
    "ensure_worker_lease_table",
    "install",
    "release_worker_lease",
    "renew_worker_lease",
    "run_factory_with_lease",
]
