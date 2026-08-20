from __future__ import annotations

"""R93 atomic notification-outbox claiming across multiple bot processes.

The outbox already has a durable unique event key, but the legacy delivery path
selected ``status='pending'`` rows and changed them to ``sent`` only after the
Telegram API call. Two application processes could therefore select and send
the same durable row concurrently.

R93 keeps the existing writer/delivery logic and replaces only the read boundary:
a process atomically moves selected rows to ``processing`` inside
``BEGIN IMMEDIATE`` before they are returned to the sender. A crashed claim is
recovered after a short lease. This prevents ordinary multi-process duplicate
notifications without changing event keys or payload formats.
"""

import logging
import sys
from datetime import timedelta
from typing import Any

from app.observability import BackgroundSupervisor

LOGGER = logging.getLogger("outbox.r93")
PROCESSING_LEASE_SECONDS = 300

_INSTALLED = False
_RUNTIME_PATCHED: set[int] = set()
_ORIGINAL_SUPERVISOR_START = BackgroundSupervisor.start


def _time_helpers(module: Any) -> tuple[Any, str, str]:
    now = module._utc_now()
    now_text = module._dt_to_db(now) or ""
    stale_text = module._dt_to_db(
        now - timedelta(seconds=PROCESSING_LEASE_SECONDS)
    ) or ""
    return now, now_text, stale_text


def claim_pending_notifications(module: Any, limit: int) -> list[dict[str, Any]]:
    """Atomically lease due outbox rows to one process.

    ``BEGIN IMMEDIATE`` serializes claimers at the SQLite writer boundary. Rows
    are marked ``processing`` before the transaction commits, so another bot
    process cannot return the same rows from its own claim. Existing success and
    failure handlers already transition a claimed row to ``sent`` or back to
    ``pending``/``dead``.
    """

    _now, now_text, stale_text = _time_helpers(module)
    batch_limit = max(1, int(limit))
    with module.db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        recovered = conn.execute(
            """
            UPDATE notification_outbox
            SET status = 'pending', updated_at = ?
            WHERE status = 'processing'
              AND updated_at <= ?
            """,
            (now_text, stale_text),
        ).rowcount
        rows = conn.execute(
            """
            SELECT *
            FROM notification_outbox
            WHERE status = 'pending'
              AND (next_attempt_at IS NULL OR next_attempt_at <= ?)
            ORDER BY
                CASE WHEN event_type = 'access_issue' THEN 0 ELSE 1 END,
                id ASC
            LIMIT ?
            """,
            (now_text, batch_limit),
        ).fetchall()
        ids = [int(row["id"]) for row in rows]
        if ids:
            placeholders = ",".join("?" for _ in ids)
            conn.execute(
                f"""
                UPDATE notification_outbox
                SET status = 'processing', updated_at = ?
                WHERE id IN ({placeholders})
                  AND status = 'pending'
                """,
                (now_text, *ids),
            )
        conn.commit()

    if recovered:
        LOGGER.warning(
            "OUTBOX_STALE_CLAIM_RECOVERED rows=%s lease_seconds=%s",
            int(recovered),
            PROCESSING_LEASE_SECONDS,
        )
    if ids:
        LOGGER.debug("OUTBOX_ROWS_CLAIMED rows=%s", len(ids))
    return [dict(row) for row in rows]


def _patch_runtime_module(module: Any) -> bool:
    module_id = id(module)
    if module_id in _RUNTIME_PATCHED:
        return True
    original = getattr(module, "_pending_notifications", None)
    if not callable(original):
        return False
    if getattr(original, "_r93_atomic_claim", False):
        _RUNTIME_PATCHED.add(module_id)
        return True

    def pending_notifications(limit: int) -> list[dict[str, Any]]:
        return claim_pending_notifications(module, limit)

    pending_notifications._r93_atomic_claim = True  # type: ignore[attr-defined]
    pending_notifications._r93_original = original  # type: ignore[attr-defined]
    module._pending_notifications = pending_notifications
    _RUNTIME_PATCHED.add(module_id)
    LOGGER.info(
        "OUTBOX_CLAIM_R93_LOADED: atomic_sqlite_claim=True lease_seconds=%s",
        PROCESSING_LEASE_SECONDS,
    )
    return True


def install_runtime_binding() -> bool:
    patched = False
    for module_name in ("__main__", "main"):
        module = sys.modules.get(module_name)
        if module is not None:
            patched = _patch_runtime_module(module) or patched
    return patched


def supervisor_start(self: Any, name: str, factory: Any):
    # main.py defines its outbox helpers after importing loss_history. Worker
    # startup happens only after module initialization, so this is the earliest
    # deterministic late hook that sees the final binding.
    install_runtime_binding()
    return _ORIGINAL_SUPERVISOR_START(self, name, factory)


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    install_runtime_binding()
    if not getattr(BackgroundSupervisor.start, "_r93_outbox_hook", False):
        supervisor_start._r93_outbox_hook = True  # type: ignore[attr-defined]
        BackgroundSupervisor.start = supervisor_start
    _INSTALLED = True


__all__ = [
    "PROCESSING_LEASE_SECONDS",
    "claim_pending_notifications",
    "install",
    "install_runtime_binding",
]
