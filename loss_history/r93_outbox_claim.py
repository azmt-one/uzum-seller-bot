from __future__ import annotations

"""R93 atomic notification-outbox claiming across multiple bot processes.

The outbox already has a durable unique event key, but the legacy delivery path
selected ``status='pending'`` rows and changed them to ``sent`` only after the
Telegram API call. Two application processes could therefore select and send
the same durable row concurrently.

R93 keeps the existing writer/delivery logic and replaces only the read boundary:
a process atomically moves selected rows to ``processing`` inside
``BEGIN IMMEDIATE`` before they are returned to the sender. A crashed claim is
recovered after a short lease. The Telegram-blocked cleanup is extended to the
new ``processing`` state so a forbidden chat cannot be retried forever after the
lease expires.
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
    failure handlers transition a claimed row to ``sent`` or back to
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


def finalize_blocked_processing(module: Any, telegram_id: int) -> int:
    """Move claimed rows to dead when Telegram reports that the user blocked us."""

    now_text = module._dt_to_db(module._utc_now()) or ""
    with module.db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE notification_outbox
            SET status = 'dead', next_attempt_at = NULL,
                last_error = 'telegram_delivery_blocked_processing',
                updated_at = ?
            WHERE telegram_id = ?
              AND status = 'processing'
            """,
            (now_text, int(telegram_id)),
        )
        conn.commit()
        return max(0, int(cursor.rowcount or 0))


def _patch_pending_binding(module: Any) -> bool:
    original = getattr(module, "_pending_notifications", None)
    if not callable(original):
        return False
    if getattr(original, "_r93_atomic_claim", False):
        return True

    def pending_notifications(limit: int) -> list[dict[str, Any]]:
        return claim_pending_notifications(module, limit)

    pending_notifications._r93_atomic_claim = True  # type: ignore[attr-defined]
    pending_notifications._r93_original = original  # type: ignore[attr-defined]
    module._pending_notifications = pending_notifications
    return True


def _patch_blocked_binding(module: Any) -> bool:
    original = getattr(module, "mark_telegram_delivery_blocked", None)
    if not callable(original):
        return False
    if getattr(original, "_r93_processing_cleanup", False):
        return True

    def mark_telegram_delivery_blocked(telegram_id: int, error: Any) -> Any:
        result = original(int(telegram_id), error)
        finalized = finalize_blocked_processing(module, int(telegram_id))
        if finalized:
            LOGGER.info(
                "OUTBOX_BLOCKED_PROCESSING_FINALIZED user=%s rows=%s",
                int(telegram_id),
                finalized,
            )
        return result

    mark_telegram_delivery_blocked._r93_processing_cleanup = True  # type: ignore[attr-defined]
    mark_telegram_delivery_blocked._r93_original = original  # type: ignore[attr-defined]
    module.mark_telegram_delivery_blocked = mark_telegram_delivery_blocked
    return True


def _patch_runtime_module(module: Any) -> bool:
    module_id = id(module)
    pending_ready = _patch_pending_binding(module)
    blocked_ready = _patch_blocked_binding(module)
    if pending_ready and blocked_ready:
        if module_id not in _RUNTIME_PATCHED:
            LOGGER.info(
                "OUTBOX_CLAIM_R93_LOADED: atomic_sqlite_claim=True "
                "blocked_processing_cleanup=True lease_seconds=%s",
                PROCESSING_LEASE_SECONDS,
            )
        _RUNTIME_PATCHED.add(module_id)
        return True
    return pending_ready or blocked_ready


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
    # deterministic late hook that sees the final bindings.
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
    "finalize_blocked_processing",
    "install",
    "install_runtime_binding",
]
