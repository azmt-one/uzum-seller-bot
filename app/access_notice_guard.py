from __future__ import annotations

"""Prevent stale Uzum access warnings after an API-key replacement."""

import hashlib
import logging
from typing import Any

LOGGER = logging.getLogger(__name__)


def _fingerprint(token: str) -> str:
    return hashlib.sha256(str(token).encode("utf-8")).hexdigest()


def _current_fingerprint(database: Any, cipher: Any, telegram_id: int) -> str | None:
    try:
        encrypted = database.get_encrypted_token(int(telegram_id))
        if not encrypted:
            return None
        return _fingerprint(cipher.decrypt(str(encrypted)))
    except Exception:
        LOGGER.exception(
            "Could not resolve current API token fingerprint user=%s",
            telegram_id,
        )
        return None


def discard_replaced_token_access_notifications(
    database: Any,
    telegram_id: int,
    current_token: str,
    *,
    now_text: str,
) -> int:
    """Cancel queued warnings produced by an API key that was replaced."""

    with database.connect() as connection:
        cursor = connection.execute(
            """
            UPDATE notification_outbox
            SET status = 'dead',
                last_error = 'access_token_replaced',
                updated_at = ?
            WHERE telegram_id = ?
              AND event_type = 'access_issue'
              AND status IN ('pending', 'processing')
              AND NOT EXISTS (
                    SELECT 1
                    FROM uzum_access_pause AS access_state
                    WHERE access_state.incident_id = notification_outbox.event_key
                      AND access_state.token_fingerprint = ?
                  )
            """,
            (str(now_text), int(telegram_id), _fingerprint(current_token)),
        )
        connection.commit()
    discarded = int(cursor.rowcount or 0)
    if discarded:
        LOGGER.info(
            "Discarded stale Uzum access notices after API replacement "
            "user=%s notices=%s",
            telegram_id,
            discarded,
        )
    return discarded


def access_issue_notification_is_current(
    database: Any,
    cipher: Any,
    telegram_id: int,
    event_key: str,
    reported_shop_id: int,
) -> bool:
    """Fail closed unless an access notice still matches the saved API key."""

    current_fingerprint = _current_fingerprint(database, cipher, telegram_id)
    if current_fingerprint is None:
        return False
    with database.connect() as connection:
        row = connection.execute(
            """
            SELECT scope_type, token_fingerprint, shop_id
            FROM uzum_access_pause
            WHERE incident_id = ?
            ORDER BY updated_at DESC
            LIMIT 1
            """,
            (str(event_key),),
        ).fetchone()
        if row is None or str(row["token_fingerprint"] or "") != current_fingerprint:
            return False
        if str(row["scope_type"] or "") == "shop":
            incident_shop_id = int(row["shop_id"] or 0)
            if incident_shop_id != int(reported_shop_id or 0):
                return False
            if connection.execute(
                """
                SELECT 1 FROM shops
                WHERE telegram_id = ? AND shop_id = ?
                LIMIT 1
                """,
                (int(telegram_id), incident_shop_id),
            ).fetchone() is None:
                return False
    return True


def access_incident_users(
    database: Any,
    cipher: Any,
    state: dict[str, Any],
) -> list[int]:
    """Resolve affected users from current durable token/shop mappings only."""

    target_fingerprint = str(state["token_fingerprint"])
    target_shop_id = int(state.get("reported_shop_id") or 0)
    affected: set[int] = set()
    with database.connect() as connection:
        rows = connection.execute(
            """
            SELECT u.telegram_id, u.uzum_token_encrypted,
                   COALESCE(s.shop_id, u.default_shop_id) AS shop_id
            FROM users AS u
            LEFT JOIN shops AS s ON s.telegram_id = u.telegram_id
            WHERE u.uzum_token_encrypted IS NOT NULL
            """
        ).fetchall()
    for row in rows:
        try:
            fingerprint = _fingerprint(
                cipher.decrypt(str(row["uzum_token_encrypted"] or ""))
            )
        except Exception as error:  # noqa: BLE001 -- isolate an unreadable user's encrypted token
            LOGGER.warning("Access notice token skipped user=%s error_type=%s",
                           row["telegram_id"], type(error).__name__)
            continue
        if fingerprint != target_fingerprint:
            continue
        if (
            state.get("scope_type") == "shop"
            and int(row["shop_id"] or 0) != target_shop_id
        ):
            continue
        affected.add(int(row["telegram_id"]))
    return sorted(affected)
