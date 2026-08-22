from __future__ import annotations

import hashlib
import json
import secrets
import sqlite3
from collections.abc import Callable, Iterable
from datetime import datetime, timedelta, timezone
from typing import Any

from .access_control import init_access_tables
from .analytics import init_analytics_tables
from .migrations import Migration, apply_migrations
from .observability import init_health_table


def utc_now() -> datetime:
    return datetime.now(timezone.utc)


def utc_text(value: datetime | None = None) -> str:
    return (value or utc_now()).isoformat(timespec="seconds")


def _migration_3401(connection: sqlite3.Connection) -> None:
    init_access_tables(connection)
    init_analytics_tables(connection)
    init_health_table(connection)
    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS fbs_order_watch_scopes (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            initialized INTEGER NOT NULL DEFAULT 0,
            last_checked_at TEXT,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id)
        );

        CREATE TABLE IF NOT EXISTS fbs_order_watch_events (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            order_key TEXT NOT NULL,
            payload_json TEXT NOT NULL,
            first_seen_at TEXT NOT NULL,
            last_seen_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id, order_key)
        );

        CREATE INDEX IF NOT EXISTS idx_fbs_order_watch_last_seen
        ON fbs_order_watch_events (last_seen_at, telegram_id, shop_id);

        CREATE TABLE IF NOT EXISTS privileged_confirmations (
            confirmation_hash TEXT PRIMARY KEY,
            actor_id INTEGER NOT NULL,
            action TEXT NOT NULL,
            target_id TEXT NOT NULL,
            details_json TEXT NOT NULL DEFAULT '{}',
            expires_at TEXT NOT NULL,
            consumed_at TEXT,
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_privileged_confirmations_actor
        ON privileged_confirmations (actor_id, action, expires_at);

        CREATE TABLE IF NOT EXISTS web_bridge_nonces (
            nonce_hash TEXT PRIMARY KEY,
            telegram_id INTEGER NOT NULL,
            expires_at TEXT NOT NULL,
            consumed_at TEXT,
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_web_bridge_nonce_expiry
        ON web_bridge_nonces (expires_at, consumed_at);

        CREATE TABLE IF NOT EXISTS review_reply_preferences (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            tone TEXT NOT NULL DEFAULT 'warm',
            signature TEXT NOT NULL DEFAULT '',
            ai_personalization_enabled INTEGER NOT NULL DEFAULT 0,
            auto_reply_enabled INTEGER NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id)
        );

        CREATE TABLE IF NOT EXISTS review_reply_templates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            title TEXT NOT NULL,
            content TEXT NOT NULL,
            enabled INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS dashboard_cache (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            payload_json TEXT NOT NULL DEFAULT '{}',
            refreshed_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id)
        );

        CREATE TABLE IF NOT EXISTS broadcast_campaigns (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            actor_id INTEGER NOT NULL,
            audience TEXT NOT NULL,
            language TEXT NOT NULL,
            body TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'draft',
            idempotency_key TEXT NOT NULL UNIQUE,
            created_at TEXT NOT NULL,
            confirmed_at TEXT,
            completed_at TEXT
        );

        CREATE TABLE IF NOT EXISTS broadcast_recipients (
            campaign_id INTEGER NOT NULL,
            telegram_id INTEGER NOT NULL,
            status TEXT NOT NULL DEFAULT 'pending',
            attempts INTEGER NOT NULL DEFAULT 0,
            last_error TEXT,
            sent_at TEXT,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (campaign_id, telegram_id)
        );

        CREATE TABLE IF NOT EXISTS loss_event_revisions (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            sku_key TEXT NOT NULL,
            missing_qty REAL NOT NULL DEFAULT 0,
            defected_qty REAL NOT NULL DEFAULT 0,
            revision INTEGER NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id, sku_key)
        );

        CREATE TABLE IF NOT EXISTS release_manifest (
            release_version TEXT PRIMARY KEY,
            source_revision TEXT NOT NULL,
            artifact_sha256 TEXT,
            installed_at TEXT NOT NULL
        );
        """
    )


def _column_names(
    connection: sqlite3.Connection,
    table_name: str,
) -> set[str]:
    return {
        str(row[1])
        for row in connection.execute(
            f"PRAGMA table_info({table_name})"
        ).fetchall()
    }


def _migration_3402(connection: sqlite3.Connection) -> None:
    """Add localized broadcast bodies without invalidating existing drafts."""

    columns = _column_names(connection, "broadcast_campaigns")
    if "body_ru" not in columns:
        connection.execute(
            "ALTER TABLE broadcast_campaigns ADD COLUMN body_ru TEXT"
        )
    if "body_uz" not in columns:
        connection.execute(
            "ALTER TABLE broadcast_campaigns ADD COLUMN body_uz TEXT"
        )
    connection.execute(
        """
        UPDATE broadcast_campaigns
        SET body_ru = COALESCE(NULLIF(body_ru, ''), body),
            body_uz = COALESCE(NULLIF(body_uz, ''), body)
        WHERE body_ru IS NULL OR body_ru = ''
           OR body_uz IS NULL OR body_uz = ''
        """
    )


def _migration_3403(connection: sqlite3.Connection) -> None:
    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS cabinet_api_audit (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            shop_id INTEGER,
            method TEXT NOT NULL,
            endpoint TEXT NOT NULL,
            operation_class TEXT NOT NULL,
            outcome TEXT NOT NULL,
            status_code INTEGER NOT NULL DEFAULT 0,
            duration_ms REAL NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_cabinet_api_audit_created
        ON cabinet_api_audit (created_at, shop_id, outcome);
        """
    )


def _migration_3404(connection: sqlite3.Connection) -> None:
    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS subscription_feedback (
            telegram_id INTEGER PRIMARY KEY,
            reason TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );
        """
    )


def _migration_3405(connection: sqlite3.Connection) -> None:
    """Add opt-in local review replies and a shop-wide write guard."""

    preference_columns = _column_names(connection, "review_reply_preferences")
    if "auto_reply_enabled" not in preference_columns:
        connection.execute(
            "ALTER TABLE review_reply_preferences "
            "ADD COLUMN auto_reply_enabled INTEGER NOT NULL DEFAULT 0"
        )

    review_table_exists = connection.execute(
        """
        SELECT 1 FROM sqlite_master
        WHERE type = 'table' AND name = 'cabinet_review_items'
        """
    ).fetchone()
    if review_table_exists:
        review_columns = _column_names(connection, "cabinet_review_items")
        if "auto_reply_attempts" not in review_columns:
            connection.execute(
                "ALTER TABLE cabinet_review_items "
                "ADD COLUMN auto_reply_attempts INTEGER NOT NULL DEFAULT 0"
            )
        if "auto_reply_attempted_at" not in review_columns:
            connection.execute(
                "ALTER TABLE cabinet_review_items "
                "ADD COLUMN auto_reply_attempted_at TEXT"
            )

    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS review_auto_reply_claims (
            shop_id INTEGER NOT NULL,
            review_key TEXT NOT NULL,
            telegram_id INTEGER NOT NULL,
            record_id INTEGER NOT NULL,
            status TEXT NOT NULL,
            reply_text TEXT,
            reply_language TEXT,
            source TEXT,
            last_error TEXT,
            claimed_at TEXT NOT NULL,
            completed_at TEXT,
            PRIMARY KEY (shop_id, review_key)
        );

        CREATE INDEX IF NOT EXISTS idx_review_auto_reply_claims_status
        ON review_auto_reply_claims (status, claimed_at);
        """
    )


def _migration_3406(connection: sqlite3.Connection) -> None:
    """Repair only legacy full connections with durable, unrevoked evidence."""

    init_access_tables(connection)
    now_text = utc_text()
    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS staff_shop_connections (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            status TEXT NOT NULL,
            error TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id)
        );

        CREATE TABLE IF NOT EXISTS shop_connection_modes (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            mode TEXT NOT NULL DEFAULT 'api',
            verified_at TEXT,
            verified_by INTEGER,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id)
        );

        CREATE INDEX IF NOT EXISTS idx_shop_connection_modes_mode
        ON shop_connection_modes (mode, shop_id, telegram_id);
        """
    )
    shops_table = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'shops'"
    ).fetchone()
    if shops_table is None:
        return
    connection.execute(
        """
        INSERT OR IGNORE INTO shop_connection_modes (
            telegram_id, shop_id, mode, created_at, updated_at
        )
        SELECT telegram_id, shop_id, 'api', ?, ?
        FROM shops
        """,
        (now_text, now_text),
    )
    connection.execute(
        """
        UPDATE shop_connection_modes
        SET mode = 'manager',
            verified_at = COALESCE(
                verified_at,
                (
                    SELECT staff.updated_at
                    FROM staff_shop_connections AS staff
                    WHERE staff.telegram_id = shop_connection_modes.telegram_id
                      AND staff.shop_id = shop_connection_modes.shop_id
                    LIMIT 1
                )
            ),
            verified_by = COALESCE(verified_by, 0),
            updated_at = ?
        WHERE mode = 'api'
          AND EXISTS (
              SELECT 1
              FROM staff_shop_connections AS staff
              JOIN shops AS saved
                ON saved.telegram_id = staff.telegram_id
               AND saved.shop_id = staff.shop_id
              WHERE staff.telegram_id = shop_connection_modes.telegram_id
                AND staff.shop_id = shop_connection_modes.shop_id
                AND lower(trim(staff.status)) = 'connected'
                AND staff.updated_at >= saved.updated_at
                AND NOT EXISTS (
                    SELECT 1
                    FROM admin_audit_log AS audit
                    WHERE audit.actor_id = staff.telegram_id
                      AND audit.action = 'manager_access.revoke_self'
                      AND audit.created_at >= staff.updated_at
                )
          )
        """,
        (now_text,),
    )


R34_MIGRATIONS = (
    Migration(
        3401,
        "r34 security roles analytics durable-fbs and operational state",
        _migration_3401,
    ),
    Migration(
        3402,
        "r34 localized persistent broadcasts",
        _migration_3402,
    ),
    Migration(
        3403,
        "r34 cabinet request audit",
        _migration_3403,
    ),
    Migration(
        3404,
        "r34 subscription non-renewal feedback",
        _migration_3404,
    ),
    Migration(
        3405,
        "automatic local review replies with idempotent writes",
        _migration_3405,
    ),
    Migration(
        3406,
        "r112 repair confirmed manager connection modes",
        _migration_3406,
    ),
)


def apply_release_migrations(
    connect: Callable[[], sqlite3.Connection],
) -> list[int]:
    with connect() as connection:
        return apply_migrations(connection, R34_MIGRATIONS)


def fbs_order_watch_scopes_initialized(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    shop_ids: Iterable[int],
) -> bool:
    """Return the durable initialization state for every requested shop."""

    normalized_shop_ids = sorted({int(value) for value in shop_ids})
    if not normalized_shop_ids:
        return False
    placeholders = ",".join("?" for _ in normalized_shop_ids)
    with connect() as connection:
        row = connection.execute(
            f"""
            SELECT COUNT(DISTINCT shop_id) AS initialized_count
            FROM fbs_order_watch_scopes
            WHERE telegram_id = ?
              AND initialized = 1
              AND shop_id IN ({placeholders})
            """,
            (int(telegram_id), *normalized_shop_ids),
        ).fetchone()
    initialized_count = int(
        (
            row["initialized_count"]
            if row is not None and hasattr(row, "keys")
            else row[0]
            if row is not None
            else 0
        )
        or 0
    )
    return initialized_count == len(normalized_shop_ids)


def durable_fbs_snapshot(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    shop_id: int,
    items: list[dict[str, Any]],
    key_for: Callable[[dict[str, Any]], str],
    event_time_for: Callable[[dict[str, Any]], datetime | None] | None = None,
    initial_lookback_seconds: int = 0,
    now: datetime | None = None,
) -> tuple[bool, list[dict[str, Any]]]:
    """Persist the current FBS snapshot and enqueue every post-baseline event.

    The outbox write and the durable cursor update share one transaction.  A
    process crash can therefore neither lose an order nor create a duplicate.
    """

    current = now or utc_now()
    if current.tzinfo is None:
        current = current.replace(tzinfo=timezone.utc)
    current = current.astimezone(timezone.utc)
    now_text = utc_text(current)
    lookback = max(0, int(initial_lookback_seconds))

    def recent_enough(item: dict[str, Any]) -> bool:
        if event_time_for is None or lookback <= 0:
            return False
        try:
            event_time = event_time_for(item)
        except (TypeError, ValueError, OverflowError):
            return False
        if event_time is None:
            return False
        if event_time.tzinfo is None:
            event_time = event_time.replace(tzinfo=timezone.utc)
        event_time = event_time.astimezone(timezone.utc)
        return current - timedelta(seconds=lookback) <= event_time <= (
            current + timedelta(minutes=5)
        )

    normalized: list[tuple[str, dict[str, Any]]] = []
    seen_in_response: set[str] = set()
    for item in items:
        key = str(key_for(item) or "").strip()
        if not key or key in seen_in_response:
            continue
        seen_in_response.add(key)
        normalized.append((key, item))

    with connect() as connection:
        connection.execute("BEGIN IMMEDIATE")
        try:
            scope = connection.execute(
                """
                SELECT initialized
                FROM fbs_order_watch_scopes
                WHERE telegram_id = ? AND shop_id = ?
                """,
                (int(telegram_id), int(shop_id)),
            ).fetchone()
            initialized = bool(
                scope
                and int(
                    scope["initialized"]
                    if hasattr(scope, "keys")
                    else scope[0]
                )
                == 1
            )
            existing = {
                str(row["order_key"] if hasattr(row, "keys") else row[0])
                for row in connection.execute(
                    """
                    SELECT order_key
                    FROM fbs_order_watch_events
                    WHERE telegram_id = ? AND shop_id = ?
                    """,
                    (int(telegram_id), int(shop_id)),
                ).fetchall()
            }
            new_items = [
                item
                for key, item in normalized
                if key not in existing
                and (initialized or recent_enough(item))
            ]
            for key, item in normalized:
                payload_json = json.dumps(
                    item,
                    ensure_ascii=False,
                    separators=(",", ":"),
                    default=str,
                )
                connection.execute(
                    """
                    INSERT INTO fbs_order_watch_events (
                        telegram_id, shop_id, order_key, payload_json,
                        first_seen_at, last_seen_at
                    ) VALUES (?, ?, ?, ?, ?, ?)
                    ON CONFLICT (telegram_id, shop_id, order_key) DO UPDATE SET
                        payload_json = excluded.payload_json,
                        last_seen_at = excluded.last_seen_at
                    """,
                    (
                        int(telegram_id),
                        int(shop_id),
                        key,
                        payload_json,
                        now_text,
                        now_text,
                    ),
                )
                if key not in existing and (
                    initialized or recent_enough(item)
                ):
                    connection.execute(
                        """
                        INSERT OR IGNORE INTO notification_outbox (
                            event_type, telegram_id, shop_id, event_key,
                            payload_json, status, attempts, created_at, updated_at
                        ) VALUES (?, ?, ?, ?, ?, 'pending', 0, ?, ?)
                        """,
                        (
                            "fbs_order",
                            int(telegram_id),
                            int(shop_id),
                            key,
                            json.dumps(
                                {"item": item},
                                ensure_ascii=False,
                                separators=(",", ":"),
                                default=str,
                            ),
                            now_text,
                            now_text,
                        ),
                    )
            connection.execute(
                """
                INSERT INTO fbs_order_watch_scopes (
                    telegram_id, shop_id, initialized, last_checked_at,
                    updated_at
                ) VALUES (?, ?, 1, ?, ?)
                ON CONFLICT (telegram_id, shop_id) DO UPDATE SET
                    initialized = 1,
                    last_checked_at = excluded.last_checked_at,
                    updated_at = excluded.updated_at
                """,
                (int(telegram_id), int(shop_id), now_text, now_text),
            )
            connection.execute(
                """
                DELETE FROM fbs_order_watch_events
                WHERE telegram_id = ? AND shop_id = ?
                  AND last_seen_at < ?
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    utc_text(current - timedelta(days=90)),
                ),
            )
            connection.commit()
        except Exception:
            connection.rollback()
            raise
    return initialized, new_items


def issue_confirmation(
    connect: Callable[[], sqlite3.Connection],
    *,
    actor_id: int,
    action: str,
    target_id: str,
    details: dict[str, Any] | None = None,
    ttl_seconds: int = 300,
) -> str:
    token = secrets.token_urlsafe(24)
    digest = hashlib.sha256(token.encode("utf-8")).hexdigest()
    now = utc_now()
    with connect() as connection:
        connection.execute(
            """
            INSERT INTO privileged_confirmations (
                confirmation_hash, actor_id, action, target_id, details_json,
                expires_at, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                digest,
                int(actor_id),
                str(action),
                str(target_id),
                json.dumps(details or {}, ensure_ascii=False, default=str),
                utc_text(now + timedelta(seconds=max(30, int(ttl_seconds)))),
                utc_text(now),
            ),
        )
        connection.commit()
    return token


def consume_confirmation(
    connect: Callable[[], sqlite3.Connection],
    *,
    actor_id: int,
    action: str,
    target_id: str,
    token: str,
) -> bool:
    digest = hashlib.sha256(str(token or "").encode("utf-8")).hexdigest()
    now = utc_text()
    with connect() as connection:
        cursor = connection.execute(
            """
            UPDATE privileged_confirmations
            SET consumed_at = ?
            WHERE confirmation_hash = ?
              AND actor_id = ?
              AND action = ?
              AND target_id = ?
              AND consumed_at IS NULL
              AND expires_at >= ?
            """,
            (
                now,
                digest,
                int(actor_id),
                str(action),
                str(target_id),
                now,
            ),
        )
        connection.commit()
    return bool(cursor.rowcount)


def create_web_nonce(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    ttl_seconds: int = 60,
) -> str:
    nonce = secrets.token_urlsafe(24)
    digest = hashlib.sha256(nonce.encode("utf-8")).hexdigest()
    now = utc_now()
    with connect() as connection:
        connection.execute(
            """
            INSERT INTO web_bridge_nonces (
                nonce_hash, telegram_id, expires_at, created_at
            ) VALUES (?, ?, ?, ?)
            """,
            (
                digest,
                int(telegram_id),
                utc_text(now + timedelta(seconds=max(15, min(60, ttl_seconds)))),
                utc_text(now),
            ),
        )
        connection.execute(
            """
            DELETE FROM web_bridge_nonces
            WHERE expires_at < ? OR consumed_at IS NOT NULL
            """,
            (utc_text(now - timedelta(minutes=5)),),
        )
        connection.commit()
    return nonce


def consume_web_nonce(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    nonce: str,
) -> bool:
    """Atomically consume one valid web-bridge nonce.

    The receiver must call this before creating a web session. A nonce can
    authorize exactly one session for the Telegram user it was issued to.
    """

    digest = hashlib.sha256(str(nonce or "").encode("utf-8")).hexdigest()
    now = utc_text()
    with connect() as connection:
        cursor = connection.execute(
            """
            UPDATE web_bridge_nonces
            SET consumed_at = ?
            WHERE nonce_hash = ?
              AND telegram_id = ?
              AND consumed_at IS NULL
              AND expires_at >= ?
            """,
            (
                now,
                digest,
                int(telegram_id),
                now,
            ),
        )
        connection.commit()
    return bool(cursor.rowcount)


def loss_event_revision_key(
    connect: Callable[[], sqlite3.Connection],
    *,
    telegram_id: int,
    shop_id: int,
    sku_key: str,
    missing_qty: float,
    defected_qty: float,
) -> str | None:
    """Return a new event key only when the cumulative quantity increases."""

    now = utc_text()
    with connect() as connection:
        connection.execute("BEGIN IMMEDIATE")
        try:
            row = connection.execute(
                """
                SELECT missing_qty, defected_qty, revision
                FROM loss_event_revisions
                WHERE telegram_id = ? AND shop_id = ? AND sku_key = ?
                """,
                (int(telegram_id), int(shop_id), str(sku_key)),
            ).fetchone()
            previous_missing = float(
                (row["missing_qty"] if hasattr(row, "keys") else row[0])
                if row
                else 0
            )
            previous_defected = float(
                (row["defected_qty"] if hasattr(row, "keys") else row[1])
                if row
                else 0
            )
            revision = int(
                (row["revision"] if hasattr(row, "keys") else row[2])
                if row
                else 0
            )
            increased = (
                float(missing_qty) > previous_missing
                or float(defected_qty) > previous_defected
            )
            new_revision = revision + 1 if increased else revision
            connection.execute(
                """
                INSERT INTO loss_event_revisions (
                    telegram_id, shop_id, sku_key, missing_qty,
                    defected_qty, revision, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (telegram_id, shop_id, sku_key) DO UPDATE SET
                    missing_qty = excluded.missing_qty,
                    defected_qty = excluded.defected_qty,
                    revision = excluded.revision,
                    updated_at = excluded.updated_at
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    str(sku_key),
                    float(missing_qty),
                    float(defected_qty),
                    new_revision,
                    now,
                ),
            )
            connection.commit()
        except Exception:
            connection.rollback()
            raise
    if not increased:
        return None
    return f"{sku_key}:r{new_revision}:{missing_qty:g}:{defected_qty:g}"
