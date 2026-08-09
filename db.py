from __future__ import annotations

import json
import os
import sqlite3
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import datetime, timezone
from typing import Any

from cryptography.fernet import Fernet, InvalidToken, MultiFernet


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _env_int(name: str, default: int, minimum: int, maximum: int) -> int:
    raw = str(os.getenv(name, default)).strip()
    try:
        value = int(raw)
    except (TypeError, ValueError):
        value = default
    return max(minimum, min(maximum, value))


def _env_flag(name: str, default: bool = False) -> bool:
    fallback = "1" if default else "0"
    return str(os.getenv(name, fallback)).strip().lower() in {
        "1",
        "true",
        "yes",
        "on",
        "да",
    }


class Database:
    def __init__(self, path: str = "bot.db") -> None:
        self.path = path
        folder = os.path.dirname(self.path)
        if folder:
            os.makedirs(folder, exist_ok=True)
        self._init()

    def connect(self) -> sqlite3.Connection:
        timeout_ms = _env_int(
            "SQLITE_BUSY_TIMEOUT_MS",
            10_000,
            1_000,
            60_000,
        )
        timeout_seconds = timeout_ms / 1000
        conn = sqlite3.connect(self.path, timeout=timeout_seconds)
        conn.row_factory = sqlite3.Row
        conn.execute(f"PRAGMA busy_timeout={timeout_ms}")
        conn.execute("PRAGMA foreign_keys=ON")
        return conn

    @contextmanager
    def transaction(self, *, immediate: bool = False) -> Iterator[sqlite3.Connection]:
        """Run a short atomic write with explicit commit/rollback semantics."""

        connection = self.connect()
        try:
            connection.execute("BEGIN IMMEDIATE" if immediate else "BEGIN")
            yield connection
            connection.commit()
        except Exception:
            connection.rollback()
            raise
        finally:
            connection.close()

    def _init(self) -> None:
        with self.connect() as conn:
            if _env_flag("SQLITE_WAL", True) and self.path != ":memory:":
                conn.execute("PRAGMA journal_mode=WAL").fetchone()
                conn.execute("PRAGMA synchronous=NORMAL")
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS users (
                    telegram_id INTEGER PRIMARY KEY,
                    username TEXT,
                    first_name TEXT,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    uzum_token_encrypted TEXT,
                    token_connected_at TEXT,
                    default_shop_id INTEGER,
                    trial_started_at TEXT,
                    trial_until TEXT,
                    trial_used INTEGER DEFAULT 0,
                    plan TEXT,
                    subscription_until TEXT
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS shops (
                    telegram_id INTEGER NOT NULL,
                    shop_id INTEGER NOT NULL,
                    title TEXT,
                    raw_json TEXT,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (telegram_id, shop_id)
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS payments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    telegram_id INTEGER NOT NULL,
                    plan TEXT NOT NULL,
                    amount INTEGER NOT NULL,
                    currency TEXT NOT NULL,
                    provider_payment_id TEXT,
                    paid_at TEXT NOT NULL,
                    subscription_until TEXT
                )
                """
            )
            conn.commit()

    def upsert_user(self, telegram_id: int, username: str | None = None, first_name: str | None = None) -> None:
        ts = now_iso()
        with self.connect() as conn:
            conn.execute(
                """
                INSERT INTO users (telegram_id, username, first_name, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    username = excluded.username,
                    first_name = excluded.first_name,
                    updated_at = excluded.updated_at
                """,
                (telegram_id, username, first_name, ts, ts),
            )
            conn.commit()

    def get_user(self, telegram_id: int) -> sqlite3.Row | None:
        with self.connect() as conn:
            return conn.execute("SELECT * FROM users WHERE telegram_id = ?", (telegram_id,)).fetchone()

    def save_connection(self, telegram_id: int, encrypted_token: str, shops: list[dict[str, Any]]) -> int | None:
        """Atomically replace one user's Uzum token and shop snapshot.

        A connection must never create shop rows for a Telegram account that is
        absent from ``users``. Duplicate shop rows from an upstream response are
        collapsed by Shop ID before the write so one malformed response cannot
        abort an otherwise valid connection refresh.
        """

        ts = now_iso()
        default_shop_id: int | None = None
        normalized_shops: dict[int, tuple[str, str]] = {}
        for shop in shops:
            shop_id = extract_shop_id(shop)
            if shop_id is None:
                continue
            if default_shop_id is None:
                default_shop_id = shop_id
            if shop_id in normalized_shops:
                continue
            title = extract_shop_title(shop)
            normalized_shops[shop_id] = (
                title,
                json.dumps(shop, ensure_ascii=False, default=str),
            )

        with self.transaction(immediate=True) as conn:
            user_exists = conn.execute(
                "SELECT 1 FROM users WHERE telegram_id = ?",
                (telegram_id,),
            ).fetchone()
            if user_exists is None:
                raise ValueError("Cannot save Uzum connection for unknown Telegram user")

            conn.execute(
                """
                UPDATE users
                SET uzum_token_encrypted = ?, token_connected_at = ?, default_shop_id = ?, updated_at = ?
                WHERE telegram_id = ?
                """,
                (encrypted_token, ts, default_shop_id, ts, telegram_id),
            )
            conn.execute("DELETE FROM shops WHERE telegram_id = ?", (telegram_id,))
            conn.executemany(
                """
                INSERT INTO shops (telegram_id, shop_id, title, raw_json, updated_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                [
                    (telegram_id, shop_id, title, raw, ts)
                    for shop_id, (title, raw) in normalized_shops.items()
                ],
            )
        return default_shop_id

    def get_encrypted_token(self, telegram_id: int) -> str | None:
        row = self.get_user(telegram_id)
        return row["uzum_token_encrypted"] if row else None

    def has_uzum_connection(self, telegram_id: int) -> bool:
        return bool(self.get_encrypted_token(telegram_id))

    def get_default_shop_id(self, telegram_id: int) -> int | None:
        row = self.get_user(telegram_id)
        return row["default_shop_id"] if row else None

    def set_default_shop_id(self, telegram_id: int, shop_id: int) -> bool:
        with self.connect() as conn:
            exists = conn.execute(
                "SELECT 1 FROM shops WHERE telegram_id = ? AND shop_id = ?",
                (telegram_id, shop_id),
            ).fetchone()
            if not exists:
                return False
            conn.execute(
                "UPDATE users SET default_shop_id = ?, updated_at = ? WHERE telegram_id = ?",
                (shop_id, now_iso(), telegram_id),
            )
            conn.commit()
        return True

    def list_shops(self, telegram_id: int) -> list[sqlite3.Row]:
        with self.connect() as conn:
            return conn.execute(
                "SELECT * FROM shops WHERE telegram_id = ? ORDER BY shop_id",
                (telegram_id,),
            ).fetchall()

    def disconnect_uzum(self, telegram_id: int) -> None:
        with self.connect() as conn:
            conn.execute(
                """
                UPDATE users
                SET uzum_token_encrypted = NULL,
                    token_connected_at = NULL,
                    default_shop_id = NULL,
                    updated_at = ?
                WHERE telegram_id = ?
                """,
                (now_iso(), telegram_id),
            )
            conn.execute("DELETE FROM shops WHERE telegram_id = ?", (telegram_id,))
            conn.commit()


class TokenCipher:
    def __init__(self, key: str) -> None:
        if not key:
            raise RuntimeError(
                "ENCRYPTION_KEY is empty. Generate it with: "
                "python -c \"from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())\""
            )
        # The first key is active for writes; the remaining keys are read-only
        # fallbacks used during rotation.  A single legacy ENCRYPTION_KEY keeps
        # exactly the old storage format and requires no data migration.
        values = [
            item.strip()
            for item in str(key).replace(";", ",").split(",")
            if item.strip()
        ]
        if not values:
            raise RuntimeError("No usable encryption keys were supplied")
        self._fernets = [Fernet(item.encode()) for item in values]
        self.fernet = MultiFernet(self._fernets)
        self.active_version = 1

    def encrypt(self, token: str) -> str:
        encrypted = self._fernets[0].encrypt(token.encode()).decode()
        # Version the ciphertext only when a rotation key ring is configured.
        # This keeps every existing one-key installation byte-compatible.
        return f"k{self.active_version}:{encrypted}" if len(self._fernets) > 1 else encrypted

    def decrypt(self, encrypted_token: str) -> str:
        value = str(encrypted_token or "")
        if value.startswith("k") and ":" in value:
            prefix, candidate = value.split(":", 1)
            if prefix[1:].isdigit():
                value = candidate
        try:
            return self.fernet.decrypt(value.encode()).decode()
        except InvalidToken:
            # Preserve the original exception type expected by callers while
            # avoiding inclusion of ciphertext in error messages.
            raise InvalidToken("Encrypted value cannot be decrypted by the configured key ring") from None


def extract_shop_id(shop: dict[str, Any]) -> int | None:
    for key in ("id", "shopId", "sellerId", "organizationId"):
        value = shop.get(key)
        if value is not None:
            try:
                return int(value)
            except (TypeError, ValueError):
                pass
    for value in shop.values():
        if isinstance(value, dict):
            nested = extract_shop_id(value)
            if nested is not None:
                return nested
    return None


def extract_shop_title(shop: dict[str, Any]) -> str:
    for key in ("title", "name", "shopTitle", "organizationName", "legalName"):
        value = shop.get(key)
        if value:
            return str(value)
    for value in shop.values():
        if isinstance(value, dict):
            nested = extract_shop_title(value)
            if nested and nested != "—":
                return nested
    return "—"
