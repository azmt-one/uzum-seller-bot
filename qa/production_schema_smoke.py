from __future__ import annotations

import os
import sqlite3
import tempfile
from pathlib import Path

from cryptography.fernet import Fernet

from app.healthcheck import DEFAULT_REQUIRED_WORKERS, main as healthcheck_main
from app.migrations import ensure_migration_table, utc_now_text
from app.observability import persist_worker_state
from app.release_r34 import (
    _migration_3401,
    apply_release_migrations,
)
from db import Database, TokenCipher


def main() -> None:
    with tempfile.TemporaryDirectory(prefix="sellerpro_schema_smoke_") as folder:
        database_path = Path(folder) / "production.db"
        database = Database(str(database_path))
        cipher = TokenCipher(Fernet.generate_key().decode())
        telegram_id = 770034
        token = "production-schema-smoke-token"

        database.upsert_user(
            telegram_id,
            username="schema_smoke",
            first_name="Schema",
        )
        database.save_connection(
            telegram_id,
            cipher.encrypt(token),
            [{"id": 113982, "title": "Smoke Shop"}],
        )

        # Reproduce the exact r34 upgrade path from the first release schema:
        # migration 3402 must preserve every existing broadcast draft.
        with database.connect() as connection:
            ensure_migration_table(connection)
            _migration_3401(connection)
            connection.execute(
                """
                INSERT INTO broadcast_campaigns (
                    actor_id, audience, language, body, status,
                    idempotency_key, created_at
                ) VALUES (?, 'active', 'all', ?, 'draft', ?, ?)
                """,
                (
                    telegram_id,
                    "Существующий текст",
                    "legacy-campaign",
                    utc_now_text(),
                ),
            )
            connection.execute(
                """
                INSERT INTO schema_migrations (version, name, applied_at)
                VALUES (3401, 'legacy r34 base', ?)
                """,
                (utc_now_text(),),
            )
            connection.commit()

        applied = apply_release_migrations(database.connect)
        if applied != [3402, 3403, 3404, 3405, 3406]:
            raise SystemExit(f"Unexpected migrations: {applied}")
        if apply_release_migrations(database.connect) != []:
            raise SystemExit("Release migrations are not idempotent")

        encrypted = database.get_encrypted_token(telegram_id)
        if not encrypted or cipher.decrypt(encrypted) != token:
            raise SystemExit("Encrypted Uzum connection did not survive migration")
        shops = database.list_shops(telegram_id)
        if [(int(row["shop_id"]), str(row["title"])) for row in shops] != [
            (113982, "Smoke Shop")
        ]:
            raise SystemExit("Shop connection did not survive migration")

        with database.connect() as connection:
            campaign = connection.execute(
                """
                SELECT body, body_ru, body_uz
                FROM broadcast_campaigns
                WHERE idempotency_key = 'legacy-campaign'
                """
            ).fetchone()
            integrity = connection.execute("PRAGMA integrity_check").fetchone()[0]
            migrations = {
                int(row[0])
                for row in connection.execute(
                    """
                    SELECT version FROM schema_migrations
                    WHERE version BETWEEN 3401 AND 3406
                    """
                ).fetchall()
            }
        if campaign is None or set(campaign) != {"Существующий текст"}:
            raise SystemExit("Localized broadcast migration lost legacy content")
        if integrity != "ok" or migrations != {
            3401,
            3402,
            3403,
            3404,
            3405,
            3406,
        }:
            raise SystemExit("Database integrity or migration history is invalid")

        for worker_name in DEFAULT_REQUIRED_WORKERS:
            persist_worker_state(
                database.connect,
                worker_name,
                "healthy",
                {"restarts": 0},
            )
        previous_database = os.environ.get("DB_PATH")
        previous_required = os.environ.get("HEALTH_REQUIRED_WORKERS")
        try:
            os.environ["DB_PATH"] = str(database_path)
            os.environ["HEALTH_REQUIRED_WORKERS"] = ",".join(
                sorted(DEFAULT_REQUIRED_WORKERS)
            )
            if healthcheck_main() != 0:
                raise SystemExit("Production healthcheck rejected a healthy database")
        finally:
            if previous_database is None:
                os.environ.pop("DB_PATH", None)
            else:
                os.environ["DB_PATH"] = previous_database
            if previous_required is None:
                os.environ.pop("HEALTH_REQUIRED_WORKERS", None)
            else:
                os.environ["HEALTH_REQUIRED_WORKERS"] = previous_required

        backup_path = Path(folder) / "restored.db"
        with database.connect() as source:
            destination = sqlite3.connect(backup_path)
            try:
                source.backup(destination)
            finally:
                destination.close()
        restored = Database(str(backup_path))
        restored_token = restored.get_encrypted_token(telegram_id)
        if not restored_token or cipher.decrypt(restored_token) != token:
            raise SystemExit(
                "SQLite backup restore lost the encrypted Uzum connection"
            )
        with restored.connect() as connection:
            if connection.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                raise SystemExit("Restored SQLite backup failed integrity check")
            if connection.execute(
                "SELECT COUNT(*) FROM schema_migrations"
            ).fetchone()[0] < 6:
                raise SystemExit("Restored SQLite backup lost migration history")

    print(
        "production schema smoke ok: encrypted connection, legacy data, "
        "migrations, integrity, healthcheck and backup restore"
    )


if __name__ == "__main__":
    main()
