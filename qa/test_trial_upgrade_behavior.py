from __future__ import annotations

import sqlite3
from datetime import datetime, timedelta, timezone
from pathlib import Path

import trial_upgrade

UTC = timezone.utc
NOW = datetime(2026, 8, 8, 17, 0, 0, tzinfo=UTC)


class TempDb:
    def __init__(self, path: Path) -> None:
        self.path = str(path)

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.path)
        conn.row_factory = sqlite3.Row
        return conn


def to_db(value: datetime | None) -> str | None:
    return value.astimezone(UTC).isoformat(timespec="seconds") if value else None


def from_db(value: object) -> datetime | None:
    if value in (None, ""):
        return None
    parsed = datetime.fromisoformat(str(value))
    return parsed if parsed.tzinfo else parsed.replace(tzinfo=UTC)


def init_schema(db: TempDb) -> None:
    with db.connect() as conn:
        conn.executescript(
            """
            CREATE TABLE users (
                telegram_id INTEGER PRIMARY KEY,
                username TEXT,
                first_name TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                trial_started_at TEXT,
                trial_until TEXT,
                trial_used INTEGER DEFAULT 0
            );
            CREATE TABLE subscriptions (
                telegram_id INTEGER PRIMARY KEY,
                trial_started_at TEXT,
                trial_until TEXT,
                subscription_until TEXT,
                blocked INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE trial_redemptions (
                telegram_id INTEGER PRIMARY KEY,
                started_at TEXT NOT NULL,
                trial_until TEXT NOT NULL
            );
            CREATE TABLE trial_notice_state (
                telegram_id INTEGER PRIMARY KEY,
                connected_notice_sent_at TEXT,
                day_before_notice_sent_at TEXT,
                expired_notice_sent_at TEXT,
                updated_at TEXT NOT NULL
            );
            """
        )


def seed_trial(
    db: TempDb,
    telegram_id: int,
    *,
    trial_started: datetime,
    trial_until: datetime,
    paid_until: datetime | None = None,
    blocked: int = 0,
) -> None:
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO users (
                telegram_id, created_at, updated_at,
                trial_started_at, trial_until, trial_used
            ) VALUES (?, ?, ?, ?, ?, 1)
            """,
            (
                telegram_id,
                to_db(trial_started),
                to_db(trial_started),
                to_db(trial_started),
                to_db(trial_until),
            ),
        )
        conn.execute(
            """
            INSERT INTO subscriptions (
                telegram_id, trial_started_at, trial_until, subscription_until,
                blocked, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                telegram_id,
                to_db(trial_started),
                to_db(trial_until),
                to_db(paid_until),
                blocked,
                to_db(trial_started),
                to_db(trial_started),
            ),
        )
        conn.execute(
            "INSERT INTO trial_redemptions VALUES (?, ?, ?)",
            (telegram_id, to_db(trial_started), to_db(trial_until)),
        )
        conn.execute(
            "INSERT INTO trial_notice_state VALUES (?, ?, ?, ?, ?)",
            (
                telegram_id,
                to_db(trial_started),
                to_db(trial_started),
                to_db(trial_started),
                to_db(trial_started),
            ),
        )


def read_subscription(db: TempDb, telegram_id: int) -> dict[str, object]:
    with db.connect() as conn:
        row = conn.execute(
            "SELECT * FROM subscriptions WHERE telegram_id = ?",
            (telegram_id,),
        ).fetchone()
    assert row is not None
    return dict(row)


def run_reset(db: TempDb, *, admins: set[int] | None = None) -> int:
    admin_ids = admins or set()
    return trial_upgrade.apply_full_trial_reset_once(
        db,
        lambda: NOW,
        to_db,
        from_db,
        lambda telegram_id: telegram_id in admin_ids,
    )


def test_active_and_expired_trials_receive_fresh_three_days(tmp_path: Path) -> None:
    db = TempDb(tmp_path / "bot.db")
    init_schema(db)
    seed_trial(
        db,
        101,
        trial_started=NOW - timedelta(days=1),
        trial_until=NOW + timedelta(hours=6),
    )
    seed_trial(
        db,
        102,
        trial_started=NOW - timedelta(days=10),
        trial_until=NOW - timedelta(days=7),
        blocked=1,
    )

    assert run_reset(db) == 2
    expected_until = NOW + timedelta(days=3)
    for telegram_id in (101, 102):
        row = read_subscription(db, telegram_id)
        assert from_db(row["trial_started_at"]) == NOW
        assert from_db(row["trial_until"]) == expected_until
        assert int(row["blocked"] or 0) == 0
        with db.connect() as conn:
            notice = conn.execute(
                "SELECT * FROM trial_notice_state WHERE telegram_id = ?",
                (telegram_id,),
            ).fetchone()
        assert notice is not None
        assert notice["connected_notice_sent_at"] is None
        assert notice["day_before_notice_sent_at"] is None
        assert notice["expired_notice_sent_at"] is None


def test_active_paid_subscription_is_not_changed(tmp_path: Path) -> None:
    db = TempDb(tmp_path / "bot.db")
    init_schema(db)
    old_trial_until = NOW - timedelta(days=2)
    paid_until = NOW + timedelta(days=30)
    seed_trial(
        db,
        201,
        trial_started=NOW - timedelta(days=5),
        trial_until=old_trial_until,
        paid_until=paid_until,
    )

    assert run_reset(db) == 0
    row = read_subscription(db, 201)
    assert from_db(row["trial_until"]) == old_trial_until
    assert from_db(row["subscription_until"]) == paid_until


def test_admin_is_not_changed(tmp_path: Path) -> None:
    db = TempDb(tmp_path / "bot.db")
    init_schema(db)
    old_until = NOW - timedelta(days=1)
    seed_trial(
        db,
        301,
        trial_started=NOW - timedelta(days=4),
        trial_until=old_until,
    )

    assert run_reset(db, admins={301}) == 0
    assert from_db(read_subscription(db, 301)["trial_until"]) == old_until


def test_reset_is_durable_and_runs_only_once(tmp_path: Path) -> None:
    db = TempDb(tmp_path / "bot.db")
    init_schema(db)
    seed_trial(
        db,
        401,
        trial_started=NOW - timedelta(days=8),
        trial_until=NOW - timedelta(days=5),
    )

    assert run_reset(db) == 1
    first_until = read_subscription(db, 401)["trial_until"]
    assert run_reset(db) == 0
    assert read_subscription(db, 401)["trial_until"] == first_until
    with db.connect() as conn:
        marker_count = conn.execute(
            "SELECT COUNT(*) FROM trial_upgrade_migrations WHERE key = ?",
            (trial_upgrade.MIGRATION_KEY,),
        ).fetchone()[0]
    assert marker_count == 1


def test_legacy_user_without_subscription_row_is_backfilled_and_reset(tmp_path: Path) -> None:
    db = TempDb(tmp_path / "bot.db")
    init_schema(db)
    old_started = NOW - timedelta(days=20)
    old_until = NOW - timedelta(days=17)
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO users (
                telegram_id, created_at, updated_at,
                trial_started_at, trial_until, trial_used
            ) VALUES (?, ?, ?, ?, ?, 1)
            """,
            (501, to_db(old_started), to_db(old_started), to_db(old_started), to_db(old_until)),
        )

    assert run_reset(db) == 1
    row = read_subscription(db, 501)
    assert from_db(row["trial_started_at"]) == NOW
    assert from_db(row["trial_until"]) == NOW + timedelta(days=3)
