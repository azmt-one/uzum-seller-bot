from __future__ import annotations

import sqlite3
from collections.abc import Callable
from datetime import datetime, timedelta, timezone
from typing import Any

Connect = Callable[[], sqlite3.Connection]


def _utc(value: datetime | None = None) -> datetime:
    current = value or datetime.now(timezone.utc)
    if current.tzinfo is None:
        current = current.replace(tzinfo=timezone.utc)
    return current.astimezone(timezone.utc)


def _parse_datetime(value: Any) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def _text(value: datetime) -> str:
    return _utc(value).isoformat(timespec="seconds")


def _field(row: Any, key: str, index: int) -> Any:
    if row is None:
        return None
    return row[key] if hasattr(row, "keys") else row[index]


def _new_subscription_until(
    row: Any,
    *,
    days: int,
    now: datetime,
) -> datetime:
    paid_until = _parse_datetime(_field(row, "subscription_until", 0))
    trial_until = _parse_datetime(_field(row, "trial_until", 1))
    return max(
        value
        for value in (now, paid_until, trial_until)
        if value is not None
    ) + timedelta(days=days)


def extend_subscription_atomic(
    connect: Connect,
    *,
    telegram_id: int,
    days: int,
    now: datetime | None = None,
) -> datetime:
    """Extend access under a write lock so concurrent updates cannot be lost."""

    normalized_days = max(1, int(days))
    current = _utc(now)
    connection = connect()
    try:
        connection.execute("BEGIN IMMEDIATE")
        row = connection.execute(
            """
            SELECT subscription_until, trial_until
            FROM subscriptions
            WHERE telegram_id = ?
            """,
            (int(telegram_id),),
        ).fetchone()
        if row is None:
            raise RuntimeError("Subscription row is missing")
        new_until = _new_subscription_until(
            row,
            days=normalized_days,
            now=current,
        )
        connection.execute(
            """
            UPDATE subscriptions
            SET subscription_until = ?, blocked = 0, updated_at = ?
            WHERE telegram_id = ?
            """,
            (_text(new_until), _text(current), int(telegram_id)),
        )
        connection.commit()
        return new_until
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def record_manual_payment_atomic(
    connect: Connect,
    *,
    telegram_id: int,
    amount: int,
    days: int,
    admin_id: int | None = None,
    comment: str = "",
    now: datetime | None = None,
) -> tuple[int, datetime]:
    """Record a manual payment and its access extension in one transaction."""

    normalized_days = int(days)
    normalized_amount = int(amount)
    if normalized_days <= 0:
        raise ValueError("Payment days must be positive")
    if normalized_amount < 0:
        raise ValueError("Payment amount cannot be negative")
    current = _utc(now)
    now_text = _text(current)
    connection = connect()
    try:
        connection.execute("BEGIN IMMEDIATE")
        row = connection.execute(
            """
            SELECT subscription_until, trial_until
            FROM subscriptions
            WHERE telegram_id = ?
            """,
            (int(telegram_id),),
        ).fetchone()
        if row is None:
            raise RuntimeError("Subscription row is missing")
        new_until = _new_subscription_until(
            row,
            days=normalized_days,
            now=current,
        )
        connection.execute(
            """
            UPDATE subscriptions
            SET subscription_until = ?, blocked = 0, updated_at = ?
            WHERE telegram_id = ?
            """,
            (_text(new_until), now_text, int(telegram_id)),
        )
        cursor = connection.execute(
            """
            INSERT INTO payment_history (
                telegram_id, amount, days, admin_id, comment, created_at
            ) VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                int(telegram_id),
                normalized_amount,
                normalized_days,
                int(admin_id) if admin_id is not None else None,
                str(comment or "").strip(),
                now_text,
            ),
        )
        if cursor.lastrowid is None:
            raise RuntimeError("Payment history insert did not return an id")
        payment_id = int(cursor.lastrowid)
        connection.execute(
            """
            UPDATE subscription_reminder_queue
            SET status = 'superseded', updated_at = ?
            WHERE telegram_id = ? AND status = 'pending'
            """,
            (now_text, int(telegram_id)),
        )
        connection.commit()
        return payment_id, new_until
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()
