"""FBO calendar and read-only search policies. All dates are local to Tashkent."""
from __future__ import annotations

import sqlite3
from datetime import date, datetime, timedelta, timezone
from typing import Any

UZT = timezone(timedelta(hours=5))


def slot_days(row: dict[str, Any], now: datetime) -> tuple[date, date]:
    if row.get("rolling_week") and row.get("status") not in {"failed", "cancelled", "booked", "expired"}:
        today = now.astimezone(UZT).date()
        return today, today + timedelta(days=6)
    if row.get("rolling_week") and row.get("last_window_start"):
        start = date.fromisoformat(str(row["last_window_start"]))
        return start, start + timedelta(days=6)
    return date.fromisoformat(str(row["date_from"])), date.fromisoformat(str(row["date_to"]))


def weekly_label(uz: bool) -> str:
    return " · har kuni keyingi 7 kun" if uz else " · каждый день сдвигаем на сутки"


def enable_week(conn: sqlite3.Connection, request_id: int, user: int, shop: int, now: datetime) -> bool:
    """Opt in only between checks. Never touch another user's request or a pending write."""
    local = now.astimezone(UZT)
    changed = conn.execute(
        """UPDATE fbo_slot_requests SET rolling_week=1
           WHERE id=? AND telegram_id=? AND shop_id=? AND status='searching'
             AND rolling_week=0 AND write_attempts=0 AND mode='earlier'
             AND date_to || ' ' || time_to > ?""",
        (request_id, user, shop, local.strftime("%Y-%m-%d %H:%M")),
    ).rowcount
    return changed == 1


def identity_matches(row: dict[str, Any], invoice: dict[str, Any]) -> bool:
    ids = [invoice[k] for k in ("id", "invoiceId") if invoice.get(k) is not None]
    shops = [invoice[k] for k in ("shopId", "shop_id") if invoice.get(k) is not None]
    if isinstance(invoice.get("shop"), dict) and invoice["shop"].get("id") is not None:
        shops.append(invoice["shop"]["id"])
    return (bool(ids) and all(str(v) == str(row["invoice_id"]) for v in ids)
            and all(str(v) == str(row["shop_id"]) for v in shops))


def search_delay(interval: int, elapsed: float, limited: bool) -> float:
    # Never catch up in bursts or deduct execution time during 429 recovery.
    return float(interval) if limited else max(interval / 2, interval - max(0.0, elapsed))
