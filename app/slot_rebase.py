"""Explicit consent to use a manually changed FBO reservation as a new baseline."""
from __future__ import annotations

import hashlib
import sqlite3
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from html import escape
from typing import Any

from aiogram.types import InlineKeyboardButton, InlineKeyboardMarkup

from app.slot_policy import UZT, slot_days, weekly_label
from uzum_cabinet import parse_slot_datetime

CHANGED = "reservation_changed_outside_bot"


def can_restart(conn: sqlite3.Connection, rid: int, owner: int, shop: int,
                active: set[str]) -> bool:
    """Read only for diagnostics, re-run under BEGIN IMMEDIATE before inserting."""
    item = conn.execute("SELECT * FROM fbo_slot_requests WHERE id=? AND shop_id=?", (rid, shop)).fetchone()
    if not item:
        return False
    row = dict(item)
    if (row.get("telegram_id") != owner or row.get("mode") != "earlier"
            or row.get("write_attempts") != 0):
        return False
    if row["status"] == "booked":
        # A manual move that already matched the request may also be improved.
        # Never offer to repeat a successful bot write.
        if not conn.execute(
            """SELECT 1 FROM fbo_slot_audit WHERE request_id=? AND action='booking_verified'
               AND outcome='moved_outside_bot'""", (rid,)
        ).fetchone():
            return False
    elif row["status"] != "failed" or row.get("last_error") != CHANGED:
        return False
    # Even cancellation of a newer search must not reactivate an old button.
    placeholders = ",".join("?" for _ in active)
    conflict = conn.execute(
        f"""SELECT 1 FROM fbo_slot_requests WHERE shop_id=? AND invoice_id=?
            AND (id>? OR status IN ({placeholders})) LIMIT 1""",
        (shop, row["invoice_id"], rid, *sorted(active)),
    ).fetchone()
    return not conflict


def button(rid: int, uz: bool, key: str = "check") -> InlineKeyboardMarkup:
    if key == "check":
        text = "🔎 Yangi bronni tekshirish" if uz else "🔎 Проверить новый резерв"
    else:
        text = "▶️ Oldinroq vaqtni qidirish" if uz else "▶️ Продолжить поиск раньше резерва"
    return InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(
        text=text, callback_data=f"fboslot:rebase:{rid}:{key}")]])


@dataclass(frozen=True)
class Offer:
    first: date
    last: date
    text: str
    key: str

    def request(self, row: dict[str, Any], slot: dict[str, Any]) -> dict[str, Any]:
        args = {k: row[k] for k in ("telegram_id", "shop_id", "invoice_id", "invoice_number",
                                    "stock_id", "pool_source", "time_from", "time_to")}
        return dict(args, restart_from=row["id"], mode="earlier", original_slot=slot,
                    date_from=self.first.isoformat(), date_to=self.last.isoformat(),
                    rolling_week=bool(row.get("rolling_week")))


def offer(row: dict[str, Any], slot: dict[str, Any], now: datetime, uz: bool,
          display: str) -> Offer | None:
    try:
        start, end = (parse_slot_datetime(slot.get(k)) for k in ("timeFrom", "timeTo"))
        if not start or not end or not now < start < end:
            return None
        # The previous terminal row records the *last* check, not today's window.
        first, last = slot_days(dict(row, status="searching"), now)
        opening, closing = (time.fromisoformat(row[k]) for k in ("time_from", "time_to"))
        if opening >= closing or first > last:
            return None
        local = now.astimezone(UZT)
        next_day = max(first, local.date())
        if datetime.combine(next_day, closing, UZT) <= local:
            next_day += timedelta(days=1)
        if next_day > last or datetime.combine(next_day, opening, UZT) >= start:
            return None
    except (ValueError, KeyError, TypeError, OverflowError):
        return None
    window = f"{first:%d.%m.%Y}–{last:%d.%m.%Y} · {row['time_from']}–{row['time_to']}"
    if row.get("rolling_week"):
        window += weekly_label(uz)
    # Bind confirmation to both ends of the window, the search criteria and the exact request.
    identity = tuple(row[k] for k in ("id", "telegram_id", "shop_id", "invoice_id", "stock_id", "pool_source"))
    data = (identity, start.astimezone(timezone.utc), end.astimezone(timezone.utc), window)
    key = hashlib.sha256(repr(data).encode()).hexdigest()[:16]
    title = "Uzum’da bron o‘zgardi. Qidiruv to‘xtadi." if uz else "Бронь в Uzum изменилась. Поиск остановлен."
    hint = ("Tasdiqlasangiz, bot oldinroq vaqt topganda bronni avtomatik ko‘chiradi." if uz else
            "После подтверждения бот автоматически перенесёт бронь, если найдёт более раннее окно.")
    text = (f"📅 <b>{title}</b>\n🏪 {int(row['shop_id'])} · №{escape(str(row['invoice_number']))}\n"
            f"🛟 {escape(display)}\n🔎 {escape(window)} (UTC+5)\n\n{hint}")
    return Offer(first, last, text, key)
