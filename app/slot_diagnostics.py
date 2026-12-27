"""Owner diagnostics for FBO. Keep only counts and timestamps, never payloads."""
from __future__ import annotations

import sqlite3
from collections import Counter, OrderedDict
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from html import escape
from time import monotonic
from typing import Any

from app.slot_policy import slot_days

UZT = timezone(timedelta(hours=5))


def stamp(value: datetime | None) -> str:
    return value.astimezone(UZT).strftime("%d.%m.%Y %H:%M:%S") if value else "—"


@dataclass
class SlotStats:
    counts: Counter[str] = field(default_factory=Counter)
    last_ok: str = "—"
    nearest: str = "—"
    latency: int = 0
    since: str = field(default_factory=lambda: stamp(datetime.now(UZT)))

    criteria: dict[str, Any] = field(default_factory=dict)
    last_query: str = "—"
    validation: str = "—"
    windows: list[str] = field(default_factory=list)
    verified_until: float = 0
    verified_key: tuple[Any, ...] = ()
    limited_until: float = 0
    last_start: float = 0
    gap: float = 0

    def failure(self, status: int) -> None:
        self.verified_until = 0
        if status == 429:
            self.counts["limited"] += 1
            self.limited_until = monotonic() + 300

    def query(self, row: dict[str, Any], now: datetime, *, recheck: bool = False) -> tuple[int, list[int], str, int]:
        shop, invoice = int(row["shop_id"]), int(row["invoice_id"])
        pool = str(row["pool_source"])
        start = now + timedelta(hours=1)
        ms = int(start.timestamp() * 1000)
        if not recheck:
            self.criteria = {k: row.get(k) for k in ("date_from", "date_to", "rolling_week", "time_from", "time_to")}
            started = monotonic()
            self.gap = started - self.last_start if self.last_start else 0
            self.last_start = started
        kind = "перепроверка" if recheck else "поиск"
        self.last_query = (
            f"{kind} · shop {shop} · invoiceIds [{invoice}] · poolSource {escape(pool[:40])}\n"
            f"timeFrom {ms} · {stamp(start)}"
        )
        return shop, [invoice], pool, ms

    def skip(self, reason: str) -> None:
        self.counts[reason] += 1

    def result(self, slots: list[dict[str, Any]], matches: list[dict[str, Any]],
               now: datetime, started: float, parse: Callable[[Any], datetime | None],
               reserve: dict[str, Any] | None = None) -> None:
        c = self.counts
        c["ok"] += 1
        c["empty"] += int(not slots)
        c["hit"] += int(bool(matches))
        c["seen"] += len(slots)
        c["matched"] += len(matches)
        self.last_ok = stamp(now)
        self.latency = round((monotonic() - started) * 1000)
        future: list[datetime] = []
        self.windows = []
        original = parse(reserve.get("timeFrom")) if reserve else None
        chosen = {id(item) for item in matches}
        first, last = slot_days(self.criteria, now) if self.criteria else (None, None)
        for slot in slots:
            start, end = parse(slot.get("timeFrom")), parse(slot.get("timeTo"))
            reason = "повреждено"
            if start and end and start < end:
                local = start.astimezone(UZT)
                finish = end.astimezone(UZT)
                if original and start == original:
                    c["reserve"] += 1
                    reason = "резерв"
                elif start <= now:
                    reason = "уже началось"
                else:
                    future.append(start)
                    c["alternative"] += 1
                    if id(slot) in chosen:
                        reason = "подходит"
                    elif first and last and not first <= local.date() <= last:
                        reason = "дата"
                    elif local.date() != finish.date():
                        reason = "смена суток"
                    elif original and start >= original:
                        reason = "не раньше"
                    else:
                        reason = "время"
            if len(self.windows) < 20:
                self.windows.append(f"{stamp(start)} – {stamp(end)} · {reason}")
        if len(slots) > 20:
            self.windows.append(f"Ещё окон {len(slots) - 20}")
        self.nearest = stamp(min(future, default=None))

    def lines(self) -> list[str]:
        c = self.counts
        later = c["seen"] - c["matched"] - sum(c[k] for k in ("past", "date", "hours", "midnight", "invalid"))
        return [
            f"Основной поиск с {self.since} · до перезапуска",
            f"Последний вызов списка · {self.last_query}",
            f"Сверка накладной · {self.validation}",
            f"Интервал двух последних запусков списка · {self.gap:.1f} с",
            f"Попыток записи {c['write']} · ошибок 429 при поиске {c['limited']}",
            f"Успешных ответов {c['ok']} · пустых {c['empty']} · с совпадением {c['hit']}",
            f"Последний успех {self.last_ok} · {self.latency} мс",
            f"Ближайшее другое окно в последнем ответе · {self.nearest}",
            f"Слотов с повторами {c['seen']} · подошло {c['matched']}",
            f"Из них резерв {c['reserve']} · другие будущие окна {c['alternative']}",
            "Причины отсева включают резерв",
            f"Отсев по дате {c['date']} · времени {c['hours']} · смене суток {c['midnight']}",
            f"Уже начались {c['past']} · не раньше резерва {later} · повреждены {c['invalid']}",
            f"Ошибки поиска и перепроверки · формат {c['slot_format']} · отказ Uzum {c['slot_rejected']}",
            "Последний успешный поиск · первые 20 окон",
            *(self.windows or ["—"]),
        ]


_stats: OrderedDict[int, SlotStats] = OrderedDict()


def slot_stats(request_id: int) -> SlotStats:
    if request_id not in _stats:
        if len(_stats) >= 512:
            _stats.popitem(last=False)
        _stats[request_id] = SlotStats()
    _stats.move_to_end(request_id)
    return _stats[request_id]


def report(conn: sqlite3.Connection, shop: int, request_id: int | None = None) -> str:
    row = conn.execute(
        """SELECT * FROM fbo_slot_requests WHERE shop_id=? AND (? IS NULL OR id=?)
           ORDER BY CASE WHEN status IN ('failed','cancelled','expired','booked') THEN 1 ELSE 0 END,
           updated_at DESC, id DESC LIMIT 1""", (shop, request_id, request_id)
    ).fetchone()
    if row is None:
        return "Заявка для этого магазина не найдена."
    r = dict(row)
    rid = int(r["id"])
    first, last = slot_days(r, datetime.now(UZT))
    lines = [
        f"🔎 Таймслоты · {shop} · #{rid} · Ташкент",
        f"№{escape(str(r['invoice_number'])[:40])} · {escape(str(r['mode']))} · {escape(str(r['status']))}",
        f"{first} — {last} · {escape(str(r['time_from']))}–{escape(str(r['time_to']))}",
        f"ID поставки {r.get('invoice_id', '—')} · склад {r.get('stock_id', '—')} · тип {escape(str(r.get('pool_source', '—'))[:40])}",
        "Период сдвигается ежедневно" if r.get("rolling_week") else "Фиксированные даты",
        f"Проверок за всё время {int(r['attempts'] or 0)}",
    ]
    if r.get("rolling_week") and r["status"] in {"booked", "expired", "failed", "cancelled"}:
        lines[4] = f"Исходный период {r['date_from']} — {r['date_to']}"
        lines[4] += " · выше период последней проверки" if r.get("last_window_start") else " · последний период неизвестен"
    if r["status"] == "failed":
        reasons = {
            "reservation_changed_outside_bot": "Резерв изменён вне бота",
            "reservation_removed": "В ответе нет резерва",
            "original_slot_missing": "Исходный резерв не сохранён",
            "invoice_stock_changed": "Не подтверждён склад или тип поставки",
            "invoice_not_reschedulable": "Перенос недоступен",
            "invoice_not_created": "Накладная не открыта для записи",
            "seller_access_inactive": "Нет активного доступа продавца",
            "manager_connection_required": "Требуется полное подключение",
            "invalid_criteria": "Некорректный период",
            "search_rejected:400:3": "Три отказа HTTP 400",
            "search_rejected:404:3": "Три отказа HTTP 404",
            "manual_recheck_no_reservation": "Перепроверка не подтвердила бронь",
        }
        lines.append("Причина остановки · " + reasons.get(str(r.get("last_error")), "не установлена"))
    lines.extend(_stats[rid].lines() if rid in _stats else ["После запуска пока нет статистики поиска."])
    counts: Counter[str] = Counter()
    for action, outcome, n in conn.execute(
        """SELECT action, outcome, COUNT(*) FROM fbo_slot_audit
           WHERE request_id=? GROUP BY action, outcome""", (rid,)
    ):
        if action in ("booking_conflict", "reschedule_conflict"):
            counts[outcome] += n
        else:
            counts[action] += n
    lines.extend([
        "По сохранённому журналу заявки",
        f"Исчезли при перепроверке {counts['slot_disappeared']} · отклонены при записи {counts['uzum_rejected_slot']}",
        f"Повторы из-за ошибок {counts['search_retry']} · паузы авторизации {counts['search_paused']}",
    ])
    try:
        codes = dict(conn.execute(
            """SELECT status_code, COUNT(*) FROM cabinet_api_audit
               WHERE shop_id=? AND endpoint LIKE '%/invoice/time-slot/get'
               AND created_at>=? GROUP BY status_code""",
            (shop, (datetime.now(timezone.utc) - timedelta(days=1)).isoformat(timespec="seconds")),
        ))
    except sqlite3.OperationalError:
        codes = {}
    lines.append("Запросы списка по всему магазину за 24 ч · журнал")
    lines.append(f"Всего {sum(codes.values())} · 401 × {codes.get(401, 0)} · 403 × {codes.get(403, 0)} · 429 × {codes.get(429, 0)}"
                 if codes else "Нет записей.")
    return "\n".join(lines)
