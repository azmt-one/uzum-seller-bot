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

    def skip(self, reason: str) -> None:
        self.counts[reason] += 1

    def result(self, slots: list[dict[str, Any]], matches: list[dict[str, Any]],
               now: datetime, started: float, parse: Callable[[Any], datetime | None]) -> None:
        c = self.counts
        c["ok"] += 1
        c["empty"] += int(not slots)
        c["hit"] += int(bool(matches))
        c["seen"] += len(slots)
        c["matched"] += len(matches)
        self.last_ok = stamp(now)
        self.latency = round((monotonic() - started) * 1000)
        future: list[datetime] = []
        for slot in slots:
            start, end = parse(slot.get("timeFrom")), parse(slot.get("timeTo"))
            if start and end and now < start < end:
                future.append(start)
        self.nearest = stamp(min(future, default=None))

    def lines(self) -> list[str]:
        c = self.counts
        later = c["seen"] - c["matched"] - sum(c[k] for k in ("past", "date", "hours", "midnight", "invalid"))
        return [
            f"Основной поиск с {self.since} · до перезапуска",
            f"Успешных ответов {c['ok']} · пустых {c['empty']} · с совпадением {c['hit']}",
            f"Последний успех {self.last_ok} · {self.latency} мс",
            f"Ближайшее начало в последнем успешном ответе до фильтров · {self.nearest}",
            f"Слотов с повторами {c['seen']} · подошло {c['matched']}",
            f"Отсев по дате {c['date']} · времени {c['hours']} · смене суток {c['midnight']}",
            f"Уже начались {c['past']} · не раньше резерва {later} · повреждены {c['invalid']}",
            f"Ошибки поиска и перепроверки · формат {c['slot_format']} · отказ Uzum {c['slot_rejected']}",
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
    lines = [
        f"🔎 Таймслоты · {shop} · #{rid} · Ташкент",
        f"№{escape(str(r['invoice_number'])[:40])} · {escape(str(r['mode']))} · {escape(str(r['status']))}",
        f"{escape(str(r['date_from']))} — {escape(str(r['date_to']))} · {escape(str(r['time_from']))}–{escape(str(r['time_to']))}",
        f"Проверок за всё время {int(r['attempts'] or 0)}",
    ]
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
