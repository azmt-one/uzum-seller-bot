"""Language-aware health summary; technical identifiers are not translated."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from html import escape
from typing import Any


def build_admin_health_text(
    *, lang: str, workers: Sequence[Mapping[str, Any]], integrity: str,
    pending: int, dead: int, queue_depth: int, api: Mapping[str, Any],
    operations: Mapping[str, Any], live_booking: bool,
) -> str:
    uz = lang == "uz"

    def t(ru: str, uzbek: str) -> str:
        return uzbek if uz else ru

    worker_lines = [
        f"• <code>{escape(str(row['worker_name']))}</code>: "
        f"<b>{escape(str(row['state']))}</b> · "
        + t("перезапусков", "qayta ishga tushirishlar")
        + f" {int(row['restarts'])}"
        for row in workers
    ] or [t("• задачи ещё не запущены", "• vazifalar hali ishga tushmagan")]
    enabled = t("включена", "yoqilgan") if live_booking else t("выключена", "o‘chirilgan")
    ms = "ms" if uz else "мс"
    return "\n".join([
        "🩺 <b>" + t("Состояние Seller.pro.uz", "Seller.pro.uz holati") + "</b>",
        "",
        t("База", "Baza") + f": <b>{escape(integrity)}</b>",
        f"Outbox: <b>{pending}</b> " + t("ожидают", "kutilmoqda")
        + f" · <b>{dead}</b> dead-letter",
        t("Очередь Uzum API", "Uzum API navbati") + f": <b>{queue_depth}</b>",
        t("Uzum API за час", "Bir soatdagi Uzum API") + f": <b>{api['count']}</b> "
        + t("запросов", "so‘rov") + f" · p95 <b>{api['p95_ms']:.0f} {ms}</b> · "
        + t("очередь", "navbat") + f" p95 <b>{api['queue_wait_p95_ms']:.0f} {ms}</b> · "
        + t("ошибок", "xatolar") + f" <b>{api['error_count']}</b>",
        t("Клиентские действия за час", "Bir soatdagi mijoz amallari")
        + f": <b>{operations['count']}</b> · p95 <b>{operations['p95_ms']:.0f} {ms}</b>",
        t("Реальная бронь", "Haqiqiy band qilish") + f": <b>{enabled}</b>",
        "",
        *worker_lines,
    ])
