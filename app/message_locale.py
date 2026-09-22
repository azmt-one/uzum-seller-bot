"""Recipient-aware UI rendering. Dynamic customer text is never translated."""

from __future__ import annotations

from typing import Any


def ui_text(lang: str, ru: str, uz: str) -> str:
    return uz if str(lang).strip().lower().startswith("uz") else ru


def money_text(value: float, lang: str = "ru") -> str:
    return f"{value:,.0f}".replace(",", " ") + ui_text(lang, " сум", " so‘m")


def message_recipient_id(message: Any) -> int | None:
    """For callback messages from the bot, the private chat is the recipient.

    Only UI rendering uses this helper. Authorization must use the update's
    actual actor; a group ID or bot sender must never become a user identity.
    """
    chat = getattr(message, "chat", None)
    chat_id = getattr(chat, "id", None)
    if (
        chat_id is not None
        and int(chat_id) > 0
        and getattr(chat, "type", "private") == "private"
    ):
        return int(chat_id)
    sender = getattr(message, "from_user", None)
    if sender is not None and not getattr(sender, "is_bot", False):
        return int(sender.id)
    return None


def subscription_digest_text(
    rows: list[dict[str, Any]], created: int = 0, *, lang: str = "ru"
) -> str:
    title = ui_text(lang, "🔐 <b>Контроль подписок</b>", "🔐 <b>Obunalar nazorati</b>")
    if not rows:
        return (
            title
            + "\n\n"
            + ui_text(
                lang,
                "✅ Сейчас нет подписок, требующих внимания.",
                "✅ Hozir e’tibor talab qiladigan obunalar yo‘q.",
            )
        )
    counts = {
        key: sum(row.get("milestone") == key for row in rows)
        for key in ("expired", "d1", "d3", "d7")
    }
    lines = [
        title,
        "",
        ui_text(lang, "Всего требуют внимания: ", "E’tibor talab qiladi: ")
        + f"<b>{len(rows)}</b>",
    ]
    lines.extend(
        [
            ui_text(lang, "🚨 Просрочены: ", "🚨 Muddati tugagan: ")
            + f"<b>{counts['expired']}</b>  ·  "
            + ui_text(lang, "🔴 до 1 дня: ", "🔴 1 kungacha: ")
            + f"<b>{counts['d1']}</b>",
            ui_text(lang, "🟠 до 3 дней: ", "🟠 3 kungacha: ")
            + f"<b>{counts['d3']}</b>  ·  "
            + ui_text(lang, "🟡 до 7 дней: ", "🟡 7 kungacha: ")
            + f"<b>{counts['d7']}</b>",
        ]
    )
    if created:
        lines.append(
            ui_text(lang, "🆕 Новых сегодня: ", "🆕 Bugun yangi: ")
            + f"<b>{created}</b>"
        )
    lines.extend(
        [
            "",
            ui_text(
                lang,
                "Выберите клиента кнопкой ниже. Ничего не отправится без вашего подтверждения.",
                "Quyidagi tugma orqali mijozni tanlang. Tasdiqlamaguningizcha xabar yuborilmaydi.",
            ),
        ]
    )
    return "\n".join(lines)


def notification_status_text(
    *,
    kind: str,
    enabled: bool,
    initialized: bool,
    shops: int,
    shop_id: int,
    interval: int,
    lang: str,
) -> str:
    titles = {
        "orders": (
            "🔔 Уведомления о новых заказах",
            "🔔 Yangi buyurtmalar xabarnomalari",
        ),
        "sales": ("💸 Уведомления о новых продажах", "💸 Yangi savdolar xabarnomalari"),
        "stock": (
            "📦 Уведомления об изменении остатков",
            "📦 Qoldiq o‘zgarishi xabarnomalari",
        ),
    }
    hints = {
        "orders": (
            "Бот уведомит, когда появится новый заказ со статусом <code>CREATED</code>.",
            "<code>CREATED</code> holatidagi yangi buyurtma paydo bo‘lsa, bot xabar beradi.",
        ),
        "sales": (
            "Бот смотрит Finance API за сегодня. Если Finance API отдаёт продажу с задержкой, уведомление тоже придёт с задержкой.",
            "Bot bugungi savdolarni Finance API orqali tekshiradi. Uzum ma’lumotni kechiktirsa, xabar ham kechroq keladi.",
        ),
        "stock": (
            "Бот сравнивает <b>FBO</b>, <b>FBS/DBS</b> и <b>общий остаток</b>. Так можно поймать FBO-продажи, даже если Finance API показывает нули.",
            "Bot <b>FBO</b>, <b>FBS/DBS</b> va <b>jami qoldiqni</b> solishtiradi. Finance API hali savdoni ko‘rsatmasa ham, qoldiq o‘zgarishi ko‘rinadi.",
        ),
    }
    state = (
        ui_text(lang, "все магазины инициализированы", "barcha do‘konlar tekshirilgan")
        if initialized
        else ui_text(
            lang,
            "инициализация при следующей проверке",
            "keyingi tekshiruvda boshlanadi",
        )
    )
    status = (
        ui_text(lang, "✅ включены", "✅ yoqilgan")
        if enabled
        else ui_text(lang, "❌ выключены", "❌ o‘chirilgan")
    )
    return "\n".join(
        [
            f"<b>{ui_text(lang, *titles[kind])}</b>",
            "",
            ui_text(lang, "Статус: ", "Holat: ") + status,
            ui_text(lang, "Магазинов под наблюдением: ", "Kuzatuvdagi do‘konlar: ")
            + f"<b>{shops}</b>",
            ui_text(lang, "Активный в меню: ", "Menyuda tanlangan: ")
            + f"<code>{shop_id}</code>",
            ui_text(lang, "Проверка каждые: ", "Tekshiruv oralig‘i: ")
            + f"<b>{interval}</b> "
            + ui_text(lang, "сек.", "soniya"),
            ui_text(lang, "Состояние: ", "Tekshiruv holati: ") + state,
            "",
            ui_text(lang, *hints[kind]),
        ]
    )


def dashboard_text(
    *,
    shop_id: int,
    sales_7: dict[str, Any],
    sales_30: dict[str, Any],
    counts: dict[str, Any],
    stock: dict[str, Any],
    threshold: int,
    lang: str,
) -> str:
    def label(ru: str, uz: str) -> str:
        return ui_text(lang, ru, uz)

    def money(value: Any, complete: bool) -> str:
        return (
            money_text(float(value), lang)
            if complete and value is not None
            else label("временно недоступно", "vaqtincha mavjud emas")
        )

    def count(value: Any) -> str:
        return (
            str(int(value))
            if value is not None
            else label("— (не удалось проверить)", "— (tekshirib bo‘lmadi)")
        )

    active = [counts.get(status) for status in ("CREATED", "PACKING")]
    active_orders = (
        sum(int(value or 0) for value in active)
        if all(value is not None for value in active)
        else None
    )
    unit = label("шт.", "dona")
    lines = [
        label("📈 <b>Сводка магазина</b>", "📈 <b>Do‘kon xulosasi</b>"),
        label("Магазин: ", "Do‘kon: ") + f"<code>{shop_id}</code>",
        "",
        label("💰 <b>Продажи Finance API</b>", "💰 <b>Finance API savdolari</b>"),
    ]
    for days, stats in ((7, sales_7), (30, sales_30)):
        lines.append(
            f"• {days} "
            + label("дней: ", "kun: ")
            + f"<b>{money(stats.get('revenue'), bool(stats.get('revenue_complete')))}</b> / "
            + label("строк: ", "qatorlar: ")
            + f"<b>{stats['active_rows']}</b>"
        )
        if days == 7:
            lines.append(
                label("• Возвращено за 7 дней: ", "• 7 kunda qaytarilgan: ")
                + f"<b>{float(stats.get('returns') or 0):.0f} {unit}</b>"
            )
    lines.extend(
        [
            "",
            label(
                "🛒 <b>Заказы FBS/DBS за 7 дней</b>",
                "🛒 <b>7 kunlik FBS/DBS buyurtmalar</b>",
            ),
        ]
    )
    for ru, uz, value in (
        ("Активные статусы", "Faol holatlar", active_orders),
        ("Завершено", "Yakunlangan", counts.get("COMPLETED")),
        ("Отменено", "Bekor qilingan", counts.get("CANCELED")),
    ):
        lines.append(f"• {label(ru, uz)}: <b>{count(value)}</b>")
    lines.extend(
        [
            label(
                "• Возвраты: <b>см. данные Finance выше</b>",
                "• Qaytarishlar: <b>yuqoridagi Finance ma’lumotlarida</b>",
            ),
            "",
            label("📦 <b>Остатки</b>", "📦 <b>Qoldiqlar</b>"),
            label("• Карточек / SKU-вариантов: ", "• Kartochkalar / SKU variantlari: ")
            + f"<b>{int(stock['total_products'])} / {int(stock['total_skus'])}</b>",
            label("• Доступно к продаже: ", "• Sotuvga mavjud: ")
            + f"<b>{float(stock['total_units']):.0f} {unit}</b>",
            label("• Физически на складах: ", "• Omborlarda jismonan bor: ")
            + f"<b>{float(stock['physical_units']):.0f} {unit}</b> (FBO {float(stock['physical_fbo_units']):.0f} / FBS/DBS {float(stock['physical_fbs_units']):.0f})",
            label("• Недоступно к продаже: ", "• Sotuvga mavjud emas: ")
            + f"<b>{float(stock['unavailable_units']):.0f} {unit}</b> · SKU: {int(stock['unavailable_count'])}; "
            + label("заблокировано SKU: ", "bloklangan SKU: ")
            + f"<b>{int(stock['blocked_count'])}</b>",
            label("• SKU с доступным остатком: ", "• Sotuvga qoldig‘i bor SKU: ")
            + f"<b>{int(stock['with_stock_count'])}</b>",
            label("• Заканчиваются ≤ ", "• Tugayotgan ≤ ")
            + f"{threshold}: <b>{int(stock['low_count'])}</b>",
            label("• Нет в наличии: ", "• Mavjud emas: ")
            + f"<b>{int(stock['zero_count'])}</b>",
            label(
                "• Текущая стоимость доступного остатка: ",
                "• Sotuvga mavjud qoldiq qiymati: ",
            )
            + f"<b>{money(stock.get('stock_value'), bool(stock.get('stock_value_complete')))}</b>",
            "",
            label(
                "ℹ️ <i>Заблокированные, архивные и находящиеся на модерации товары не входят в доступный остаток, но остаются в физическом.</i>",
                "ℹ️ <i>Bloklangan, arxivdagi va moderatsiyadagi tovarlar sotuvga mavjud qoldiqqa kirmaydi, ammo jismoniy qoldiqda qoladi.</i>",
            ),
            "",
            label(
                "Подробнее: <b>💰 Продажи</b>, <b>📦 Склад</b>, <b>📊 Отчёты</b> или <b>☰ Ещё</b>.",
                "Batafsil: <b>💰 Savdo</b>, <b>📦 Ombor</b>, <b>📊 Hisobotlar</b> yoki <b>☰ Yana</b>.",
            ),
        ]
    )
    return "\n".join(lines)
