from __future__ import annotations

import re
from pathlib import Path


MAIN = Path("main.py")
MARKER = "FULL_TRIAL_R47_LOADED = True"


def replace_section(source: str, start: str, end: str, replacement: str) -> str:
    left = source.index(start)
    right = source.index(end, left)
    return source[:left] + replacement.rstrip() + "\n\n\n" + source[right:]


def main() -> None:
    source = MAIN.read_text(encoding="utf-8")
    if MARKER in source:
        print("full-trial patch already applied")
        return

    import_anchor = "from db import Database, TokenCipher\n"
    if import_anchor not in source:
        raise RuntimeError("db import anchor not found")
    source = source.replace(
        import_anchor,
        import_anchor
        + "from app.trial_access import reset_legacy_trials_once\n"
        + f"{MARKER}\n",
        1,
    )

    limited_start = "# Trial is intentionally useful but limited:"
    limited_end = "def subscription_access_level(telegram_id: int) -> str:"
    if limited_start in source:
        left = source.index(limited_start)
        right = source.index(limited_end, left)
        source = source[:left] + source[right:]

    source = replace_section(
        source,
        "def feature_access_allowed(telegram_id: int, feature: str) -> bool:",
        "def demo_remaining_text(telegram_id: int, lang: str | None = None) -> str:",
        '''def feature_access_allowed(telegram_id: int, feature: str) -> bool:
    """Active trial is a full product entitlement limited only by time."""
    _ = feature
    return subscription_access_level(telegram_id) in {"admin", "paid", "trial"}
''',
    )

    source = replace_section(
        source,
        "async def require_premium_subscription(",
        "def admin_only(telegram_id: int) -> bool:",
        '''async def require_premium_subscription(
    message: Message,
    telegram_id: int | None = None,
) -> bool:
    """Allow admin, paid and active-trial users to use full product features."""
    if telegram_id is None:
        telegram_id = upsert_from_message(message)
    telegram_id = int(telegram_id)
    if subscription_access_level(telegram_id) in {"admin", "paid", "trial"}:
        return True
    await answer_message(
        message,
        tr_user(telegram_id, "access_limited"),
        reply_markup=menu_for_message(message),
    )
    return False
''',
    )

    source = replace_section(
        source,
        "def demo_status_banner(telegram_id: int, lang: str | None = None) -> str:",
        "_TRIAL_NOTICE_COLUMNS = {",
        '''def demo_status_banner(telegram_id: int, lang: str | None = None) -> str:
    lang = normalize_lang(lang or get_user_language(telegram_id))
    remaining = demo_remaining_text(telegram_id, lang)
    if lang == "uz":
        return (
            "🎁 <b>Bepul to‘liq demo-kirish</b>\\n"
            f"Qoldi: <b>{remaining}</b>\\n"
            "Demo davomida Seller Pro'ning barcha imkoniyatlari ochiq."
        )
    return (
        "🎁 <b>Бесплатный полный демо-доступ</b>\\n"
        f"Осталось: <b>{remaining}</b>\\n"
        "Во время демо доступны все возможности Seller Pro."
    )
''',
    )

    # Do not route active trial users to legacy restricted keyboards.
    menu_start = source.index("def main_menu_for_user(")
    menu_end = source.index("def sales_menu_for_user(", menu_start)
    menu = source[menu_start:menu_end]
    menu = menu.replace(
        '            if access_level == "trial":\n                return TRIAL_MAIN_MENU_UZ_CONNECTED\n',
        "",
        1,
    )
    menu = menu.replace(
        '        if access_level == "trial":\n            return TRIAL_MAIN_MENU_RU_CONNECTED\n',
        "",
        1,
    )
    if "TRIAL_MAIN_MENU" in menu:
        raise RuntimeError("trial main menu route still present")
    source = source[:menu_start] + menu + source[menu_end:]

    source = replace_section(
        source,
        "def sales_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:",
        "def today_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:",
        '''def sales_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return SALES_MENU_UZ if get_user_language(telegram_id) == "uz" else SALES_MENU_RU
''',
    )

    source = replace_section(
        source,
        "def settings_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:",
        "def finance_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:",
        '''def settings_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    if telegram_id is not None:
        level = subscription_access_level(int(telegram_id))
        if level in {"pending", "expired", "blocked"} and _user_has_uzum_connection(telegram_id):
            return LIMITED_MAIN_MENU_UZ_CONNECTED if get_user_language(telegram_id) == "uz" else LIMITED_MAIN_MENU_RU_CONNECTED
    return SETTINGS_MENU_UZ if get_user_language(telegram_id) == "uz" else SETTINGS_MENU_RU
''',
    )

    # Central middleware: trial bypasses the legacy limited-access filter.
    mw_start = source.index("class TrialFeatureMiddleware(BaseMiddleware):")
    mw_end = source.index("class UserConcurrencyMiddleware(BaseMiddleware):", mw_start)
    middleware = source[mw_start:mw_end]
    old_middleware_gate = 'if level in {"admin", "paid"}:'
    if old_middleware_gate not in middleware:
        raise RuntimeError("trial middleware gate not found")
    middleware = middleware.replace(
        old_middleware_gate,
        'if level in {"admin", "paid", "trial"}:',
        1,
    )
    source = source[:mw_start] + middleware + source[mw_end:]

    # Feature call sites which used the paid-only helper are product gates, not
    # billing checks. Keep the helper definition paid-only but use active access
    # everywhere it was called.
    source = re.sub(
        r"(?<!def )\bhas_paid_subscription\(",
        "has_active_subscription(",
        source,
    )

    # Menus, start/help text and background premium jobs using access_level must
    # run for an active trial as well.
    source = source.replace(
        'access_level in {"admin", "paid"}',
        'access_level in {"admin", "paid", "trial"}',
    )

    # Legacy copy must no longer advertise the trial as feature-limited.
    for old, new in (
        ("Ограниченный бесплатный демо-доступ", "Бесплатный полный демо-доступ"),
        ("Ограниченное бесплатное демо", "Полный бесплатный демо-доступ"),
        ("ограниченного бесплатного демо", "полного бесплатного демо"),
        ("ограниченного демо-доступа", "полного демо-доступа"),
        ("Cheklangan bepul demo-kirish", "Bepul to‘liq demo-kirish"),
        ("Cheklangan bepul demo", "Bepul to‘liq demo"),
        ("cheklangan bepul demo", "to‘liq bepul demo"),
        ("cheklangan demo", "to‘liq demo"),
        (
            "3 ta asosiy imkoniyat ochiq. Qolganlari to‘liq obunada.",
            "Demo davomida barcha Seller Pro imkoniyatlari ochiq.",
        ),
        (
            "Открыты 3 базовые функции. Остальные доступны по подписке.",
            "Во время демо доступны все возможности Seller Pro.",
        ),
        (
            "Qolgan imkoniyatlar to‘liq obunada ochiladi.",
            "Demo davomida barcha Seller Pro imkoniyatlari ochiq.",
        ),
        (
            "Остальные возможности доступны по подписке.",
            "Во время демо доступны все возможности Seller Pro.",
        ),
    ):
        source = source.replace(old, new)

    # Make the subscription screen explicit about the new policy.
    source = source.replace(
        "ulangandan keyin boshlanadi; bugungi savdo, savdo xabarlari va kechagi hisobot ochiq.",
        "ulangandan keyin boshlanadi; demo davomida barcha Seller Pro imkoniyatlari ochiq.",
    )
    source = source.replace(
        "успешного подключения магазина; доступны продажи за сегодня, уведомления о продажах ",
        "успешного подключения магазина; во время демо доступны все возможности Seller Pro. ",
    )

    # One-time reset after historical redemption backfill. The helper skips active
    # paid, staff/admin and manually blocked users and writes a durable marker.
    reset_anchor = '''logging.info(
    "DEMO_R23_BACKFILL users=%s tokens=%s shops=%s decrypt_failed=%s",
    _demo_backfill_stats["users"],
    _demo_backfill_stats["tokens"],
    _demo_backfill_stats["shops"],
    _demo_backfill_stats["decrypt_failed"],
)
'''
    if reset_anchor not in source:
        raise RuntimeError("demo backfill startup anchor not found")
    reset_code = reset_anchor + '''_full_trial_reset_stats = reset_legacy_trials_once(
    db.connect,
    trial_days=TRIAL_DAYS,
    excluded_telegram_ids=all_admin_ids(),
)
logging.info(
    "FULL_TRIAL_RESET applied=%s reset=%s skipped_paid=%s skipped_blocked=%s skipped_admin=%s",
    _full_trial_reset_stats["applied"],
    _full_trial_reset_stats["reset"],
    _full_trial_reset_stats["skipped_paid"],
    _full_trial_reset_stats["skipped_blocked"],
    _full_trial_reset_stats["skipped_admin"],
)
'''
    source = source.replace(reset_anchor, reset_code, 1)

    # Old keyboards already cached by Telegram may still send the lock button.
    old_handler = '''@dp.message(F.text.in_({"🔒 Остальные возможности", "🔒 Boshqa imkoniyatlar"}))
async def button_demo_capabilities(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    await send_trial_premium_locked(message, telegram_id)
'''
    new_handler = '''@dp.message(F.text.in_({"🔒 Остальные возможности", "🔒 Boshqa imkoniyatlar"}))
async def button_demo_capabilities(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if subscription_access_level(telegram_id) == "trial":
        await answer_message(
            message,
            demo_status_banner(telegram_id),
            reply_markup=main_menu_for_user(telegram_id),
        )
        return
    await send_trial_premium_locked(message, telegram_id)
'''
    if old_handler in source:
        source = source.replace(old_handler, new_handler, 1)

    if "TRIAL_ALLOWED_FEATURES" in source:
        raise RuntimeError("legacy feature allowlist remains in main.py")
    if "_full_trial_reset_stats = reset_legacy_trials_once(" not in source:
        raise RuntimeError("trial reset hook missing")

    MAIN.write_text(source, encoding="utf-8")
    print("full-trial main.py patch applied")


if __name__ == "__main__":
    main()
