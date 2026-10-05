from __future__ import annotations

import asyncio
import json
import tempfile
import unittest
from datetime import timedelta
from pathlib import Path
from typing import Any
from unittest.mock import patch

import main
from uzum_cabinet import CabinetApiError


class FakeBot:
    def __init__(self) -> None:
        self.messages: list[tuple[int, str, Any]] = []

    async def send_message(
        self,
        telegram_id: int,
        text: str,
        reply_markup: Any = None,
    ) -> None:
        self.messages.append((int(telegram_id), str(text), reply_markup))


class FakeEditableMessage:
    def __init__(self) -> None:
        self.text = ""
        self.reply_markup: Any = None

    async def edit_text(
        self,
        text: str,
        reply_markup: Any = None,
    ) -> None:
        self.text = str(text)
        self.reply_markup = reply_markup


class FakeReplyCabinet:
    def __init__(
        self,
        error: Exception | None = None,
        response: Any | None = None,
    ) -> None:
        self.error = error
        self.response = (
            {"success": True}
            if response is None
            else response
        )
        self.calls: list[tuple[str, str, Any]] = []
        self.languages: list[str | None] = []

    async def request(
        self,
        method: str,
        path: str,
        payload: Any | None = None,
        *,
        audit_shop_id: int | None = None,
        accept_language: str | None = None,
    ) -> dict[str, bool]:
        self.calls.append((method, path, payload))
        self.languages.append(accept_language)
        if self.error is not None:
            raise self.error
        return self.response


def _review(review_id: str, text: str) -> dict[str, Any]:
    return {
        "reviewId": review_id,
        "rating": 5,
        "comment": text,
        "productTitle": "Тестовый товар",
        "customerName": "Покупатель",
        "createdAt": "2026-07-27T12:00:00+05:00",
    }


class ReviewFlowTests(unittest.TestCase):
    def setUp(self) -> None:
        main.init_cabinet_review_tables()
        main.init_language_tables()
        with main.db.connect() as connection:
            connection.execute("DELETE FROM cabinet_review_items")
            connection.execute("DELETE FROM cabinet_review_scopes")
            connection.execute("DELETE FROM review_reply_preferences")
            connection.execute("DELETE FROM review_reply_templates")
            connection.execute("DELETE FROM review_auto_reply_claims")
            connection.commit()
        self.telegram_id = 790001
        self.shop_id = 5937
        # This fixture replaces the authorized watcher group. Model its
        # ownership/subscription as well when the outbox rechecks delivery.
        ownership = patch.object(
            main, "_user_has_shop",
            side_effect=lambda user, shop: (user, shop) == (self.telegram_id, self.shop_id),
        )
        ownership.start()
        self.addCleanup(ownership.stop)
        entitlement = patch.object(main, "feature_access_allowed", return_value=True)
        entitlement.start()
        self.addCleanup(entitlement.stop)
        main.set_shop_connection_mode(
            self.telegram_id,
            self.shop_id,
            main.CONNECTION_MODE_MANAGER,
            verified_by=self.telegram_id,
        )
        main.ensure_product_settings(self.telegram_id)
        main.update_product_setting(
            self.telegram_id,
            "notify_reviews",
            1,
        )
        self.original_bot = main.bot
        self.original_groups = main.connected_watch_groups
        self.original_loader = main.get_reviews_from_cabinet
        self.original_get_cabinet = main.get_fbo_cabinet_client
        self.original_client = main._FBO_CABINET_CLIENT
        self.original_visible = main._cabinet_review_answer_visible
        self.original_seller_cache = dict(main._CABINET_REVIEW_SELLER_CACHE)
        self.original_fetch_cache = dict(main._CABINET_REVIEW_FETCHER.cache)
        self.original_fetch_locks = dict(main._CABINET_REVIEW_FETCHER.locks)
        main._CABINET_REVIEW_FETCHER.cache.clear()
        main._CABINET_REVIEW_FETCHER.locks.clear()
        self.fake_bot = FakeBot()
        main.bot = self.fake_bot
        main.connected_watch_groups = lambda *fields, **kwargs: [
            {
                "shop_id": self.shop_id,
                "telegram_ids": [self.telegram_id],
            }
        ]
        main.get_fbo_cabinet_client = lambda: object()

    def tearDown(self) -> None:
        main.bot = self.original_bot
        main.connected_watch_groups = self.original_groups
        main.get_reviews_from_cabinet = self.original_loader
        main.get_fbo_cabinet_client = self.original_get_cabinet
        main._FBO_CABINET_CLIENT = self.original_client
        main._cabinet_review_answer_visible = self.original_visible
        main._CABINET_REVIEW_SELLER_CACHE.clear()
        main._CABINET_REVIEW_SELLER_CACHE.update(
            self.original_seller_cache
        )
        main._CABINET_REVIEW_FETCHER.cache.clear()
        main._CABINET_REVIEW_FETCHER.cache.update(self.original_fetch_cache)
        main._CABINET_REVIEW_FETCHER.locks.clear()
        main._CABINET_REVIEW_FETCHER.locks.update(self.original_fetch_locks)

    def test_duplicate_review_refreshes_share_one_cabinet_scan(self) -> None:
        calls: list[tuple[int, int]] = []
        cabinet = object()
        main.get_fbo_cabinet_client = lambda: cabinet

        async def loader(
            shop_id: int,
            *,
            page: int,
            size: int,
            **kwargs: Any,
        ):
            del shop_id, kwargs
            calls.append((page, size))
            await asyncio.sleep(0)
            return [_review("cached-1", "Отзыв")], "reviews", None, "42"

        main.get_reviews_from_cabinet = loader

        async def scenario() -> None:
            first, second = await asyncio.gather(
                main.get_all_reviews_from_cabinet(self.shop_id, size=20),
                main.get_all_reviews_from_cabinet(self.shop_id, size=20),
            )
            self.assertEqual(first[0][0]["reviewId"], "cached-1")
            self.assertEqual(second[0][0]["reviewId"], "cached-1")
            await main.get_all_reviews_from_cabinet(
                self.shop_id,
                size=20,
                force_refresh=True,
            )

        asyncio.run(scenario())

        self.assertEqual(calls, [(0, 20), (0, 20)])

    def test_menu_uses_stored_reviews_during_first_page_429(self) -> None:
        main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            _review("stored-429", "Сохранённый отзыв"),
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=True,
        )

        async def limited(*args: Any, **kwargs: Any):
            del args, kwargs
            return (
                [],
                "/seller/product-reviews?page=0&size=20",
                "Uzum cabinet error 429: Too Many Requests",
                "42",
            )

        target = FakeEditableMessage()
        with patch.object(main, "get_all_reviews_from_cabinet", limited):
            asyncio.run(
                main._render_reviews_menu(
                    target,
                    self.telegram_id,
                    self.shop_id,
                    edit=True,
                    force_refresh=True,
                )
            )

        self.assertIn("показаны ранее загруженные отзывы", target.text)
        self.assertNotIn("Сейчас не удалось загрузить отзывы", target.text)
        self.assertIsNotNone(target.reply_markup)

    def test_list_request_matches_current_cabinet_protocol(self) -> None:
        fake = FakeReplyCabinet(
            response={
                "payload": [
                    _review("98123", "Новый отзыв"),
                ]
            }
        )
        main._FBO_CABINET_CLIENT = fake
        main.get_fbo_cabinet_client = lambda: fake
        main._CABINET_REVIEW_SELLER_CACHE[self.shop_id] = "42"

        rows, path, error, seller_id = asyncio.run(
            main.get_reviews_from_cabinet(
                self.shop_id,
                page=0,
                size=20,
            )
        )

        self.assertIsNone(error)
        self.assertEqual(seller_id, "42")
        self.assertEqual(path, "/seller/product-reviews?page=0&size=20")
        self.assertEqual(rows[0]["reviewId"], "98123")
        self.assertEqual(
            fake.calls,
            [
                (
                    "POST",
                    "/seller/product-reviews?page=0&size=20",
                    {"shopIds": [self.shop_id], "filter": "ALL"},
                )
            ],
        )
        self.assertEqual(fake.languages, ["ru"])

    def test_disadvantages_are_visible_and_title_uses_user_language(
        self,
    ) -> None:
        review = {
            "reviewId": "33690548",
            "rating": 4,
            "comment": None,
            "pros": None,
            "cons": "ocilib ketvotti",
            "productTitle": "Homiladorlar uchun 5 ta 1 da bandaj",
            "productTitleRu": (
                "Бандаж для беременных 5 в 1 дородовый "
                "послеродовой поддерживающий пояс регулируемый"
            ),
            "productTitleUz": "Homiladorlar uchun 5 ta 1 da bandaj",
            "customerName": "Dilyara",
        }

        text = main.build_review_notification(
            review,
            self.shop_id,
            "ru",
        )

        self.assertIn("Бандаж для беременных 5 в 1", text)
        self.assertNotIn("Homiladorlar uchun", text)
        self.assertIn("<b>Недостатки:</b> ocilib ketvotti", text)
        self.assertNotIn("Отзыв:\n—", text)

    def test_review_text_keeps_all_buyer_sections(self) -> None:
        review = {
            "reviewId": "sectioned",
            "rating": 3,
            "advantages": "Мягкий материал",
            "disadvantages": "Застёжка раскрывается",
            "comment": "Размер подошёл",
        }

        plain = main._review_text_value(review)
        html = main._review_text_for_display(review, "ru")

        self.assertIn("Мягкий материал", plain)
        self.assertIn("Застёжка раскрывается", plain)
        self.assertIn("Размер подошёл", plain)
        self.assertIn("<b>Достоинства:</b>", html)
        self.assertIn("<b>Недостатки:</b>", html)
        self.assertIn("<b>Комментарий:</b>", html)

    def test_first_scan_is_baseline_then_only_new_review_is_sent(self) -> None:
        snapshots = [
            [_review("old-1", "Старый отзыв")],
            [
                _review("new-2", "Новый отзыв"),
                _review("old-1", "Старый отзыв"),
            ],
            [
                _review("new-2", "Новый отзыв"),
                _review("old-1", "Старый отзыв"),
            ],
        ]

        async def loader(*args: Any, **kwargs: Any):
            return snapshots.pop(0), "/seller/42/reviews", None, "42"

        main.get_reviews_from_cabinet = loader
        asyncio.run(main.check_new_reviews_once())
        self.assertEqual(self.fake_bot.messages, [])

        asyncio.run(main.check_new_reviews_once())
        self.assertEqual(len(self.fake_bot.messages), 1)
        self.assertIn("Новый отзыв", self.fake_bot.messages[0][1])
        markup = self.fake_bot.messages[0][2]
        self.assertTrue(
            markup.inline_keyboard[0][0].callback_data.startswith(
                "review:open:"
            )
        )

        asyncio.run(main.check_new_reviews_once())
        self.assertEqual(len(self.fake_bot.messages), 1)

    def test_partial_baseline_notifies_new_reviews_without_archival_spam(self) -> None:
        old = _review("partial-old", "Старый отзыв")
        new = {
            **_review("partial-new", "Новый отзыв после подключения"),
            "publishedAt": (main._utc_now() + timedelta(minutes=1)).isoformat(),
        }
        historical = _review("archive-only", "Отзыв из старого архива")
        snapshots = [
            ([old], "review_pagination_stalled"),
            ([new, old], "review_pagination_stalled"),
            ([], "Uzum cabinet error 429: Too Many Requests"),
            ([new, old, historical], None),
            ([new, old, historical], None),
        ]

        async def loader(*args: Any, **kwargs: Any):
            items, error = snapshots.pop(0)
            return items, "/seller/product-reviews", error, "42"

        async def scenario() -> None:
            with patch.object(main, "get_all_reviews_from_cabinet", loader):
                await main.check_new_reviews_once()
                self.assertTrue(main._cabinet_review_scope_initialized(self.telegram_id, self.shop_id))
                self.assertEqual(self.fake_bot.messages, [])
                with main.db.connect() as connection:
                    scope = connection.execute(
                        "SELECT last_error FROM cabinet_review_scopes WHERE telegram_id = ? AND shop_id = ?",
                        (self.telegram_id, self.shop_id),
                    ).fetchone()
                self.assertEqual(scope["last_error"], "review_pagination_stalled")
                await main.check_new_reviews_once()
                self.assertEqual(len(self.fake_bot.messages), 1)
                self.assertIn("Новый отзыв после подключения", self.fake_bot.messages[0][1])
                await main.check_new_reviews_once()
                await main.check_new_reviews_once()
                await main.check_new_reviews_once()

        asyncio.run(scenario())
        self.assertEqual(len(self.fake_bot.messages), 1)
        self.assertEqual(len(main._review_records_for_shop(self.telegram_id, self.shop_id)), 3)

    def test_failed_first_request_does_not_initialize_review_baseline(self) -> None:
        old = _review("retry-old", "Старый отзыв после восстановления доступа")
        new = _review("retry-new", "Новый отзыв после восстановления доступа")
        snapshots = [([], "Uzum cabinet error 403"), ([old], None), ([new, old], None)]

        async def loader(*args: Any, **kwargs: Any):
            items, error = snapshots.pop(0)
            return items, "/seller/product-reviews", error, "42"

        async def scenario() -> None:
            with patch.object(main, "get_all_reviews_from_cabinet", loader):
                await main.check_new_reviews_once()
                self.assertFalse(main._cabinet_review_scope_initialized(self.telegram_id, self.shop_id))
                await main.check_new_reviews_once()
                self.assertEqual(self.fake_bot.messages, [])
                await main.check_new_reviews_once()

        asyncio.run(scenario())
        self.assertEqual(len(self.fake_bot.messages), 1)
        self.assertIn("Новый отзыв после восстановления доступа", self.fake_bot.messages[0][1])

    def test_partial_menu_baseline_stops_reinitializing_watcher(self) -> None:
        old = _review("menu-partial-old", "Старый отзыв в меню")
        new = {
            **_review("menu-partial-new", "Свежий отзыв после открытия меню"),
            "createdAt": (main._utc_now() + timedelta(minutes=1)).isoformat(),
        }
        snapshots = [([old], "review_pagination_incomplete"), ([new, old], "review_pagination_stalled")]

        async def loader(*args: Any, **kwargs: Any):
            items, error = snapshots.pop(0)
            return items, "/seller/product-reviews", error, "42"

        async def scenario() -> None:
            with patch.object(main, "get_all_reviews_from_cabinet", loader):
                await main._load_and_store_reviews(self.telegram_id, self.shop_id, mark_seen=True, max_pages=1)
                self.assertTrue(main._cabinet_review_scope_initialized(self.telegram_id, self.shop_id))
                await main.check_new_reviews_once()

        asyncio.run(scenario())
        self.assertEqual(len(self.fake_bot.messages), 1)

    def test_latest_reviews_are_selected_before_the_inbox_limit(self) -> None:
        newest_at = main._utc_now()
        for offset in range(250):
            main._upsert_cabinet_review_record(
                self.telegram_id, self.shop_id,
                {**_review(f"bulk-{offset}", f"Отзыв {offset}"),
                 "createdAt": (newest_at - timedelta(minutes=offset)).isoformat()},
                seller_id="42", source_path="/seller/product-reviews", mark_seen=True,
            )
        rows = main._review_records_for_shop(self.telegram_id, self.shop_id, limit=200)
        self.assertEqual(len(rows), 200)
        self.assertEqual(main._cabinet_review_payload(rows[0])["reviewId"], "bulk-0")
        self.assertEqual(main._cabinet_review_payload(rows[-1])["reviewId"], "bulk-199")
        pending = main._review_queue_records(rows, "pending")
        self.assertEqual(main._cabinet_review_payload(pending[0])["reviewId"], "bulk-0")

    def test_review_dates_sort_across_offsets_and_epoch_milliseconds(self) -> None:
        from datetime import datetime, timezone

        fixtures = [
            ("offset-old", "2026-10-05T15:00:00+05:00"),
            ("epoch-middle", int(datetime(2026, 10, 5, 10, 30, tzinfo=timezone.utc).timestamp() * 1000)),
            ("utc-new", "2026-10-05T11:00:00Z"),
        ]
        for review_id, created in fixtures:
            main._upsert_cabinet_review_record(
                self.telegram_id, self.shop_id,
                {**_review(review_id, "Отзыв"), "createdAt": created},
                seller_id="42", source_path="/seller/product-reviews", mark_seen=True,
            )
        rows = main._review_records_for_shop(self.telegram_id, self.shop_id)
        self.assertEqual(
            [main._cabinet_review_payload(row)["reviewId"] for row in rows],
            ["utc-new", "epoch-middle", "offset-old"],
        )

    def test_large_review_metadata_keeps_a_readable_buyer_review(self) -> None:
        review = {**_review("large-payload", "Новый отзыв с фотографиями"),
                  "media": [{"metadata": "x" * 35000}]}
        row, _ = main._upsert_cabinet_review_record(
            self.telegram_id, self.shop_id, review,
            seller_id="42", source_path="/seller/product-reviews", mark_seen=True,
        )
        stored = main._cabinet_review_payload(row)
        self.assertEqual(stored.get("reviewId"), "large-payload")
        self.assertEqual(main._review_text_value(stored), "Новый отзыв с фотографиями")

    def test_existing_review_dates_are_backfilled_without_resetting_replies(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            database = type(main.db)(str(Path(folder) / "legacy-inbox.db"))
            with patch.object(main, "db", database):
                with database.connect() as connection:
                    connection.execute(
                        """CREATE TABLE cabinet_review_items (
                            id INTEGER PRIMARY KEY AUTOINCREMENT, telegram_id INTEGER NOT NULL,
                            shop_id INTEGER NOT NULL, review_key TEXT NOT NULL, review_id TEXT,
                            seller_id TEXT, source_path TEXT, review_json TEXT NOT NULL,
                            first_seen_at TEXT NOT NULL, last_seen_at TEXT NOT NULL, notified_at TEXT,
                            draft_text TEXT, reply_status TEXT, replied_at TEXT,
                            auto_reply_attempts INTEGER NOT NULL DEFAULT 0,
                            auto_reply_attempted_at TEXT, last_error TEXT,
                            UNIQUE (telegram_id, shop_id, review_key))"""
                    )
                    for offset in (0, 1):
                        review = {**_review(f"legacy-{offset}", "Сохранённый отзыв"),
                                  "createdAt": f"2026-10-05T{11-offset}:00:00Z"}
                        connection.execute(
                            """INSERT INTO cabinet_review_items (
                                telegram_id, shop_id, review_key, review_id, review_json,
                                first_seen_at, last_seen_at, notified_at, draft_text, reply_status)
                                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                            (self.telegram_id, self.shop_id, f"id:legacy-{offset}", f"legacy-{offset}",
                             json.dumps(review), "2026-10-05T12:00:00+00:00", "2026-10-05T12:00:00+00:00",
                             "2026-10-05T12:00:00+00:00", "Сохранённый ответ", "sent"),
                        )
                    connection.commit()
                main.init_cabinet_review_tables.__wrapped__()
                main.init_cabinet_review_tables.__wrapped__()
                rows = main._review_records_for_shop(self.telegram_id, self.shop_id, limit=1)
                self.assertEqual(rows[0]["review_id"], "legacy-0")
                self.assertEqual(rows[0]["review_created_at"], "2026-10-05T11:00:00.000000+00:00")
                self.assertEqual(rows[0]["draft_text"], "Сохранённый ответ")
                self.assertEqual(rows[0]["reply_status"], "sent")
                self.assertIsNotNone(rows[0]["notified_at"])

    def test_menu_refresh_does_not_consume_new_notification(self) -> None:
        old = _review("menu-old", "Старый отзыв")
        new = _review("menu-new", "Новый отзыв для уведомления")
        snapshots = [[old], [new, old], [new, old]]

        async def loader(*args: Any, **kwargs: Any):
            return snapshots.pop(0), "/seller/product-reviews", None, "42"

        main.get_reviews_from_cabinet = loader

        async def scenario() -> None:
            await main.check_new_reviews_once()
            await main._render_reviews_menu(
                FakeEditableMessage(), self.telegram_id, self.shop_id,
                edit=True, force_refresh=True,
            )
            row = main._cabinet_review_record_by_external_id(self.telegram_id, self.shop_id, "menu-new")
            self.assertIsNone(row["notified_at"])
            await main.check_new_reviews_once()

        asyncio.run(scenario())
        self.assertEqual(len(self.fake_bot.messages), 1)

    def test_official_review_request_does_not_depend_on_shop_directory(self) -> None:
        from unittest.mock import AsyncMock

        fake = FakeReplyCabinet(response={"content": [_review("direct-review", "Свежий отзыв")]})
        fake.get_shops = AsyncMock(side_effect=CabinetApiError(429, "Too Many Requests"))
        main.get_fbo_cabinet_client = lambda: fake
        main._CABINET_REVIEW_SELLER_CACHE.clear()
        rows, path, error, _ = asyncio.run(main.get_reviews_from_cabinet(self.shop_id))
        self.assertIsNone(error)
        self.assertEqual(rows[0]["reviewId"], "direct-review")
        self.assertEqual(path, "/seller/product-reviews?page=0&size=20")
        fake.get_shops.assert_not_called()

    def test_official_review_permission_failure_is_not_hidden(self) -> None:
        fake = FakeReplyCabinet(error=CabinetApiError(403, "Forbidden"))
        main.get_fbo_cabinet_client = lambda: fake
        main._CABINET_REVIEW_SELLER_CACHE.clear()
        rows, _, error, _ = asyncio.run(main.get_reviews_from_cabinet(self.shop_id))
        self.assertEqual(rows, [])
        self.assertIn("403", error)
        self.assertEqual(len(fake.calls), 1)

    def test_review_scope_migration_preserves_existing_baseline(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            database = type(main.db)(str(Path(folder) / "legacy-reviews.db"))
            with patch.object(main, "db", database):
                with database.connect() as connection:
                    connection.execute(
                        "CREATE TABLE cabinet_review_scopes (telegram_id INTEGER NOT NULL, shop_id INTEGER NOT NULL, "
                        "initialized_at TEXT NOT NULL, last_checked_at TEXT, last_error TEXT, PRIMARY KEY (telegram_id, shop_id))"
                    )
                    connection.execute(
                        "INSERT INTO cabinet_review_scopes VALUES (?, ?, ?, ?, ?)",
                        (self.telegram_id, self.shop_id, "2026-09-20T12:00:00+00:00", None, "cabinet_503"),
                    )
                    connection.commit()
                # Simulate a fresh process without the schema_once memoization.
                main.init_cabinet_review_tables.__wrapped__()
                main.init_cabinet_review_tables.__wrapped__()
                with database.connect() as connection:
                    scope = connection.execute("SELECT * FROM cabinet_review_scopes").fetchone()
                self.assertEqual(scope["initialized_at"], "2026-09-20T12:00:00+00:00")
                self.assertEqual(scope["last_error"], "cabinet_503")
                self.assertEqual(scope["baseline_complete"], 1)

    def test_new_uzbek_review_is_auto_replied_once_without_confirmation(self) -> None:
        snapshots = [
            [_review("old-auto", "Старый отзыв")],
            [
                {
                    **_review(
                        "new-auto-uz",
                        "O‘lchami mos, ishlatish juda qulay ekan",
                    ),
                    "productTitle": "Homiladorlar uchun bandaj",
                },
                _review("old-auto", "Старый отзыв"),
            ],
            [
                {
                    **_review(
                        "new-auto-uz",
                        "O‘lchami mos, ishlatish juda qulay ekan",
                    ),
                    "productTitle": "Homiladorlar uchun bandaj",
                },
                _review("old-auto", "Старый отзыв"),
            ],
        ]

        async def loader(*args: Any, **kwargs: Any):
            return snapshots.pop(0), "/seller/product-reviews", None, "42"

        cabinet = FakeReplyCabinet()
        main._FBO_CABINET_CLIENT = cabinet
        main.get_fbo_cabinet_client = lambda: cabinet
        main.get_reviews_from_cabinet = loader
        main.update_product_setting(
            self.telegram_id,
            "notify_reviews",
            0,
        )
        main._set_review_auto_reply(
            self.telegram_id,
            self.shop_id,
            True,
        )

        with patch.object(main, "REVIEW_AUTO_REPLY_ENABLED", True):
            asyncio.run(main.check_new_reviews_once())
            self.assertEqual(cabinet.calls, [])

            asyncio.run(main.check_new_reviews_once())
            self.assertEqual(len(cabinet.calls), 1)
            self.assertEqual(
                cabinet.calls[0][1],
                "/seller/product-reviews/reply/create",
            )
            self.assertEqual(cabinet.calls[0][2][0]["reviewId"], "new-auto-uz")
            self.assertIn("O‘lcham", cabinet.calls[0][2][0]["content"])

            asyncio.run(main.check_new_reviews_once())
            self.assertEqual(len(cabinet.calls), 1)

        stored = main._cabinet_review_record_by_external_id(
            self.telegram_id,
            self.shop_id,
            "new-auto-uz",
        )
        self.assertIsNotNone(stored)
        self.assertEqual(stored["reply_status"], "sent")
        self.assertEqual(stored["draft_source"], "local_rules")
        self.assertEqual(self.fake_bot.messages, [])

    def test_auto_reply_covers_positive_negative_mixed_and_empty_reviews(
        self,
    ) -> None:
        reviews = [
            _review("all-5-positive", "Отличный товар, всё понравилось"),
            {**_review("all-1-empty", ""), "rating": 1},
            {
                **_review(
                    "all-5-mixed",
                    "Размер подошёл, но застёжка постоянно раскрывается",
                ),
                "rating": 5,
            },
            {
                **_review(
                    "all-3-uz",
                    "Komplektda bitta qism yetishmaydi",
                ),
                "rating": 3,
            },
        ]
        records = [
            main._upsert_cabinet_review_record(
                self.telegram_id,
                self.shop_id,
                review,
                seller_id="42",
                source_path="/seller/product-reviews",
                mark_seen=False,
            )[0]
            for review in reviews
        ]
        cabinet = FakeReplyCabinet()
        main._FBO_CABINET_CLIENT = cabinet
        main.get_fbo_cabinet_client = lambda: cabinet
        main._set_review_auto_reply(self.telegram_id, self.shop_id, True)

        with patch.object(main, "REVIEW_AUTO_REPLY_ENABLED", True):
            results = [
                asyncio.run(main._auto_publish_cabinet_review_reply(record))
                for record in records
            ]

        self.assertEqual([result["status"] for result in results], ["sent"] * 4)
        answers = {
            call[2][0]["reviewId"]: call[2][0]["content"]
            for call in cabinet.calls
        }
        self.assertIn("высокую оценку", answers["all-5-positive"])
        self.assertIn("Нам жаль", answers["all-1-empty"])
        self.assertIn("качество", answers["all-5-mixed"].lower())
        self.assertIn("to‘plamda", answers["all-3-uz"].lower())

    def test_auto_reply_switch_off_leaves_manual_reply_available(self) -> None:
        record, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            _review("manual-after-off", "Хочу ответ продавца"),
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=False,
        )
        cabinet = FakeReplyCabinet()
        main._FBO_CABINET_CLIENT = cabinet
        main.get_fbo_cabinet_client = lambda: cabinet
        main._set_review_auto_reply(self.telegram_id, self.shop_id, False)

        with patch.object(main, "REVIEW_AUTO_REPLY_ENABLED", True):
            result = asyncio.run(main._auto_publish_cabinet_review_reply(record))
        self.assertEqual(result["status"], "disabled")
        self.assertEqual(cabinet.calls, [])

        outcome, error, _ = asyncio.run(
            main._send_cabinet_review_reply(record, "Спасибо за ваш отзыв.")
        )
        self.assertEqual((outcome, error), ("sent", None))
        self.assertEqual(len(cabinet.calls), 1)

    def test_auto_reply_claim_is_shop_wide_across_telegram_users(self) -> None:
        review = _review("shared-review", "Качество отличное")
        first, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            review,
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=False,
        )
        second, _ = main._upsert_cabinet_review_record(
            self.telegram_id + 1,
            self.shop_id,
            review,
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=False,
        )

        status, _ = main._review_auto_reply_claim(first)
        self.assertEqual(status, "claimed")
        main._update_review_auto_reply_claim(
            first,
            status="sent",
            reply_text="Спасибо, что отметили качество товара.",
            reply_language="ru",
            source="local_rules",
            completed=True,
        )
        other_status, claim = main._review_auto_reply_claim(second)
        self.assertEqual(other_status, "existing")
        synced = main._sync_existing_review_auto_reply_claim(second, claim or {})
        self.assertEqual(synced["status"], "sent")
        second_latest = main._cabinet_review_record(int(second["id"]))
        self.assertEqual(second_latest["reply_status"], "sent")

    def test_stale_processing_claim_is_safely_recovered(self) -> None:
        record, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            _review("stale-processing", "Хороший товар"),
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=False,
        )
        status, _ = main._review_auto_reply_claim(record)
        self.assertEqual(status, "claimed")
        with main.db.connect() as connection:
            connection.execute(
                """
                UPDATE review_auto_reply_claims
                SET claimed_at = ?
                WHERE shop_id = ? AND review_key = ?
                """,
                (
                    main._dt_to_db(main._utc_now() - timedelta(hours=1)),
                    self.shop_id,
                    record["review_key"],
                ),
            )
            connection.commit()

        recovered, _ = main._review_auto_reply_claim(record)

        self.assertEqual(recovered, "claimed")
        latest = main._cabinet_review_record(int(record["id"]))
        self.assertEqual(int(latest["auto_reply_attempts"]), 2)
        with main.db.connect() as connection:
            claim_count = connection.execute(
                """
                SELECT COUNT(*) FROM review_auto_reply_claims
                WHERE shop_id = ? AND review_key = ?
                """,
                (self.shop_id, record["review_key"]),
            ).fetchone()[0]
        self.assertEqual(claim_count, 1)

    def test_stale_publishing_claim_is_checked_without_resend(self) -> None:
        record, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            _review("stale-publishing", "Хороший товар"),
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=False,
        )
        main._set_review_auto_reply(self.telegram_id, self.shop_id, True)
        status, _ = main._review_auto_reply_claim(record)
        self.assertEqual(status, "claimed")
        main._update_review_auto_reply_claim(
            record,
            status="publishing",
            reply_text="Спасибо за отзыв о товаре.",
            reply_language="ru",
            source="local_rules",
        )
        with main.db.connect() as connection:
            connection.execute(
                """
                UPDATE review_auto_reply_claims
                SET claimed_at = ?
                WHERE shop_id = ? AND review_key = ?
                """,
                (
                    main._dt_to_db(main._utc_now() - timedelta(hours=1)),
                    self.shop_id,
                    record["review_key"],
                ),
            )
            connection.commit()

        cabinet = FakeReplyCabinet()
        main._FBO_CABINET_CLIENT = cabinet
        main.get_fbo_cabinet_client = lambda: cabinet

        async def invisible(_shop_id: int, _review_id: str) -> bool:
            return False

        main._cabinet_review_answer_visible = invisible
        with patch.object(main, "REVIEW_AUTO_REPLY_ENABLED", True):
            result = asyncio.run(
                main._auto_publish_cabinet_review_reply(record)
            )

        self.assertEqual(result["status"], "verification_required")
        self.assertEqual(cabinet.calls, [])
        latest = main._cabinet_review_record(int(record["id"]))
        self.assertEqual(latest["reply_status"], "verification_required")

    def test_ambiguous_reply_is_not_retried(self) -> None:
        record, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            _review("review-ambiguous", "Текст"),
            seller_id="42",
            source_path="/seller/42/reviews",
            mark_seen=True,
        )
        main._FBO_CABINET_CLIENT = FakeReplyCabinet(
            CabinetApiError(
                0,
                "network timeout",
                code="network_error",
                retryable=True,
            )
        )
        main.get_fbo_cabinet_client = lambda: main._FBO_CABINET_CLIENT

        async def invisible(shop_id: int, review_id: str) -> bool:
            return False

        main._cabinet_review_answer_visible = invisible
        outcome, _, _ = asyncio.run(
            main._send_cabinet_review_reply(record, "Спасибо!")
        )
        self.assertEqual(outcome, "verification_required")
        self.assertEqual(len(main._FBO_CABINET_CLIENT.calls), 1)

    def test_successful_reply_uses_current_cabinet_protocol_once(self) -> None:
        record, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            _review("review-ok", "Текст"),
            seller_id="42",
            source_path="/seller/42/reviews",
            mark_seen=True,
        )
        fake = FakeReplyCabinet()
        main._FBO_CABINET_CLIENT = fake
        main.get_fbo_cabinet_client = lambda: fake
        outcome, error, path = asyncio.run(
            main._send_cabinet_review_reply(record, "Спасибо!")
        )
        self.assertEqual(outcome, "sent")
        self.assertIsNone(error)
        self.assertEqual(
            path,
            "/seller/product-reviews/reply/create",
        )
        self.assertEqual(len(fake.calls), 1)
        self.assertEqual(
            fake.calls[0],
            (
                "POST",
                "/seller/product-reviews/reply/create",
                [{"reviewId": "review-ok", "content": "Спасибо!"}],
            ),
        )

    def test_suggestion_depends_on_rating_and_is_not_published(self) -> None:
        positive = main._review_reply_suggestion(
            _review("review-5", "Отлично"),
            "ru",
        )
        critical = dict(_review("review-2", "Не понравилось"), rating=2)
        recovery = main._review_reply_suggestion(critical, "ru")
        self.assertIn("высокую оценку", positive)
        self.assertIn("Нам жаль", recovery)
        self.assertNotEqual(positive, recovery)

    def test_suggestion_uses_review_context_and_has_other_variants(self) -> None:
        size_review = _review(
            "review-size",
            "Размер подошёл идеально, спасибо!",
        )
        package_review = _review(
            "review-package",
            "Упаковка аккуратная, коробка целая",
        )
        size_answer = main._review_reply_suggestion(size_review, "ru")
        package_answer = main._review_reply_suggestion(package_review, "ru")
        other_size_answer = main._next_review_reply_suggestion(
            size_review,
            "ru",
            size_answer,
        )

        self.assertIn("размер", size_answer.lower())
        self.assertIn("упаков", package_answer.lower())
        self.assertNotEqual(size_answer, package_answer)
        self.assertNotEqual(size_answer, other_size_answer)

    def test_unanswered_review_navigation_calls_next_action_skip(self) -> None:
        markup = main._review_record_markup(
            {"id": 10, "answer_text": None, "answered_at": None},
            "ru",
            navigation=(None, 11, "pending"),
        )
        labels = [
            button.text
            for row in markup.inline_keyboard
            for button in row
        ]
        self.assertIn("Пропустить ➡️", labels)
        self.assertNotIn("Следующий ➡️", labels)

    def test_reply_tone_recent_similarity_and_manual_template_are_persistent(
        self,
    ) -> None:
        review = _review(
            "review-personalized",
            "Качество отличное, всё понравилось",
        )
        main._set_review_reply_tone(
            self.telegram_id,
            self.shop_id,
            "brief",
        )
        first = main._review_reply_suggestion(
            review,
            "ru",
            telegram_id=self.telegram_id,
            shop_id=self.shop_id,
        )
        record, _ = main._upsert_cabinet_review_record(
            self.telegram_id,
            self.shop_id,
            review,
            seller_id="42",
            source_path="/seller/product-reviews",
            mark_seen=True,
        )
        main._update_cabinet_review_reply(
            int(record["id"]),
            draft_text=first,
            reply_status="sent",
            replied=True,
        )
        second = main._review_reply_suggestion(
            review,
            "ru",
            telegram_id=self.telegram_id,
            shop_id=self.shop_id,
        )
        self.assertNotEqual(first, second)

        custom = "Спасибо! Рады, что качество товара вам понравилось."
        main._remember_manual_review_reply(
            {
                "telegram_id": self.telegram_id,
                "shop_id": self.shop_id,
                "draft_source": "manual",
                "review_json": json.dumps(review, ensure_ascii=False),
            },
            lang="ru",
            content=custom,
        )
        templates = main._manual_review_reply_templates(
            self.telegram_id,
            self.shop_id,
            lang="ru",
            topic=main._review_reply_topic(review),
        )
        self.assertIn(custom, templates)

        contradictory = _review(
            "review-negative-text",
            "Размер не подошёл, товар маломерит",
        )
        contradictory_answer = main._review_reply_suggestion(
            contradictory,
            "ru",
        )
        self.assertIn("Нам жаль", contradictory_answer)
        self.assertNotIn("размер подошёл", contradictory_answer)

    def test_review_inbox_groups_items_instead_of_eight_open_buttons(self) -> None:
        records: list[dict[str, Any]] = []
        for index in range(10):
            record, _ = main._upsert_cabinet_review_record(
                self.telegram_id,
                self.shop_id,
                _review(f"review-{index}", f"Отзыв {index}"),
                seller_id="42",
                source_path="/seller/product-reviews",
                mark_seen=True,
            )
            records.append(record)
        main._update_cabinet_review_reply(
            int(records[0]["id"]),
            draft_text="Спасибо!",
            reply_status="sent",
            replied=True,
        )
        stored = main._review_records_for_shop(
            self.telegram_id,
            self.shop_id,
        )
        markup = main._reviews_menu_markup(self.telegram_id, stored)
        buttons = [
            button
            for row in markup.inline_keyboard
            for button in row
        ]
        callbacks = [str(button.callback_data) for button in buttons]

        self.assertLessEqual(len(buttons), 7)
        self.assertFalse(any(value.startswith("review:open:") for value in callbacks))
        self.assertIn("review:queue:pending", callbacks)
        self.assertIn("review:queue:critical", callbacks)
        self.assertIn("review:queue:answered", callbacks)
        pending_button = next(
            button
            for button in buttons
            if button.callback_data == "review:queue:pending"
        )
        self.assertIn("9", pending_button.text)
        with patch.object(main, "REVIEW_AUTO_REPLY_ENABLED", True):
            off_markup = main._reviews_menu_markup(self.telegram_id, stored)
            self.assertIn(
                "🤖 Включить автоответы",
                [button.text for row in off_markup.inline_keyboard for button in row],
            )
            main._set_review_auto_reply(self.telegram_id, self.shop_id, True)
            on_markup = main._reviews_menu_markup(self.telegram_id, stored)
            self.assertIn(
                "✍️ Отключить и отвечать самому",
                [button.text for row in on_markup.inline_keyboard for button in row],
            )


if __name__ == "__main__":
    unittest.main(verbosity=2)
