from __future__ import annotations

import asyncio
import json
import unittest
from typing import Any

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
            connection.commit()
        self.telegram_id = 790001
        self.shop_id = 5937
        main.set_shop_connection_mode(
            self.telegram_id,
            self.shop_id,
            main.CONNECTION_MODE_MANAGER,
            verified_by=self.telegram_id,
        )
        self.original_bot = main.bot
        self.original_groups = main.connected_watch_groups
        self.original_loader = main.get_reviews_from_cabinet
        self.original_get_cabinet = main.get_fbo_cabinet_client
        self.original_client = main._FBO_CABINET_CLIENT
        self.original_visible = main._cabinet_review_answer_visible
        self.original_seller_cache = dict(main._CABINET_REVIEW_SELLER_CACHE)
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

        self.assertLessEqual(len(buttons), 6)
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


if __name__ == "__main__":
    unittest.main(verbosity=2)
