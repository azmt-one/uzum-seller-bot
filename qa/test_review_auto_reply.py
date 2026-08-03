from __future__ import annotations

import unittest
from pathlib import Path

from review_auto_reply import (
    detect_review_language,
    review_has_negative_cue,
    review_reply_is_near_duplicate,
    review_reply_is_safe,
    review_reply_topic,
)


class ReviewAutoReplyTests(unittest.TestCase):
    def test_language_detector_handles_russian_and_uzbek_reviews(self) -> None:
        self.assertEqual(
            detect_review_language("Размер подошёл, качество отличное", "uz"),
            "ru",
        )
        self.assertEqual(
            detect_review_language("Sifati yaxshi, juda qulay ekan", "ru"),
            "uz",
        )
        self.assertEqual(
            detect_review_language("ocilib ketvotti", "ru"),
            "uz",
        )
        self.assertEqual(
            detect_review_language(
                "Komplektda bitta qism yetishmaydi",
                "ru",
            ),
            "uz",
        )

    def test_negative_issue_wins_over_positive_size_mention(self) -> None:
        text = "Размер подошёл, но застёжка постоянно раскрывается"
        self.assertTrue(review_has_negative_cue(text))
        self.assertEqual(review_reply_topic(text), "quality")
        uzbek = "O‘lchami mos, lekin yopishqoq qismi ochilib ketvotti"
        self.assertTrue(review_has_negative_cue(uzbek))
        self.assertEqual(review_reply_topic(uzbek), "quality")

    def test_completeness_is_detected_in_both_languages(self) -> None:
        self.assertEqual(
            review_reply_topic("В комплекте не хватает одной детали"),
            "completeness",
        )
        self.assertEqual(
            review_reply_topic("Komplektda bitta qism yetishmaydi"),
            "completeness",
        )

    def test_local_safety_rejects_contacts_and_promises(self) -> None:
        self.assertTrue(
            review_reply_is_safe(
                "Спасибо за отзыв. Нам важно ваше мнение о качестве товара.",
                "ru",
            )
        )
        self.assertFalse(
            review_reply_is_safe(
                "Напишите в Telegram @sellerpro, и мы вернём деньги.",
                "ru",
            )
        )

    def test_near_duplicate_is_detected(self) -> None:
        repeated = (
            "Спасибо, что отметили удобную посадку. "
            "Рады, что товар вам подошёл."
        )
        self.assertTrue(
            review_reply_is_near_duplicate(
                repeated,
                ["Спасибо, что отметили удобную посадку! Рады, что товар вам подошёл."],
            )
        )

    def test_module_has_no_external_ai_client(self) -> None:
        source = (
            Path(__file__).resolve().parents[1] / "review_auto_reply.py"
        ).read_text(encoding="utf-8").casefold()
        self.assertNotIn("api.openai", source)
        self.assertNotIn("httpx", source)
        self.assertNotIn("openai_api_key", source)


if __name__ == "__main__":
    unittest.main(verbosity=2)
