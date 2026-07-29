from __future__ import annotations

import unittest

from uzum_reviews import extract_review_items, review_text_sections


class ReviewExtractionRegressionTests(unittest.TestCase):
    def test_service_or_empty_review_row_is_filtered(self) -> None:
        payload = {
            "content": [
                {
                    "id": 123,
                    "rating": None,
                    "text": None,
                    "createdAt": None,
                }
            ]
        }
        rows, recognized = extract_review_items(payload)
        self.assertFalse(recognized)
        self.assertEqual(rows, [])

    def test_valid_review_is_kept(self) -> None:
        payload = {
            "content": [
                {
                    "id": 123,
                    "rating": 5,
                    "text": "Отличный товар",
                }
            ]
        }
        rows, recognized = extract_review_items(payload)
        self.assertTrue(recognized)
        self.assertEqual(len(rows), 1)

    def test_answer_flag_is_normalized_for_main_ui(self) -> None:
        payload = {
            "content": [
                {
                    "id": 123,
                    "rating": 5,
                    "text": "Спасибо",
                    "hasReply": True,
                }
            ]
        }
        rows, recognized = extract_review_items(payload)
        self.assertTrue(recognized)
        self.assertEqual(rows[0].get("sellerAnswer"), "answered")

    def test_nested_answer_text_is_normalized(self) -> None:
        payload = {
            "content": [
                {
                    "id": 123,
                    "rating": 4,
                    "text": "Нормально",
                    "answer": {"content": "Спасибо за отзыв!"},
                }
            ]
        }
        rows, recognized = extract_review_items(payload)
        self.assertTrue(recognized)
        self.assertEqual(rows[0].get("sellerAnswer"), "Спасибо за отзыв!")

    def test_disadvantages_without_general_comment_are_preserved(self) -> None:
        payload = {
            "content": [
                {
                    "reviewId": 33690548,
                    "rating": 4,
                    "comment": None,
                    "cons": "ocilib ketvotti",
                }
            ]
        }

        rows, recognized = extract_review_items(payload)

        self.assertTrue(recognized)
        self.assertEqual(len(rows), 1)
        self.assertEqual(
            review_text_sections(rows[0]),
            [("disadvantages", "ocilib ketvotti")],
        )

    def test_seller_answer_is_never_used_as_buyer_comment(self) -> None:
        review = {
            "reviewId": 77,
            "rating": 5,
            "comment": None,
            "answer": {"content": "Спасибо за отзыв!"},
        }

        self.assertEqual(review_text_sections(review), [])

    def test_empty_alias_does_not_hide_later_comment_alias(self) -> None:
        review = {
            "reviewId": 78,
            "rating": 5,
            "text": None,
            "comment": "Всё подошло",
        }

        self.assertEqual(
            review_text_sections(review),
            [("comment", "Всё подошло")],
        )


if __name__ == "__main__":
    unittest.main()
