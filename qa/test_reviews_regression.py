from __future__ import annotations

import unittest

from uzum_reviews import extract_review_items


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


if __name__ == "__main__":
    unittest.main()
