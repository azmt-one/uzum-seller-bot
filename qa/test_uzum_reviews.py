from __future__ import annotations

import unittest

from uzum_reviews import (
    build_review_list_payload,
    build_review_reply_payload,
    extract_review_items,
    format_review_path,
    review_check_failure_text,
    review_check_success_text,
    review_menu_summary_text,
    review_partial_window_available,
    review_stored_window_available,
    review_list_candidates,
    review_reply_candidates,
)


class UzumReviewHelpersTests(unittest.TestCase):
    def test_partial_window_copy_remains_explicit(self) -> None:
        menu = review_menu_summary_text(
            lang="ru",
            shop_id=41000,
            pending_count=2,
            critical_count=1,
            answered_count=3,
            auto_enabled=False,
            partial_window=True,
        )
        success = review_check_success_text(
            "ru", 41000, 5, partial_window=True,
        )
        failure = review_check_failure_text("ru", "code<unsafe>")

        self.assertIn("Полный архив временно недоступен", menu)
        self.assertIn("текущее окно загружено", success)
        self.assertIn("code&lt;unsafe&gt;", failure)

    def test_only_bounded_pagination_errors_enable_partial_window(self) -> None:
        rows = [{"reviewId": "1"}]
        self.assertTrue(
            review_partial_window_available(
                rows,
                "review_pagination_stalled",
            )
        )
        self.assertTrue(
            review_partial_window_available(
                rows,
                "review_pagination_incomplete",
            )
        )
        self.assertFalse(
            review_partial_window_available(rows, "cabinet_503")
        )
        self.assertFalse(
            review_partial_window_available([], "review_pagination_stalled")
        )

    def test_temporary_refresh_error_can_use_durable_reviews(self) -> None:
        rows = [{"reviewId": "stored-1"}]
        self.assertTrue(
            review_stored_window_available(
                rows,
                "Uzum cabinet error 429: Too Many Requests",
            )
        )
        self.assertTrue(
            review_stored_window_available(rows, "cabinet_503")
        )
        self.assertFalse(
            review_stored_window_available(rows, "Uzum cabinet error 403")
        )
        self.assertFalse(
            review_stored_window_available([], "Uzum cabinet error 429")
        )

        menu = review_menu_summary_text(
            lang="ru",
            shop_id=41000,
            pending_count=1,
            critical_count=0,
            answered_count=3,
            auto_enabled=False,
            partial_window=False,
            stored_window=True,
        )
        self.assertIn("показаны ранее загруженные отзывы", menu)

    def test_extracts_nested_review_page(self) -> None:
        payload = {
            "payload": {
                "data": {
                    "content": [
                        {
                            "reviewId": "r-1",
                            "rating": 5,
                            "comment": "Отлично",
                        }
                    ],
                    "totalElements": 1,
                }
            }
        }
        rows, recognized = extract_review_items(payload)
        self.assertTrue(recognized)
        self.assertEqual(rows[0]["reviewId"], "r-1")

    def test_explicit_empty_review_list_is_valid(self) -> None:
        rows, recognized = extract_review_items(
            {"payload": {"reviews": []}}
        )
        self.assertTrue(recognized)
        self.assertEqual(rows, [])

    def test_unrelated_success_shape_is_not_misclassified(self) -> None:
        rows, recognized = extract_review_items(
            {"success": True, "payload": {"balance": 10}}
        )
        self.assertFalse(recognized)
        self.assertEqual(rows, [])

    def test_configured_list_path_substitutes_all_values(self) -> None:
        path = format_review_path(
            "/seller/{seller_id}/reviews?shop={shop_id}&page={page}"
            "&size={size}&rating={rating}",
            shop_id=5937,
            seller_id=42,
            page=2,
            size=50,
            rating="FIVE",
        )
        self.assertEqual(
            path,
            "/seller/42/reviews?shop=5937&page=2&size=50&rating=FIVE",
        )

    def test_default_list_path_matches_current_cabinet(self) -> None:
        paths = review_list_candidates(
            shop_id=5937,
            seller_id=42,
            page=2,
            size=50,
        )
        self.assertEqual(
            paths,
            ["/seller/product-reviews?page=2&size=50"],
        )

    def test_default_list_payload_scopes_exact_shop(self) -> None:
        self.assertEqual(
            build_review_list_payload(shop_id=5937),
            {"shopIds": [5937], "filter": "ALL"},
        )

    def test_reply_path_matches_current_cabinet(self) -> None:
        paths = review_reply_candidates(
            shop_id=5937,
            seller_id=42,
            review_id="review-77",
        )
        self.assertEqual(
            paths,
            ["/seller/product-reviews/reply/create"],
        )

    def test_reply_payload_matches_current_cabinet(self) -> None:
        payload = build_review_reply_payload(
            text="Спасибо!",
            review_id="12345",
            shop_id=5937,
            seller_id=42,
        )
        self.assertEqual(
            payload,
            [{"reviewId": 12345, "content": "Спасибо!"}],
        )

    def test_reply_payload_can_include_ids_for_configured_endpoint(self) -> None:
        payload = build_review_reply_payload(
            text="Спасибо!",
            field="answer",
            review_id="r-1",
            shop_id=5937,
            seller_id="42",
            include_ids=True,
            official=False,
        )
        self.assertEqual(
            payload,
            {
                "answer": "Спасибо!",
                "reviewId": "r-1",
                "shopId": 5937,
                "sellerId": "42",
            },
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
