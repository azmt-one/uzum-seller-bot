from __future__ import annotations

import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock, patch

from app import business_dynamics_runtime as runtime_module
from app.artifacts import (
    artifact_path,
    enforce_private_file,
    private_artifact_workspace,
)
from app.pdf_support import validate_pdf_file


def snapshot(
    *,
    revenue: float,
    commission: float,
    logistics: float,
    other_deductions: float,
    uzum_expenses: float,
    cost: float,
    tax: float,
    external: float,
    profit: float,
) -> dict[str, object]:
    return {
        "shop_scope_complete": True,
        "revenue_complete": True,
        "result_available": True,
        "complete": True,
        "revenue": revenue,
        "calculation_commission": commission,
        "calculation_logistics": logistics,
        "other_payout_deductions": other_deductions,
        "payout_adjustment": 0,
        "uzum_expense_deductions": uzum_expenses,
        "uzum_expense_refunds": 0,
        "uzum_storage_expense": uzum_expenses,
        "uzum_advertising_expense": 0,
        "uzum_penalty_expense": 0,
        "uzum_other_expense": 0,
        "cost_total": cost,
        "tax_expense": tax,
        "advertising_expense": external,
        "other_expense": 0,
        "external_expense_total": external,
        "net_profit": profit,
        "missing_count": 0,
        "failed_shops": 0,
    }


def formatter(value: float) -> str:
    return f"{float(value):,.0f}".replace(",", " ") + " сум"


class BusinessDynamicsRuntimeTests(unittest.TestCase):
    def test_report_shows_current_previous_share_and_detail(self) -> None:
        current = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            uzum_expenses=30,
            cost=400,
            tax=40,
            external=10,
            profit=350,
        )
        previous = snapshot(
            revenue=800,
            commission=80,
            logistics=40,
            other_deductions=10,
            uzum_expenses=30,
            cost=280,
            tax=32,
            external=28,
            profit=300,
        )
        text = runtime_module._format_report(
            {
                "normalize_lang": lambda value: "ru",
                "get_user_language": lambda telegram_id: "ru",
                "_format_money": formatter,
            },
            {
                "period": "30d",
                "shops_count": 1,
                "current_totals": current,
                "previous_totals": previous,
                "current_shops": [],
                "previous_shops": [],
                "generated_at": 1,
            },
            viewer_id=1,
            target_id=1,
            admin_view=False,
            cache_hit=False,
        )

        self.assertIn("GMV (оборот)", text)
        self.assertIn("было 800 сум", text)
        self.assertIn("20.0% GMV", text)
        self.assertIn("Детализация затрат", text)
        self.assertIn("Комиссия Uzum", text)
        self.assertIn("Себестоимость", text)
        self.assertIn("не считаются повторно", text)

    def test_chat_summary_keeps_details_in_pdf(self) -> None:
        current = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            uzum_expenses=30,
            cost=400,
            tax=40,
            external=10,
            profit=350,
        )
        previous = snapshot(
            revenue=800,
            commission=80,
            logistics=40,
            other_deductions=10,
            uzum_expenses=30,
            cost=280,
            tax=32,
            external=28,
            profit=300,
        )
        text = runtime_module._format_chat_summary(
            {
                "normalize_lang": lambda value: "ru",
                "get_user_language": lambda telegram_id: "ru",
                "_format_money": formatter,
            },
            {
                "period": "30d",
                "shops_count": 1,
                "current_totals": current,
                "previous_totals": previous,
                "current_shops": [],
                "previous_shops": [],
                "generated_at": 1,
            },
            viewer_id=1,
            target_id=1,
            admin_view=False,
            cache_hit=False,
        )

        self.assertIn("GMV (оборот)", text)
        self.assertIn("Все затраты", text)
        self.assertIn("Чистая прибыль", text)
        self.assertIn("в подробном PDF", text)
        self.assertNotIn("Детализация затрат", text)
        self.assertNotIn("Комиссия Uzum", text)

    def test_zero_previous_period_is_not_presented_as_one_hundred_percent(self) -> None:
        current = snapshot(
            revenue=500,
            commission=50,
            logistics=25,
            other_deductions=0,
            uzum_expenses=0,
            cost=200,
            tax=25,
            external=0,
            profit=200,
        )
        previous = snapshot(
            revenue=0,
            commission=0,
            logistics=0,
            other_deductions=0,
            uzum_expenses=0,
            cost=0,
            tax=0,
            external=0,
            profit=0,
        )
        text = runtime_module._format_report(
            {
                "normalize_lang": lambda value: "ru",
                "get_user_language": lambda telegram_id: "ru",
                "_format_money": formatter,
            },
            {
                "period": "today",
                "shops_count": 1,
                "current_totals": current,
                "previous_totals": previous,
                "current_shops": [],
                "previous_shops": [],
                "generated_at": 1,
            },
            viewer_id=1,
            target_id=1,
            admin_view=False,
            cache_hit=False,
        )

        self.assertIn("новое значение", text)
        self.assertNotIn("+100.0%", text)

    def test_client_picker_uses_telegram_identity_only(self) -> None:
        markup = runtime_module._clients_markup(
            [
                {
                    "telegram_id": 123456789,
                    "username": "seller_one",
                    "first_name": "Seller",
                    "shops_count": 2,
                }
            ],
            0,
            lang="ru",
        )
        button = markup.inline_keyboard[0][0]

        self.assertIn("@seller_one", button.text)
        self.assertIn("123456789", button.text)
        self.assertEqual(button.callback_data, "bdc:123456789:30d")
        self.assertNotIn("ИП", button.text)


class BusinessDynamicsCacheTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        runtime_module._REPORT_CACHE.clear()
        runtime_module._REPORT_LOCKS.clear()

    async def test_same_client_period_reuses_cache_without_new_api_fanout(self) -> None:
        calls: list[tuple[int, int, int, bool]] = []

        async def loader(
            telegram_id: int,
            client: object,
            date_from: int,
            date_to: int,
            *,
            days: int,
            force_expenses: bool,
        ) -> tuple[dict[str, object], list[dict[str, object]], int]:
            calls.append((date_from, date_to, days, force_expenses))
            return {"revenue": 0, "revenue_complete": True}, [], 1

        runtime = {
            "_today_range_ms": lambda: (1_000_000_000, 1_000_100_000),
            "_days_range_ms": lambda days: (2_000_000_000, 2_000_100_000),
            "get_uzum_for_user": lambda telegram_id: object(),
            "_all_shops_business_stats": loader,
        }

        first, first_cached = await runtime_module._load_report(
            runtime,
            77,
            "7d",
            force=False,
        )
        second, second_cached = await runtime_module._load_report(
            runtime,
            77,
            "7d",
            force=False,
        )

        self.assertFalse(first_cached)
        self.assertTrue(second_cached)
        self.assertIs(first, second)
        self.assertEqual(len(calls), 2)
        self.assertEqual(calls[0][2], 7)
        self.assertEqual(calls[1][0], calls[0][0] - 7 * 24 * 60 * 60 * 1000)


class BusinessDynamicsDeliveryTests(unittest.IsolatedAsyncioTestCase):
    def _payload(self) -> dict[str, object]:
        current = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            uzum_expenses=30,
            cost=400,
            tax=40,
            external=10,
            profit=350,
        )
        previous = snapshot(
            revenue=800,
            commission=80,
            logistics=40,
            other_deductions=10,
            uzum_expenses=30,
            cost=280,
            tax=32,
            external=28,
            profit=300,
        )
        return {
            "period": "30d",
            "shops_count": 1,
            "current_totals": current,
            "previous_totals": previous,
            "current_shops": [],
            "previous_shops": [],
            "generated_at": 1,
        }

    def _runtime(self, wait_message: object) -> dict[str, object]:
        return {
            "normalize_lang": lambda value: "ru",
            "get_user_language": lambda telegram_id: "ru",
            "_format_money": formatter,
            "get_uzum_for_user": lambda telegram_id: object(),
            "answer_message": AsyncMock(return_value=wait_message),
            "report_menu_for_user": lambda telegram_id: None,
            "admin_menu_for_user": lambda telegram_id: None,
            "track_product_event": MagicMock(),
        }

    async def test_success_shows_short_chat_summary_after_pdf(self) -> None:
        wait_message = SimpleNamespace(edit_text=AsyncMock())
        runtime = self._runtime(wait_message)
        with (
            patch.object(
                runtime_module,
                "_load_report",
                AsyncMock(return_value=(self._payload(), False)),
            ),
            patch.object(
                runtime_module,
                "_send_business_dynamics_pdf",
                AsyncMock(return_value=None),
            ),
        ):
            await runtime_module._render_message_report(
                runtime,
                SimpleNamespace(),
                viewer_id=7,
                target_id=7,
                period="30d",
                admin_view=False,
                force=False,
            )

        text = wait_message.edit_text.await_args.args[0]
        self.assertIn("в подробном PDF", text)
        self.assertNotIn("Детализация затрат", text)
        event = runtime["track_product_event"].call_args.kwargs["properties"]
        self.assertTrue(event["pdf_sent"])

    async def test_pdf_failure_falls_back_to_complete_text_report(self) -> None:
        wait_message = SimpleNamespace(edit_text=AsyncMock())
        runtime = self._runtime(wait_message)
        with (
            patch.object(
                runtime_module,
                "_load_report",
                AsyncMock(return_value=(self._payload(), False)),
            ),
            patch.object(
                runtime_module,
                "_send_business_dynamics_pdf",
                AsyncMock(side_effect=RuntimeError("telegram upload failed")),
            ),
        ):
            await runtime_module._render_message_report(
                runtime,
                SimpleNamespace(),
                viewer_id=7,
                target_id=7,
                period="30d",
                admin_view=False,
                force=False,
            )

        text = wait_message.edit_text.await_args.args[0]
        self.assertIn("Детализация затрат", text)
        self.assertIn("Комиссия Uzum", text)
        event = runtime["track_product_event"].call_args.kwargs["properties"]
        self.assertFalse(event["pdf_sent"])

    async def test_pdf_uses_private_workspace_and_is_removed_after_delivery(self) -> None:
        delivered_paths: list[Path] = []

        async def answer_document(document: object, **kwargs: object) -> None:
            path = Path(document.args[0])
            self.assertTrue(path.is_file())
            self.assertEqual(path.stat().st_mode & 0o777, 0o600)
            self.assertIn("Подробная динамика бизнеса", str(kwargs.get("caption")))
            delivered_paths.append(path)

        root = Path(__file__).resolve().parents[1]
        runtime = {
            "normalize_lang": lambda value: "ru",
            "get_user_language": lambda telegram_id: "ru",
            "private_artifact_workspace": private_artifact_workspace,
            "artifact_path": artifact_path,
            "enforce_private_file": enforce_private_file,
            "validate_pdf_file": validate_pdf_file,
            "_fbo_pdf_font_paths": lambda: (
                root / "app" / "fonts" / "DejaVuSans.ttf",
                root / "app" / "fonts" / "DejaVuSans-Bold.ttf",
            ),
        }
        await runtime_module._send_business_dynamics_pdf(
            runtime,
            SimpleNamespace(answer_document=answer_document),
            self._payload(),
            viewer_id=7,
            target_id=7,
        )

        self.assertEqual(len(delivered_paths), 1)
        self.assertFalse(delivered_paths[0].exists())


if __name__ == "__main__":
    unittest.main()
