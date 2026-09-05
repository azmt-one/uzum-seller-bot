from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from pypdf import PdfReader

from app import business_dynamics_pdf
from app.business_dynamics_pdf import build_business_dynamics_pdf
from app.pdf_support import validate_pdf_file

ROOT = Path(__file__).resolve().parents[1]
REGULAR_FONT = ROOT / "app" / "fonts" / "DejaVuSans.ttf"
BOLD_FONT = ROOT / "app" / "fonts" / "DejaVuSans-Bold.ttf"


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


def complete_payload(*, shops: int = 2) -> dict[str, object]:
    current = snapshot(
        revenue=1_000_000,
        commission=100_000,
        logistics=50_000,
        other_deductions=20_000,
        uzum_expenses=30_000,
        cost=400_000,
        tax=40_000,
        external=10_000,
        profit=350_000,
    )
    previous = snapshot(
        revenue=800_000,
        commission=80_000,
        logistics=40_000,
        other_deductions=10_000,
        uzum_expenses=30_000,
        cost=280_000,
        tax=32_000,
        external=28_000,
        profit=300_000,
    )
    current_shops = [
        {
            "shop_id": 1000 + index,
            "name": f"Premium & Growth {index}",
            "error": None,
            "business": current,
        }
        for index in range(1, shops + 1)
    ]
    previous_shops = [
        {
            "shop_id": 1000 + index,
            "name": f"Premium & Growth {index}",
            "error": None,
            "business": previous,
        }
        for index in range(1, shops + 1)
    ]
    return {
        "period": "30d",
        "shops_count": shops,
        "current_totals": current,
        "previous_totals": previous,
        "current_shops": current_shops,
        "previous_shops": previous_shops,
        "generated_at": 1_788_400_800,
    }


class BusinessDynamicsPdfTests(unittest.TestCase):
    def test_all_tables_fit_inside_page_frame(self) -> None:
        original_table = business_dynamics_pdf.Table
        widths = []

        def capture(*args, **kwargs):
            widths.append(sum(kwargs["colWidths"]))
            return original_table(*args, **kwargs)

        with patch.object(business_dynamics_pdf, "Table", capture):
            self._build(complete_payload(shops=10), lang="ru")
        self.assertEqual(len(widths), 3)
        for width in widths:
            self.assertLessEqual(width, business_dynamics_pdf.CONTENT_WIDTH + 0.001)

    def _build(self, payload: dict[str, object], *, lang: str) -> tuple[Path, str, int]:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        output = Path(temporary.name) / f"dynamics_{lang}.pdf"
        build_business_dynamics_pdf(
            payload,
            output,
            lang=lang,
            regular_font_path=REGULAR_FONT,
            bold_font_path=BOLD_FONT,
        )
        validate_pdf_file(output)
        reader = PdfReader(str(output))
        text = "\n".join(page.extract_text() or "" for page in reader.pages)
        return output, text, len(reader.pages)

    def test_russian_pdf_contains_summary_expenses_and_every_shop(self) -> None:
        payload = complete_payload(shops=10)
        current = payload["current_totals"]
        self.assertIsInstance(current, dict)
        current["uzum_expense_refunds"] = 5_000
        current["net_profit"] = 355_000
        _, text, pages = self._build(payload, lang="ru")

        self.assertGreaterEqual(pages, 2)
        self.assertIn("Динамика бизнеса", text)
        self.assertIn("Ключевые показатели", text)
        self.assertIn("Детализация расходов", text)
        self.assertIn("Комиссия Uzum", text)
        self.assertIn("Возвраты расходов Uzum", text)
        self.assertIn("Все затраты", text)
        self.assertIn("Premium & Growth 1 · 1001", text)
        self.assertIn("Premium & Growth 10 · 1010", text)
        self.assertIn("отсутствующие данные не принимаются за 0", text)

    def test_uzbek_pdf_is_localized(self) -> None:
        _, text, pages = self._build(complete_payload(), lang="uz")

        self.assertGreaterEqual(pages, 2)
        self.assertIn("Biznes dinamikasi", text)
        self.assertIn("Asosiy ko‘rsatkichlar", text)
        self.assertIn("Xarajatlar tarkibi", text)
        self.assertIn("Do‘konlar bo‘yicha", text)

    def test_incomplete_values_are_not_rendered_as_zero(self) -> None:
        payload = complete_payload(shops=1)
        incomplete = dict(payload["current_totals"])
        incomplete.update(
            {
                "result_available": False,
                "complete": False,
                "cost_total": None,
                "net_profit": None,
                "missing_count": 3,
            }
        )
        payload["current_totals"] = incomplete

        _, text, _ = self._build(payload, lang="ru")

        self.assertIn("Неполные данные не показаны", text)
        self.assertIn("нет purchasePrice: 3 SKU/период", text)
        self.assertIn("Детализация временно недоступна", text)


if __name__ == "__main__":
    unittest.main()
