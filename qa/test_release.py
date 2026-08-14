from __future__ import annotations

"""R74 regression facade for the historical release test suite."""

import release_tests_legacy as _legacy


class ReleaseTests(_legacy.ReleaseTests):
    def test_plain_register_and_daily_workbooks(self) -> None:
        with _legacy.tempfile.TemporaryDirectory() as folder:
            root = _legacy.Path(folder)
            register = _legacy.seller_reports.build_compensation_workbook(
                [
                    {
                        "product_id": "1",
                        "title": "Длинное название товара",
                        "sku_id": "2",
                        "barcode": "1000000000001",
                        "compensation": 90000,
                        "quantity": 2,
                        "total": 180000,
                    }
                ],
                root / "loss.xlsx",
                kind="loss",
                lang="ru",
            )
            wb = _legacy.load_workbook(register, data_only=False)
            self.assertEqual(wb.sheetnames, ["Потерянные товары"])
            self.assertEqual(
                [cell.value for cell in wb.active[1]],
                [
                    "Название товара",
                    "Вариант / SKU",
                    "Штрих-код",
                    "Потеряно, шт.",
                    "Возмещение за 1 шт.",
                    "Сумма",
                ],
            )
            total_row = wb.active.max_row
            self.assertEqual(wb.active.cell(total_row, 1).value, "Итого")
            self.assertEqual(wb.active.cell(total_row, 4).value, 2)
            self.assertEqual(wb.active.cell(total_row, 6).value, 180000)
            self.assertFalse(wb.active._charts)
            wb.close()

            daily = _legacy.seller_reports.build_daily_finance_workbook(
                {
                    "date": _legacy.date(2026, 7, 24),
                    "shop_id": 123,
                    "accepted": {"orders": 1, "units": 1},
                    "issued": {"orders": 1},
                    "business": {
                        "calculation_revenue": 100000,
                        "calculation_payout": 80000,
                        "cost_total": 40000,
                        "tax_expense": 4000,
                        "uzum_expense_deductions": 1000,
                        "uzum_expense_refunds": 0,
                        "external_expense_total": 2000,
                    },
                    "products": [
                        {
                            "title": "Название товара",
                            "sku": "КРАСНЫЙ",
                            "qty": 1,
                            "revenue": 100000,
                            "payout": 80000,
                            "cost_total": 40000,
                            "tax_expense": 4000,
                            "net_profit": 36000,
                        }
                    ],
                    "complete": True,
                },
                root / "daily.xlsx",
                lang="ru",
            )
            wb = _legacy.load_workbook(daily, data_only=False)
            self.assertEqual(wb.sheetnames, ["Сводка", "Товары"])
            self.assertTrue(all(not sheet._charts for sheet in wb.worksheets))
            self.assertEqual(
                wb["Сводка"]["B14"].value,
                "=B7-B8-B9-B10-B11",
            )
            wb.close()


if __name__ == "__main__":
    _legacy.unittest.main()
