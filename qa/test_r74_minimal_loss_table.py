from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from seller_reports import build_compensation_workbook


class R74MinimalLossWorkbookTests(unittest.TestCase):
    def test_loss_workbook_has_one_clear_six_column_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "losses.xlsx"
            path = build_compensation_workbook(
                [
                    {
                        "title": "Test product",
                        "sku": "Blue / XL",
                        "sku_id": "77001",
                        "barcode": "0012345678901",
                        "compensation": 85_000,
                        "quantity": 2,
                        "total": 170_000,
                        # Technical fields must not leak into the client file.
                        "accepted": 10,
                        "current_stock": 4,
                        "seller_returns": 1,
                        "accounted": 8,
                    }
                ],
                output,
                kind="loss",
                lang="ru",
            )

            workbook = load_workbook(path, data_only=False)
            self.assertEqual(workbook.sheetnames, ["Потерянные товары"])
            sheet = workbook["Потерянные товары"]
            self.assertEqual(
                [cell.value for cell in sheet[1]],
                [
                    "Название товара",
                    "Вариант / SKU",
                    "Штрих-код",
                    "Потеряно, шт.",
                    "Возмещение за 1 шт.",
                    "Сумма",
                ],
            )
            self.assertEqual(sheet["A2"].value, "Test product")
            self.assertEqual(sheet["B2"].value, "Blue / XL")
            self.assertEqual(sheet["C2"].value, "0012345678901")
            self.assertEqual(sheet["D2"].value, 2)
            self.assertEqual(sheet["E2"].value, 85_000)
            self.assertEqual(sheet["F2"].value, 170_000)
            self.assertEqual(sheet["A3"].value, "Итого")
            self.assertEqual(sheet["D3"].value, 2)
            self.assertEqual(sheet["F3"].value, 170_000)
            self.assertNotIn("Принято FBO", [cell.value for cell in sheet[1]])
            workbook.close()

    def test_uzbek_headers_are_equally_minimal(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "losses_uz.xlsx"
            path = build_compensation_workbook(
                [
                    {
                        "title": "Mahsulot",
                        "sku": "L",
                        "barcode": "1000000000001",
                        "compensation": 90_000,
                        "quantity": 1,
                        "total": 90_000,
                    }
                ],
                output,
                kind="loss",
                lang="uz",
            )
            workbook = load_workbook(path)
            sheet = workbook["Yo‘qolgan tovarlar"]
            self.assertEqual(
                [cell.value for cell in sheet[1]],
                [
                    "Tovar nomi",
                    "Variant / SKU",
                    "Shtrix-kod",
                    "Yo‘qolgan, dona",
                    "1 dona uchun qoplama",
                    "Jami",
                ],
            )
            workbook.close()


if __name__ == "__main__":
    unittest.main()
