from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from loss_parity_diagnostic import compare_losses, read_bot_diagnostic, read_market_plus, run


class LossParityDiagnosticTests(unittest.TestCase):
    def _market(self, path: Path) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "Yo'qolgan tovarlar"
        ws.append(["Market Plus report"])
        ws.append(["Штрих-код", "Товар", "Количество", "Сумма"])
        ws.append(["100001", "A", 3, 300000])
        ws.append(["100001", "A", 2, 200000])
        ws.append(["100002", "B", 1, 150000])
        ws.append(["100004", "Only market", 4, 400000])
        wb.save(path)

    def _bot(self, path: Path) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "Потерянные SKU"
        ws.append(["Product ID", "SKU ID", "Штрих-код", "Товар", "Потеряно", "Оценка суммы"])
        ws.append([1, 11, "100001", "A", 5, 500000])
        ws.append([2, 22, "100002", "B", 2, 300000])
        ws.append([3, 33, "100003", "Only bot", 3, 330000])
        ledger = wb.create_sheet("FBO ledger")
        ledger.append([
            "SKU ID", "Штрих-код", "Товар", "Принято FBO", "quantitySold всего",
            "Завершено FBS/DBS", "Продажи FBO", "Текущие состояния FBO",
            "Возвраты продавцу", "Возвраты в пути", "Компенсировано", "Учтено",
            "Расчётная потеря", "Строка полностью сверена", "Причина/статус",
        ])
        ledger.append([22, "100002", "B", 10, 6, 0, 6, 2, 0, 0, 0, 8, 2, "да", "complete"])
        wb.save(path)

    def test_detects_parity_buckets_and_aggregates_market_duplicates(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            market_path = root / "market.xlsx"
            bot_path = root / "bot.xlsx"
            self._market(market_path)
            self._bot(bot_path)
            market = read_market_plus(market_path)
            bot, ledger = read_bot_diagnostic(bot_path)
            self.assertEqual(market["100001"].qty, 5)
            rows = {row.barcode: row for row in compare_losses(bot, market, ledger)}
            self.assertEqual(rows["100001"].status, "match")
            self.assertEqual(rows["100002"].status, "qty_mismatch")
            self.assertEqual(rows["100002"].qty_diff, 1)
            self.assertEqual(rows["100002"].accepted, 10)
            self.assertEqual(rows["100003"].status, "bot_only")
            self.assertEqual(rows["100004"].status, "market_plus_only")

    def test_run_writes_explainable_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            market_path = root / "market.xlsx"
            bot_path = root / "bot.xlsx"
            out = root / "parity.xlsx"
            self._market(market_path)
            self._bot(bot_path)
            report = run(bot_path, market_path, out)
            self.assertEqual(report["bot_skus"], 3)
            self.assertEqual(report["market_skus"], 3)
            self.assertEqual(report["qty_mismatch_skus"], 1)
            self.assertEqual(report["bot_only_skus"], 1)
            self.assertEqual(report["market_plus_only_skus"], 1)
            wb = load_workbook(out, data_only=True)
            self.assertIn("Сверка", wb.sheetnames)
            self.assertIn("Разное количество", wb.sheetnames)
            self.assertIn("Только Market Plus", wb.sheetnames)
            self.assertIn("Только бот", wb.sheetnames)
            self.assertIn("Итоги", wb.sheetnames)


if __name__ == "__main__":
    unittest.main()
