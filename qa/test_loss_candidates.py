from __future__ import annotations

"""R74 regression facade for historical loss-candidate tests."""

import loss_candidates_tests_legacy as _legacy


class LossCandidateReportTests(_legacy.LossCandidateReportTests):
    def test_historical_claim_workbook_labels_its_calculated_source(self) -> None:
        source = self._candidate(
            missing=2,
            accepted=12,
            accounted=10,
            fbo_sold=4,
            current_stock=6,
            seller_returns=0,
            buyer_returns_in_transit=0,
            compensated=0,
            confirmed_loss=False,
            claim_eligible=True,
            reconciliation_complete=True,
            evidence_level="historical_fbo_reconciliation",
            data_source="historical_fbo_reconciliation",
        )
        rows, _summary = _legacy.prepare_compensation_rows([source], kind="loss")
        with _legacy.tempfile.TemporaryDirectory() as directory:
            output = _legacy.Path(directory) / "historical-loss.xlsx"
            _legacy.build_compensation_workbook(
                rows,
                output,
                kind="loss",
                lang="ru",
            )
            workbook = _legacy.load_workbook(output, data_only=False)
            try:
                self.assertEqual(workbook.sheetnames, ["Потерянные товары"])
                self.assertEqual(
                    [cell.value for cell in workbook.active[1]],
                    [
                        "Название товара",
                        "Вариант / SKU",
                        "Штрих-код",
                        "Потеряно, шт.",
                        "Возмещение за 1 шт.",
                        "Сумма",
                    ],
                )
                self.assertEqual(workbook.active["D2"].value, 2)
                self.assertNotIn("FBO сверка", workbook.sheetnames)
                self.assertEqual(
                    workbook.active.oddFooter.center.text,
                    "Seller.pro.uz",
                )
            finally:
                workbook.close()


if __name__ == "__main__":
    _legacy.unittest.main()
