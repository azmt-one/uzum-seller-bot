from __future__ import annotations

from pathlib import Path


# R62 rejects the former current-counter formula after real shop data proved
# that its fields are not one lifetime ledger. Keep the rest of the long import
# smoke byte-for-byte identical and replace only that historical migration
# block at execution time.
legacy_path = Path(__file__).with_name("import_smoke_base.py")
source = legacy_path.read_text(encoding="utf-8")

old_block = '''assert candidate_loss_rows == []
assert candidate_unavailable == []
assert candidate_status["stock_balance_candidate_rows"] == 1
assert candidate_status["stock_balance_candidate_units"] == 2
candidate_sources = main.stock_balance_candidate_rows(candidate_status)
assert len(candidate_sources) == 1
assert candidate_sources[0]["gap"] == 2
candidate_report_rows, candidate_report_summary = (
    main.prepare_loss_candidate_rows(candidate_sources)
)
assert candidate_report_summary["known_estimated_value"] == 180000
assert candidate_report_rows[0]["estimated_compensation"] == 90000
claim_rows, _claim_summary = main.prepare_compensation_rows(
    candidate_sources,
    kind="loss",
)
assert claim_rows == []
'''

new_block = '''assert candidate_unavailable == ["HISTORY_INCOMPLETE"]
assert candidate_loss_rows == []
assert candidate_status["missing_data_available"] is False
assert candidate_status["loss_truth_snapshot"].status.value == "INCOMPLETE"
assert candidate_status["stock_balance_model_supported"] is False
assert candidate_status["stock_balance_candidate_rows"] == 0
assert candidate_status["stock_balance_candidate_units"] == 0
assert candidate_status["stock_balance_untrusted_gap_rows"] == 1
assert candidate_status["stock_balance_untrusted_gap_units"] == 2
assert len(candidate_status["stock_counter_diagnostics"]) == 1
assert candidate_status["stock_counter_diagnostics"][0]["audit_gap"] == 2
candidate_sources = main.stock_balance_candidate_rows(candidate_status)
assert candidate_sources == []
claim_rows, _claim_summary = main.prepare_compensation_rows(
    candidate_loss_rows,
    kind="loss",
)
assert claim_rows == []
'''

if source.count(old_block) != 1:
    raise AssertionError("R62 import smoke migration block was not found exactly once")

legacy_unavailable_assertions = '''assert "Проверка пока не завершена" in untrusted_text
assert "повторит полную сверку" in untrusted_text
'''

authoritative_unavailable_assertions = '''assert "Точная проверка потерь недоступна" in untrusted_text
assert "не восстанавливают прошлые потери" in untrusted_text
'''

if source.count(legacy_unavailable_assertions) != 1:
    raise AssertionError(
        "R62 unavailable-source smoke assertions were not found exactly once"
    )

migrated_source = source.replace(old_block, new_block).replace(
    legacy_unavailable_assertions,
    authoritative_unavailable_assertions,
)
compiled = compile(migrated_source, str(legacy_path), "exec")
namespace = {
    "__name__": "__main__",
    "__file__": str(legacy_path),
    "__package__": None,
}
exec(compiled, namespace, namespace)
