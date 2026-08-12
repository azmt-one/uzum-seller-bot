from __future__ import annotations

from pathlib import Path


# R54 changes the intended result of one legacy integration scenario: a complete,
# internally consistent FBO balance gap is now a reportable loss row instead of
# a diagnostic-only candidate. Keep the rest of the long import smoke byte-for-
# byte identical and replace only that assertion block at execution time. This
# makes the migration explicit without weakening any of the existing smoke
# coverage.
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

new_block = '''assert candidate_unavailable == []
assert len(candidate_loss_rows) == 1
assert candidate_loss_rows[0]["missing"] == 2
assert candidate_loss_rows[0]["missing_derived"] is True
assert candidate_loss_rows[0]["missing_source_hint"] == "calculated_fbo_balance"
assert candidate_status["missing_data_available"] is True
assert candidate_status["stock_balance_candidate_rows"] == 0
assert candidate_status["stock_balance_candidate_units"] == 0
candidate_sources = main.stock_balance_candidate_rows(candidate_status)
assert candidate_sources == []
claim_rows, claim_summary = main.prepare_compensation_rows(
    candidate_loss_rows,
    kind="loss",
)
assert len(claim_rows) == 1
assert claim_rows[0]["quantity"] == 2
assert claim_summary["quantity"] == 2
'''

if source.count(old_block) != 1:
    raise AssertionError("R54 import smoke migration block was not found exactly once")

compiled = compile(source.replace(old_block, new_block), str(legacy_path), "exec")
namespace = {
    "__name__": "__main__",
    "__file__": str(legacy_path),
    "__package__": None,
}
exec(compiled, namespace, namespace)
