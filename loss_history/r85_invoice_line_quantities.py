from __future__ import annotations

"""R93 quantity/status/custody boundary with data-truth guards.

R85 proved that the live shop can expose thousands of accepted invoice SKU
lines while every movement baseline is still zero. R86 keeps the R85 direct
child precedence and adds two source-level recovery rules via
``r86_quantity_recovery``:

* mathematically recover one zero child from an exact positive parent residual;
* merge complementary Seller OpenAPI and manager-cabinet quantities SKU-by-SKU
  for the same accepted invoice instead of discarding one equal-size wrapper.

R87 then captured the live quantity boundary and proved that all 2,840 union
lines already have positive raw and normalized shipment quantities. R88 fixed
the next gate: R75 must honor ``invoiceStatus`` before a secondary generic
``status`` field, exactly like the R71 accepted-invoice source does.

The first real post-R88 ledger then proved that declared ``quantityToStock`` was
being counted as warehouse custody before acceptance. R89 moves the conservation
baseline to ``quantityAccepted`` so reception differences do not become false
warehouse-loss candidates.

R90 leaves that movement formula intact and fixes publication integrity: an old
Market Plus fixture is QA-only, and globally incomplete historical candidates
cannot leak into normal customer-facing reports as exact confirmed losses or as
a false all-clear zero.

R91 is diagnostic-only. It keeps the R89 formula and R90 publication policy
unchanged, but replaces bare ``samples=invoice`` mapping telemetry with a
bounded, secret-free view of top-level/nested DTO keys and allow-listed identity
values.

R92 narrows the R90 block mathematically. When the only unresolved mapping rows
are accepted FBO invoice rows and every subtractive outbound movement is mapped,
the already mapped positive gaps are monotone lower bounds: omitted accepted
units can only increase those gaps. R92 publishes those rows explicitly as a
verified minimum, while keeping exact/zero authority disabled. Any unmapped
return/FBS/reverse movement still blocks publication.

R93 does not change the loss formula. It hardens data-truth boundaries around
Shop ID routing, stable-ID report/cost grouping, explicit lower-bound labelling,
manager-cabinet response integrity, Seller OpenAPI response integrity,
cross-process notification delivery, and administrator raw-vs-calculated stock
and Finance identity diagnostics.
"""

from collections.abc import Mapping
from decimal import Decimal, InvalidOperation
from typing import Any, Callable

FORMULA_VERSION = 24
MAPPING_STRATEGY = "r92_safe_invoice_lower_bound_with_r91_evidence_r90_truth_r89_custody"


def _parse_nonnegative_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        return None
    return int(number)


def _direct_alias_value(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
) -> tuple[int | None, bool, int]:
    """Read ordered aliases from this SKU-line mapping only, never nested DTOs."""

    folded: dict[str, list[Any]] = {}
    for key, raw in source.items():
        folded.setdefault(str(key).casefold(), []).append(raw)

    hits = 0
    for alias in aliases:
        values: set[int] = set()
        for raw in folded.get(str(alias).casefold(), []):
            parsed = _parse_nonnegative_int(raw)
            if parsed is None:
                continue
            hits += 1
            values.add(parsed)
        if not values:
            continue
        if len(values) > 1:
            return None, True, hits
        return next(iter(values)), False, hits
    return None, False, hits


def _semantic_name(aliases: tuple[str, ...]) -> str:
    lowered = {str(value).casefold() for value in aliases}
    if "quantitytostock" in lowered or "tostock" in lowered:
        return "quantityToStock"
    if "quantityaccepted" in lowered or "acceptedquantity" in lowered:
        return "quantityAccepted"
    return ""


def quantity_from_normalized_line(
    source: Mapping[str, Any],
    aliases: tuple[str, ...],
    *,
    fallback: Callable[
        [Mapping[str, Any], tuple[str, ...]],
        tuple[int | None, bool, int],
    ],
) -> tuple[int | None, bool, int]:
    """Prefer canonical direct SKU quantities; recurse only for legacy shapes."""

    semantic = _semantic_name(aliases)
    conflicts = source.get("_r86_quantity_conflicts")
    if semantic and isinstance(conflicts, (list, tuple, set)) and semantic in {
        str(value) for value in conflicts
    }:
        return None, True, 0

    value, conflict, hits = _direct_alias_value(source, aliases)
    if value is not None or conflict:
        return value, conflict, hits
    return fallback(source, aliases)


# Imported last on purpose: loss_history.__init__ imports R79/R73/R84 before this
# module, so installation patches only already-loaded reconciliation helpers and
# cannot create a recursive import path.
from . import r86_quantity_recovery as _r86_quantity_recovery  # noqa: E402
from . import r87_live_quantity_evidence as _r87_live_quantity_evidence  # noqa: E402
from . import r88_invoice_status_precedence as _r88_invoice_status_precedence  # noqa: E402
from . import r89_accepted_custody_baseline as _r89_accepted_custody_baseline  # noqa: E402
from . import r90_production_truth as _r90_production_truth  # noqa: E402
from . import r91_unmapped_identity_evidence as _r91_unmapped_identity_evidence  # noqa: E402
from . import r92_invoice_only_lower_bound as _r92_invoice_only_lower_bound  # noqa: E402
from . import r93_cabinet_json_truth as _r93_cabinet_json_truth  # noqa: E402
from . import r93_cost_cache_truth as _r93_cost_cache_truth  # noqa: E402
from . import r93_cost_identity_strict as _r93_cost_identity_strict  # noqa: E402
from . import r93_data_truth_boundaries as _r93_data_truth_boundaries  # noqa: E402
from . import r93_debug_data as _r93_debug_data  # noqa: E402
from . import r93_finance_identity_probe as _r93_finance_identity_probe  # noqa: E402
from . import r93_finance_identity_truth as _r93_finance_identity_truth  # noqa: E402
from . import r93_outbox_claim as _r93_outbox_claim  # noqa: E402
from . import r93_seller_json_truth as _r93_seller_json_truth  # noqa: E402
from . import r93_worker_leases as _r93_worker_leases  # noqa: E402

_r86_quantity_recovery.install()
_r87_live_quantity_evidence.install()
_r88_invoice_status_precedence.install()
_r89_accepted_custody_baseline.install()
_r90_production_truth.install()
_r91_unmapped_identity_evidence.install()
_r92_invoice_only_lower_bound.install()
_r93_cabinet_json_truth.install()
_r93_seller_json_truth.install()
_r93_data_truth_boundaries.install()
_r93_cost_identity_strict.install()
_r93_cost_cache_truth.install()
_r93_debug_data.install()
_r93_finance_identity_probe.install()
_r93_finance_identity_truth.install()
_r93_outbox_claim.install()
# Install after outbox so this wrapper composes around the existing late runtime
# binding hook instead of replacing it.
_r93_worker_leases.install()


__all__ = [
    "FORMULA_VERSION",
    "MAPPING_STRATEGY",
    "quantity_from_normalized_line",
]
