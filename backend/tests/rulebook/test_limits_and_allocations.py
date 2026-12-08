"""Engine capabilities from the 2026-12-08 MCA call: limit caps (`at_most`) and schedule-rating `allocations`."""
import json

import pytest

from app.rulebook.configured import RulebookError, apply_rulebook, load_rulebook
from app.rulebook.primitives import parse_limit

LIMITS = ["No Coverage", "25/50", "100/200", "100/300", "250/500", "500/1,000", "1,000/1,000", "300,000"]


def _write(tmp_path, data):
    path = tmp_path / "book.json"
    path.write_text(json.dumps({"lob": "TEST", "version": "1", "rules": [], **data}))
    return path


def _limit_book(tmp_path, *, weights=None, bound_field="vehicle.bi", extra=None):
    uninsured = {"id": "vehicle.um", "sheet": "Vehicle", "header": "Uninsured", "allowed_values": LIMITS,
                 "snap_to_allowed": True, "at_most": bound_field}
    if weights:
        uninsured.update(randomize=True, weights=weights)
    fields = [
        {"id": "vehicle.bi", "sheet": "Vehicle", "header": "Optional BI", "allowed_values": LIMITS,
         "snap_to_allowed": True},
        uninsured,
        {"id": "vehicle.uim", "sheet": "Vehicle", "header": "Underinsured", "allowed_values": LIMITS,
         "snap_to_allowed": True, "at_most": "vehicle.um"},
        *(extra or []),
    ]
    return load_rulebook(_write(tmp_path, {"fields": fields}))


def _vehicles(*triples):
    return {"Vehicle": {"data": [
        {"Test Case": f"TS-01-01-{index:02d}", "Optional BI": bi, "Uninsured": um, "Underinsured": uim}
        for index, (bi, um, uim) in enumerate(triples, start=1)]}}


def _limits(result):
    return [(row["Optional BI"], row["Uninsured"], row["Underinsured"]) for row in result["Vehicle"]["data"]]


def test_parse_limit_reads_split_single_and_text_limits():
    assert parse_limit("100/300") == (100_000, 300_000)
    assert parse_limit("1,000/1,000") == (1_000_000, 1_000_000)
    assert parse_limit("300,000") == (300_000, 300_000)
    assert parse_limit("500") == (500, 500)
    assert parse_limit("No Coverage") is None and parse_limit("") is None and parse_limit("1/2/3") is None


def test_at_most_lowers_a_limit_above_its_bound_per_person_and_per_accident(tmp_path):
    book = _limit_book(tmp_path)
    result = apply_rulebook(book, _vehicles(
        ("250/500", "500/1,000", "500/1,000"),   # both above: UM -> 250/500, then UIM -> 250/500
        ("500/1,000", "250/500", "1,000/1,000"),  # UM fits; UIM above UM
        ("100/300", "250/500", "25/50"),          # per person 250 > 100: UM -> 100/300
        ("300,000", "250/500", "100/200"),        # single limit: 500 per accident > 300 -> last fit, 300,000
        ("No Coverage", "500/1,000", "500/1,000"),  # a text bound sets no cap
    ), driver_count=1, vehicle_count=5)
    assert _limits(result) == [
        ("250/500", "250/500", "250/500"),
        ("500/1,000", "250/500", "250/500"),
        ("100/300", "100/300", "25/50"),
        ("300,000", "300,000", "100/200"),
        ("No Coverage", "500/1,000", "500/1,000"),
    ]


def test_at_most_prefers_weighted_options_and_falls_back_to_any_that_fits(tmp_path):
    # Uninsured picks only 100/200 or 1,000/1,000; under a 250/500 bound the weighted 100/200 wins over the
    # larger but unweighted 250/500, and a 25/50 bound leaves only an unweighted option.
    book = _limit_book(tmp_path, weights=[0, 0, 1, 0, 0, 0, 1, 0])
    data = _vehicles(("250/500", "", "1,000/1,000"), ("25/50", "", "1,000/1,000"))
    for seed in range(4):
        result = apply_rulebook(book, data, driver_count=1, vehicle_count=2, seed=seed)
        assert _limits(result) == [("250/500", "100/200", "100/200"), ("25/50", "25/50", "25/50")]


def test_at_most_rejects_unknown_other_sheet_self_and_cyclic_bounds(tmp_path):
    other = {"id": "policy.limit", "sheet": "Policy", "header": "Limit"}
    for bound in ("vehicle.missing", "policy.limit", "vehicle.um"):
        with pytest.raises(RulebookError, match="at_most"):
            _limit_book(tmp_path, bound_field=bound, extra=[other])
    with pytest.raises(RulebookError, match="at_most cycle"):
        _limit_book(tmp_path, bound_field="vehicle.uim")
    with pytest.raises(RulebookError, match="at_most"):
        load_rulebook(_write(tmp_path, {"fields": [
            {"id": "vehicle.bi", "sheet": "Vehicle", "header": "Optional BI"},
            {"id": "vehicle.um", "sheet": "Vehicle", "header": "Uninsured", "at_most": "vehicle.bi"}]}))


# --- allocations ---------------------------------------------------------------------------------

FACTORS = ("Safety", "Management", "Equipment", "Employees")


def _allocation_book(tmp_path, *, rules=(), **overrides):
    fields = [{"id": "policy.fleet", "sheet": "Policy", "header": "Fleet"},
              {"id": "sheet.transaction", "sheet": "IRPM", "header": "Transactions"},
              {"id": "sheet.total", "sheet": "IRPM", "header": "Adjustment"},
              {"id": "sheet.judgment", "sheet": "IRPM", "header": "Judgment"}]
    for factor in FACTORS:
        for part in ("Credit", "Debit", "Note"):
            fields.append({"id": f"sheet.{factor.lower()}_{part.lower()}", "sheet": "IRPM",
                           "header": f"{factor} {part}"})
    allocation = {
        "id": "irpm", "total": "sheet.total", "range": [-40, 0], "suffix": "%",
        "ranges": [{"when": {"ref": "policy.fleet", "op": "eq", "value": "Yes"}, "range": [-40, 25]}],
        "blank_when": {"ref": "sheet.transaction", "op": "eq", "value": "Cancellation"},
        "negative": [{"field": f"sheet.{factor.lower()}_credit", "max": 10, "note": f"sheet.{factor.lower()}_note",
                      "text": f"Above {factor}"} for factor in FACTORS],
        "positive": [{"field": f"sheet.{factor.lower()}_debit", "max": cap, "note": f"sheet.{factor.lower()}_note",
                      "text": f"Below {factor}"} for factor, cap in zip(FACTORS, (5, 5, 10, 5))],
        **overrides,
    }
    return load_rulebook(_write(tmp_path, {"fields": fields, "rules": list(rules), "allocations": [allocation]}))


def _irpm(fleet: str, transactions=("Issue From Quote", "Endorsement", "Cancellation", "Reinstatement") * 10):
    policy = [{"Test Case No": f"TS-{case:02d}-01", "Fleet": fleet} for case in range(1, len(transactions) + 1)]
    sheet = [{"Test Case No": f"TS-{case:02d}-01", "Transactions": transaction, "Adjustment": "-99%",
              "Judgment": "", **{f"{factor} {part}": "model" for factor in FACTORS for part in ("Credit", "Debit", "Note")}}
             for case, transaction in enumerate(transactions, start=1)]
    return {"Policy": {"data": policy}, "IRPM": {"data": sheet}}


def _split(row, part):
    return [int(row[f"{factor} {part}"].rstrip("%") or 0) for factor in FACTORS]


def test_allocation_splits_credits_ten_each_and_debits_five_five_ten_five(tmp_path):
    book = _allocation_book(tmp_path)
    for fleet, low, high in (("No", -40, 0), ("Yes", -40, 25)):
        rows = apply_rulebook(book, _irpm(fleet), driver_count=1, vehicle_count=1, seed=7)["IRPM"]["data"]
        totals = []
        for row in rows:
            if row["Transactions"] == "Cancellation":
                assert all(value == "" for key, value in row.items() if key not in {"Test Case No", "Transactions"})
                continue
            total = int(row["Adjustment"].rstrip("%"))
            totals.append(total)
            assert low <= total <= high
            credits, debits = _split(row, "Credit"), _split(row, "Debit")
            assert sum(credits) == max(-total, 0) and sum(debits) == max(total, 0)
            assert all(c <= 10 for c in credits) and all(d <= cap for d, cap in zip(debits, (5, 5, 10, 5)))
            filled = credits if total < 0 else debits
            assert filled == sorted(filled, key=lambda share: share == 0)  # filled in order, no gaps
            for factor, credit, debit in zip(FACTORS, credits, debits):
                assert row[f"{factor} Note"] == (f"Above {factor}" if credit else f"Below {factor}" if debit else "")
        assert min(totals) < -20 and (max(totals) > 10 if fleet == "Yes" else max(totals) <= 0)


def test_allocation_splits_a_pinned_total_and_rules_read_the_split(tmp_path):
    from app.rulebook.scenario_overrides import parse_overrides
    rules = [{"id": "credit_judgment", "target": "sheet.judgment",
              "when": {"ref": "sheet.safety_credit", "op": "is_blank", "value": False}, "value": {"literal": "credit"}}]
    book = _allocation_book(tmp_path, rules=rules)
    overrides, _ = parse_overrides(book, [{"scenario": 1, "field": "sheet.total", "value": "-23%"}])
    rows = apply_rulebook(book, _irpm("No", ("Issue From Quote",)), driver_count=1, vehicle_count=1,
                          overrides=overrides)["IRPM"]["data"]
    assert rows[0]["Adjustment"] == "-23%" and _split(rows[0], "Credit") == [10, 10, 3, 0]
    assert rows[0]["Judgment"] == "credit"


def test_allocation_rejects_small_parts_shared_targets_and_bad_ranges(tmp_path):
    with pytest.raises(RulebookError, match="cannot hold the range"):
        _allocation_book(tmp_path, range=[-50, 0])
    with pytest.raises(RulebookError, match="range"):
        _allocation_book(tmp_path, range=[0, -40])
    with pytest.raises(RulebookError, match="rule or link target"):
        _allocation_book(tmp_path, rules=[{"id": "x", "target": "sheet.safety_note", "value": {"literal": "x"}}])
    with pytest.raises(RulebookError, match="unknown or unrelated"):
        _allocation_book(tmp_path, blank_when={"ref": "sheet.missing", "op": "eq", "value": "x"})
