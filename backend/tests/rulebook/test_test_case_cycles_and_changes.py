"""Engine capabilities added for the 2026-12-03 MCA call.

* A rule ``cycle`` with ``"per": "test_case"`` advances by Test Case number on every sheet
  (detail rows of one test case share a choice), and a cycle may list blank choices.
* ``context.detail`` reads a row's detail position (driver/vehicle number; 0 elsewhere).
* Field ``max_words`` keeps the first words of a free-text cell (Agent Remarks).
* ``structure.coverage_changes``: Edit / Delete of an optional coverage tab on a change transaction.
* ``structure.part_deletes``: a detail record drops one of its parts (a loss payee) on a change transaction.
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.rulebook.configured import (
    RulebookError, _apply_rules, _read, _truncate_words, coverage_change_kinds, load_rulebook,
    prompt_constraints,
)

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
LIMOUSINES = "Funeral Directors – Limousines"


def _variant(tmp_path: Path, change) -> Path:
    data = json.loads(RULEBOOK.read_text())
    change(data)
    target = tmp_path / "mca.json"
    target.write_text(json.dumps(data))
    return target


def _only_rule(rule):
    def change(data):
        data["rules"] = [rule]
    return change


def test_per_test_case_cycle_gives_every_detail_row_of_a_test_case_one_choice(tmp_path):
    book = load_rulebook(_variant(tmp_path, _only_rule({
        "id": "freeform_first_vehicle", "target": "vehicle.freeform_type",
        "when": {"ref": "context.detail", "op": "eq", "value": 1},
        "value": {"cycle": [LIMOUSINES, ""], "per": "test_case"}})))
    rows = [{"Test Case No": f"TS-{s:02d}-{t:02d}-{d:02d}", "FreeForm Type": "model"}
            for s in (1, 2, 3) for t in (1, 2, 3) for d in (1, 2)]
    _apply_rules(book, {"Vehicle": {"data": rows}}, {f.id: f for f in book.fields}, {}, {})
    picked = {(row["Test Case No"][:5], row["Test Case No"][-2:]): set() for row in rows}
    for row in rows:
        picked[(row["Test Case No"][:5], row["Test Case No"][-2:])].add(row["FreeForm Type"])
    assert picked == {("TS-01", "01"): {LIMOUSINES}, ("TS-02", "01"): {""}, ("TS-03", "01"): {LIMOUSINES},
                      ("TS-01", "02"): {"model"}, ("TS-02", "02"): {"model"}, ("TS-03", "02"): {"model"}}


def test_detail_position_context_reads_the_test_case_id():
    assert _read("context.detail", {}, {"Test Case No": "TS-04-03-02"}, "Vehicle", None, {}) == 2
    assert _read("context.detail", {}, {"Test Case No": "TS-04-03"}, "Policy", None, {}) == 0


@pytest.mark.parametrize("value", [
    {"cycle": ["", ""], "per": "test_case"},          # never assigns anything
    {"cycle": ["Yes", "No"], "per": "row"},           # unknown cycle scope
    {"literal": "Yes", "per": "test_case"},           # per only qualifies a cycle
    {"cycle": ["Yes", None]},
])
def test_invalid_cycles_fail_at_load(tmp_path, value):
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, _only_rule({"id": "x", "target": "policy.account_credit", "value": value})))


def test_max_words_keeps_the_first_words_and_is_named_in_the_prompt():
    assert _truncate_words("Property maintenance contractor; seasonal.", 2) == "Property maintenance"
    assert _truncate_words("Verified.", 2) == "Verified"
    assert _truncate_words("Prior coverage, verified", 2) == "Prior coverage"
    assert _truncate_words(_truncate_words("a b c", 2), 2) == "a b"            # idempotent
    assert _truncate_words("", 2) == "" and _truncate_words(None, 2) is None
    prompt = prompt_constraints(load_rulebook(RULEBOOK), "Underwriter Questionaire")
    assert '"Agent Remarks 1" must be blank or at most 2 words' in prompt


@pytest.mark.parametrize("bad", [0, "2", True])
def test_invalid_max_words_fails_at_load(tmp_path, bad):
    def change(data):
        next(f for f in data["fields"] if f["id"] == "underwriter_questionaire.agent_remarks_1")["max_words"] = bad
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, change))


def test_coverage_change_kinds_follow_each_tab_cycle_and_the_parent_tab():
    book = load_rulebook(RULEBOOK)
    kinds = [coverage_change_kinds(book.coverage_changes, n) for n in range(1, 11)]
    for n, by_sheet in enumerate(kinds, 1):
        assert by_sheet["NONOWN-PRTNR"] == by_sheet["Non Owned Vehicle"], n
    for sheet in ("Drive Other Car", "Hired Vehicle Coverage", "Non Owned Vehicle"):
        column = [by_sheet[sheet] for by_sheet in kinds]
        assert column.count("edit") == column.count("delete") == 2, (sheet, column)


def _coverage(change):
    def apply(data):
        change(data["structure"]["coverage_changes"])
    return apply


@pytest.mark.parametrize("change", [
    lambda c: c.update(transaction="Renewal"),                                         # not a path step
    lambda c: c["sheets"]["Drive Other Car"].update(cycle=["edit", "remove"]),         # unknown kind
    lambda c: c["sheets"]["Drive Other Car"].update(flag="vehicle.rental"),            # flag not on Policy
    lambda c: c["sheets"]["Drive Other Car"].update(action="vehicle.transaction"),     # action of another sheet
    lambda c: c["sheets"]["NONOWN-PRTNR"].update(follows="Vehicle"),                   # parent not a change sheet
    lambda c: c["sheets"]["Hired Vehicle Coverage"].update(
        edit={"hired_vehicle_coverage.excess_hired_if_any": [1000]}),                  # an edit needs two options
    lambda c: c["sheets"]["Drive Other Car"].pop("cycle"),                             # neither cycle nor follows
    lambda c: c["sheets"].update(Vehicle=c["sheets"]["Drive Other Car"]),              # a detail sheet
])
def test_invalid_coverage_changes_fail_at_load(tmp_path, change):
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, _coverage(change)))


def _part_delete(change):
    def apply(data):
        change(data["structure"]["part_deletes"][0])
    return apply


@pytest.mark.parametrize("change", [
    lambda p: p.update(sheet="Policy"),                                   # not a detail sheet
    lambda p: p.update(cycle=[False, False]),                             # never deletes
    lambda p: p.update(cycle=["yes"]),
    lambda p: p["parts"][0].update(marker="policy.agent"),                # marker on another sheet
    lambda p: p["parts"][1].update(set={"vehicle.auto_loan_lease": "Maybe"}),  # off the dropdown
    lambda p: p["parts"][0].update(clear=[]),
])
def test_invalid_part_deletes_fail_at_load(tmp_path, change):
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, _part_delete(change)))
