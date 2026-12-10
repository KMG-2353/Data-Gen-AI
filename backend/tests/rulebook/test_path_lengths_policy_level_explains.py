"""Engine capabilities added for the 2026-12-02 MCA calls.

* ``structure.transaction_paths`` of different lengths (a retroactive test case with three
  endorsements before it, or an endorsement after it, has six transactions).
* Field ``policy_level``: one value per test case across every detail position and transaction
  (the portal updates Optional BI / UM / UIM / PD on every vehicle at once).
* Field ``explains``: an explanation is filled only when its Yes/No question is Yes.
* Rule value ``digits``: a deterministic N-digit number per test case (prior Policy Number).
* Field ``format`` ``mmddyyyy`` (the Policy screen date format, no slashes).
* Yes/No dropdowns snap a leading "Yes"/"No" ("Yes - small quantities of fuel" -> Yes).
"""
from __future__ import annotations

import json
from pathlib import Path
import re

import pytest

from app.policies.auto_policy import AutoPolicyProfile, plan_transactions, scenario_count_for_rows
from app.rulebook.configured import RulebookError, apply_rulebook, load_rulebook, prompt_constraints, snap_to_allowed

YES_NO = ["Yes", "No"]


def _book(tmp_path: Path, fields, rules=(), structure=None) -> object:
    data = {"lob": "MCA", "version": "1", "fields": list(fields), "rules": list(rules)}
    if structure is not None:
        data["structure"] = structure
    path = tmp_path / "book.json"
    path.write_text(json.dumps(data))
    return load_rulebook(path)


# --- Paths of different lengths -------------------------------------------------------------------------

STRUCTURE = {
    "transaction_paths": [["Issue", "Endorsement", "Retroactive"], ["Issue", "Endorsement", "Endorsement", "Retroactive"]],
    "path_cycle": [0, 1, 1],
    "transaction_sheets": ["Policy"], "scenario_sheets": ["Application"], "detail_sheets": ["Vehicle"],
}


def test_transaction_paths_may_differ_in_length(tmp_path):
    book = _book(tmp_path, [{"id": "policy.city", "sheet": "Policy", "header": "City"}],
                 [{"id": "city", "target": "policy.city", "value": {"cycle": ["A", "B", "C"]}}], STRUCTURE)
    profile = AutoPolicyProfile("X", book.transaction_paths, book.transaction_sheets, book.scenario_sheets,
                                book.detail_sheets, path_cycle=book.path_cycle)
    plan = plan_transactions(3, profile)
    assert [len([item for item in plan if item.scenario == s]) for s in (1, 2, 3)] == [3, 4, 4]
    rows = [{"Test Case No": item.case_id, "City": ""} for item in plan]
    out = apply_rulebook(book, {"Policy": {"data": rows}}, 1, 1)["Policy"]["data"]
    # A scenario-cycled rule advances once per test case, whatever its path length.
    assert [row["City"] for row in out] == ["A"] * 3 + ["B"] * 4 + ["C"] * 4


def test_scenario_count_for_rows_follows_the_path_cycle():
    profile = AutoPolicyProfile("X", (("A", "B"), ("A", "B", "C")), frozenset({"Policy"}), frozenset({"S"}),
                                frozenset({"D"}), path_cycle=(0, 1))
    assert [scenario_count_for_rows(rows, profile) for rows in (2, 5, 7, 10)] == [1, 2, 3, 4]
    for rows in (0, 3, 4, 6):
        with pytest.raises(ValueError):
            scenario_count_for_rows(rows, profile)


def test_mca_handler_plans_rows_of_unequal_paths(tmp_path):
    from app.policies.mca import handler_from_rulebook

    original = json.loads((Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json").read_text())
    original["structure"]["transaction_paths"] = [["Issue From Quote", "New Business"],
                                                  ["Issue From Quote", "New Business", "Endorsement"]]
    original["structure"]["path_cycle"] = [0, 1]
    original["structure"]["detail_changes"]["transactions"] = ["Endorsement"]
    original["structure"]["detail_changes"].pop("back_dated")  # no Retroactive on these paths
    path = tmp_path / "mca.json"
    path.write_text(json.dumps(original))
    handler = handler_from_rulebook(load_rulebook(path))
    count, _ = handler.build_sheet_context("Policy", None, None, 3)
    assert count == 2 + 3 + 2
    rows = handler.post_process([{"Test Case No": "x", "Transactions": "x"} for _ in range(count)], "Policy", "")
    assert [row["Test Case No"] for row in rows] == [
        "TS-01-01", "TS-01-02", "TS-02-01", "TS-02-02", "TS-02-03", "TS-03-01", "TS-03-02"]


# --- policy_level ---------------------------------------------------------------------------------------

def _limits_book(tmp_path, policy_level=True):
    return _book(tmp_path, [
        {"id": "vehicle.case", "sheet": "Vehicle", "header": "Test Case No"},
        {"id": "vehicle.obi", "sheet": "Vehicle", "header": "Optional BI", "allowed_values": ["100/200", "100,000"],
         "snap_to_allowed": True, "randomize": True, "policy_level": policy_level},
        {"id": "vehicle.pd", "sheet": "Vehicle", "header": "Property Damage", "allowed_values": ["Included", "150,000"],
         "snap_to_allowed": True},
    ], [{"id": "pd_included", "target": "vehicle.pd", "when": {"ref": "vehicle.obi", "op": "eq", "value": "100,000"},
         "value": {"literal": "Included"}},
        {"id": "pd_amount", "target": "vehicle.pd", "when": {"ref": "vehicle.obi", "op": "eq", "value": "100/200"},
         "value": {"literal": "150,000"}}])


def test_policy_level_field_has_one_value_per_test_case(tmp_path):
    rows = [{"Test Case No": f"TS-0{s}-0{t}-0{d}", "Optional BI": "", "Property Damage": ""}
            for s in (1, 2, 3, 4) for t in (1, 2) for d in (1, 2, 3)]
    for seed in range(5):
        out = apply_rulebook(_limits_book(tmp_path), {"Vehicle": {"data": rows}}, 1, 3, seed=seed)["Vehicle"]["data"]
        for scenario in ("TS-01", "TS-02", "TS-03", "TS-04"):
            picked = {(row["Optional BI"], row["Property Damage"]) for row in out
                      if row["Test Case No"].startswith(scenario)}
            assert len(picked) == 1, (seed, scenario, picked)     # rules read the held value
    plain = apply_rulebook(_limits_book(tmp_path, policy_level=False), {"Vehicle": {"data": rows}}, 1, 3)
    assert len({row["Optional BI"] for row in plain["Vehicle"]["data"][:6]}) == 2


def test_policy_level_must_be_boolean(tmp_path):
    with pytest.raises(RulebookError, match="policy_level"):
        _book(tmp_path, [{"id": "vehicle.obi", "sheet": "Vehicle", "header": "Optional BI", "policy_level": "yes"}])


# --- explains -------------------------------------------------------------------------------------------

def _explain_book(tmp_path, question_allowed=YES_NO):
    return _book(tmp_path, [
        {"id": "uq.case", "sheet": "UQ", "header": "Test Case No"},
        {"id": "uq.declined", "sheet": "UQ", "header": "Declined?", "allowed_values": question_allowed,
         "snap_to_allowed": True},
        {"id": "uq.explain", "sheet": "UQ", "header": "Explain", "explains": "uq.declined"},
    ])


def test_explanation_is_kept_only_for_a_yes_question(tmp_path):
    rows = [{"Test Case No": "TS-01-01", "Declined?": "Yes", "Explain": "Cancelled for nonpayment."},
            {"Test Case No": "TS-01-02", "Declined?": "Yes", "Explain": ""},       # Yes without a reason -> No
            {"Test Case No": "TS-01-03", "Declined?": "No", "Explain": "No losses."},
            {"Test Case No": "TS-01-04", "Declined?": "y", "Explain": " "}]
    out = apply_rulebook(_explain_book(tmp_path), {"UQ": {"data": rows}}, 1, 1)["UQ"]["data"]
    assert [(row["Declined?"], row["Explain"]) for row in out] == [
        ("Yes", "Cancelled for nonpayment."), ("No", ""), ("No", ""), ("No", "")]


def test_explanation_rule_is_named_in_the_model_prompt(tmp_path):
    text = prompt_constraints(_explain_book(tmp_path), "UQ")
    assert '"Explain"' in text and '"Declined?" is Yes' in text


@pytest.mark.parametrize("field", [
    {"id": "uq.explain", "sheet": "UQ", "header": "Explain", "explains": "uq.missing"},
    {"id": "uq.explain", "sheet": "UQ", "header": "Explain", "explains": "other.question"},
    {"id": "uq.explain", "sheet": "UQ", "header": "Explain", "explains": "uq.free"},
])
def test_explains_needs_a_yes_no_question_of_the_same_sheet(tmp_path, field):
    with pytest.raises(RulebookError, match="explains"):
        _book(tmp_path, [
            {"id": "uq.free", "sheet": "UQ", "header": "Free text"},
            {"id": "other.question", "sheet": "Other", "header": "Q", "allowed_values": YES_NO},
            field,
        ])


# --- digits ---------------------------------------------------------------------------------------------

def _digits_book(tmp_path, digits=8):
    return _book(tmp_path, [
        {"id": "uq.case", "sheet": "UQ", "header": "Test Case No"},
        {"id": "uq.prior", "sheet": "UQ", "header": "Prior Coverage"},
        {"id": "uq.number", "sheet": "UQ", "header": "Policy Number", "pattern": r"[1-9]\d{7}"},
    ], [{"id": "number", "target": "uq.number", "when": {"ref": "uq.prior", "op": "eq", "value": "Yes"},
         "value": {"digits": digits}},
        {"id": "no_number", "target": "uq.number", "when": {"ref": "uq.prior", "op": "ne", "value": "Yes"},
         "value": {"literal": ""}}])


def test_digits_value_is_one_number_per_test_case(tmp_path):
    rows = [{"Test Case No": f"TS-0{s}-0{t}", "Prior Coverage": "No" if s == 3 else "Yes", "Policy Number": "BSA-1"}
            for s in (1, 2, 3) for t in (1, 2, 3)]
    out = apply_rulebook(_digits_book(tmp_path), {"UQ": {"data": rows}}, 1, 1, seed=11)["UQ"]["data"]
    numbers = [row["Policy Number"] for row in out]
    assert all(re.fullmatch(r"[1-9]\d{7}", number) for number in numbers[:6])
    assert len(set(numbers[:3])) == 1 and len(set(numbers[3:6])) == 1 and numbers[0] != numbers[3]
    assert numbers[6:] == ["", "", ""]
    again = apply_rulebook(_digits_book(tmp_path), {"UQ": {"data": rows}}, 1, 1, seed=11)["UQ"]["data"]
    assert [row["Policy Number"] for row in again] == numbers          # deterministic for one seed


@pytest.mark.parametrize("digits", [0, 19, "8", True])
def test_digits_value_needs_a_small_positive_integer(tmp_path, digits):
    with pytest.raises(RulebookError, match="digits"):
        _digits_book(tmp_path, digits)


# --- mmddyyyy format and Yes/No snapping ----------------------------------------------------------------

def test_mmddyyyy_format_drops_slashes_and_is_idempotent(tmp_path):
    book = _book(tmp_path, [{"id": "uq.expires", "sheet": "UQ", "header": "Expiration Date", "format": "mmddyyyy"}])
    rows = [{"Expiration Date": value} for value in ("01/21/2028", "01212028", "2028-01-21", "", "soon")]
    out = apply_rulebook(book, {"UQ": {"data": rows}}, 1, 1)
    assert [row["Expiration Date"] for row in out["UQ"]["data"]] == ["01212028", "01212028", "01212028", "", "soon"]
    twice = apply_rulebook(book, out, 1, 1)
    assert twice == out


@pytest.mark.parametrize(("value", "expected"), [
    ("Yes — small quantities of fuel", "Yes"), ("No - none kept on premises", "No"), ("yes", "Yes"),
    ("Y", "Yes"), ("No.", "No")])
def test_yes_no_dropdown_snaps_a_leading_answer(value, expected):
    assert snap_to_allowed(value, ("Yes", "No"), 0, "Any exposure") == expected


# --- Rules read the carried-forward Policy row ------------------------------------------------------------

def test_rules_read_the_policy_row_that_carry_forward_settles(tmp_path):
    """A Reinstatement repeats its Cancellation's Policy row; a rule on another sheet that reads a
    Policy flag must see the repeated value, never the model's own Reinstatement value."""
    path = tmp_path / "book.json"
    path.write_text(json.dumps({"lob": "MCA", "version": "1", "fields": [
        {"id": "policy.case", "sheet": "Policy", "header": "Test Case No"},
        {"id": "policy.transaction", "sheet": "Policy", "header": "Transactions"},
        {"id": "policy.doc", "sheet": "Policy", "header": "DOC?"},
        {"id": "doc.case", "sheet": "DOC", "header": "Test Case No"},
        {"id": "doc.collision", "sheet": "DOC", "header": "Collision",
         "required_when": {"ref": "policy.doc", "op": "eq", "value": "Yes"}},
    ], "rules": [{"id": "blank", "target": "doc.collision", "when": {"ref": "policy.doc", "op": "ne", "value": "Yes"},
                  "value": {"literal": ""}}],
        "carry_forward": [{"sheet": "Policy", "when": {"ref": "policy.transaction", "op": "eq", "value": "Reinstatement"},
                           "keep": ["policy.case", "policy.transaction"]}]}))
    book = load_rulebook(path)
    policy = [{"Test Case No": "TS-01-01", "Transactions": "Cancellation", "DOC?": "Yes"},
              {"Test Case No": "TS-01-02", "Transactions": "Reinstatement", "DOC?": "No"}]
    doc = [{"Test Case No": "TS-01-01", "Collision": "500"}, {"Test Case No": "TS-01-02", "Collision": "500"}]
    out = apply_rulebook(book, {"Policy": {"data": policy}, "DOC": {"data": doc}}, 1, 1)
    assert [row["DOC?"] for row in out["Policy"]["data"]] == ["Yes", "Yes"]
    assert [row["Collision"] for row in out["DOC"]["data"]] == ["500", "500"]
