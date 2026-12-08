"""MCA rules from the 2026-12-03 QA call (shares of test cases, coverage-tab and loss-payee changes).

Source: "Call with Praveen Kumar" recording and transcript, 2026-12-03 (9m 28s).

* FreeForm on 3 of 10 test cases, blank elsewhere - 3:42 ("For 3 test cases, include a free form"), 4:06.
* FreeForm Rental is the vehicle's Rental value (AH = BH) - 4:17-4:54; always, also under FreeForm Auto Plus
  (decided 2026-12-03 after the call).
* Delete Loss Payee 1/2 on 2-3 of 10 test cases - 5:03-5:22; Yes on the first Endorsement, the payee is gone
  afterwards, deleting payee 1 ends the loan (decided after the call).
* Coverage tabs (Drive Other Car, Hired Vehicle Coverage, Non Owned Vehicle, NONOWN-PRTNR) get Edit and Delete,
  not only Add - 5:22-5:45; a Delete turns the Policy flag to No (decided after the call).
* Non-Owned Vehicle Coverage Yes on 7-8 of 10, NONOWN-PRTNR on one or two fewer - 5:50-7:10.
* Agent Remarks blank or one or two words - 7:20-7:45.
* Prior carrier (Carrier, Policy Number, Expiration Date, Expiring Premium) on 2-3 of 10 - 8:03; Prior Coverage
  Yes on 3 of 10 (decided after the call). Superseded by the 2026-12-08 call: Prior Coverage No everywhere.
* Related Policy also TBD (portal list BO / CF / CPP / TBD on screen at 1:44) - 1:19-1:50.
"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pytest

from app import main
from app.rulebook.configured import load_rulebook
from tests.policies import test_mca_review_rules as review

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
SCENARIOS = 10
TABS = {  # coverage tab -> (Policy flag, the value an Edit changes)
    "Drive Other Car": ("Drive Other Car Coverage?", "Collision"),
    "Hired Vehicle Coverage": ("Hired Vehicle Coverage?", "Excess Hired (If Any)"),
    "Non Owned Vehicle": ("Non-Owned Vehicle Coverage?", "# of Employees (If Any)"),
}
LP1 = ("Loss Payee Type", "Loss Payee Name", "Loss Payee Address", "Loss Payee City", "Loss Payee State",
       "Loss Payee Zip")
LP2 = tuple(header.replace("Loss Payee", "Loss Payee 2") for header in LP1)
REMARK = "Property maintenance contractor with seasonal snow removal; prior coverage verified."
_BASE_STUB = review._stub_model


def _stub_model(**kwargs):
    """Every test case buys every optional coverage, so each coverage change is visible."""
    rows = _BASE_STUB(**kwargs)
    for row in rows:
        for header, value in (("Non-Owned Vehicle Coverage?", "Yes"), ("Hired Vehicle Coverage?", "Yes"),
                              ("Drive Other Car Coverage?", "Yes"), ("# of Employees (If Any)", "3"),
                              ("Employees as Addl Insureds?", "Yes"), ("Excess Hired (If Any)", "2500"),
                              ("Collision", "500"), ("Comprehensive", "500"), ("Carrier", "Arbella"),
                              ("Expiration Date", "01142028"), ("Expiring Premium", "$2,450"),
                              ("Agent Remarks 1", REMARK), ("Agent Remarks 2", REMARK),
                              ("Agent Remarks 3", "Verified.")):
            if header in row:
                row[header] = value
    return rows


@pytest.fixture(scope="module")
def sheets():
    patch = pytest.MonkeyPatch()
    try:
        patch.setattr(main.secrets, "randbelow", lambda _: 4242)  # fixed dropdown seed: deterministic picks
        patch.setattr(review, "_stub_model", _stub_model)        # review._generate installs this stub
        yield review._generate(patch, scenarios=SCENARIOS, drivers=1, vehicles=2)
    finally:
        patch.undo()


def _case(row) -> tuple[int, int, int]:
    parts = [int(part) for part in row["Test Case No"].split("-")[1:]]
    return parts[0], parts[1], parts[2] if len(parts) > 2 else 0


def _by_scenario(rows) -> dict[int, list[dict]]:
    grouped = defaultdict(list)
    for row in rows:
        grouped[_case(row)[0]].append(row)
    return grouped


def _policy(sheets, scenario: int, step: int) -> dict:
    return next(row for row in sheets["Policy"] if _case(row)[:2] == (scenario, step))


def _change_step(sheets, scenario: int) -> int:
    """The first Endorsement of a test case carries the coverage and loss-payee changes."""
    return min(_case(row)[1] for row in sheets["Policy"]
               if _case(row)[0] == scenario and row["Transactions"] == "Endorsement")


# --- FreeForm (3:42, 4:17) --------------------------------------------------------------------------

def test_freeform_on_three_of_ten_test_cases_on_one_vehicle(sheets):
    freeform = defaultdict(set)
    for row in sheets["Vehicle"]:
        scenario, _, detail = _case(row)
        if row["FreeForm Type"]:
            freeform[scenario].add(detail)
            assert row["FreeForm Vehicle Transaction"] == "Yes" and row["FreeForm Street Address"]
        else:
            assert all(row[header] == "" for header in (
                "FreeForm Vehicle Transaction", "FreeForm Street Address", "FreeForm Auto Plus", "FreeForm Rental"))
    assert len(freeform) == 3, dict(freeform)
    assert all(details == {1} for details in freeform.values())
    for scenario in freeform:  # the same FreeForm vehicle on every transaction of its test case
        assert all(row["FreeForm Type"] for row in sheets["Vehicle"] if _case(row)[0] == scenario and _case(row)[2] == 1)


def test_freeform_rental_is_the_vehicle_rental(sheets):
    rows = [row for row in sheets["Vehicle"] if row["FreeForm Type"]]
    assert rows
    for row in rows:
        assert row["FreeForm Rental"] == row["Rental"], row["Test Case No"]
    assert any(row["FreeForm Rental"] != "No Coverage" for row in rows)  # not only the no-rental case


# --- Policy Non-Owned / NONOWN-PRTNR (5:50-7:10) ---------------------------------------------------------

def test_non_owned_on_eight_and_partners_on_seven_of_ten_test_cases(sheets):
    issued = [_policy(sheets, scenario, 1) for scenario in range(1, SCENARIOS + 1)]
    non_owned = {_case(row)[0] for row in issued if row["Non-Owned Vehicle Coverage?"] == "Yes"}
    partners = {_case(row)[0] for row in issued if row["NONOWN-PRTNR"] == "Yes"}
    assert len(non_owned) == 8 and len(partners) == 7 and partners < non_owned
    assert all(row["Non-Owned Vehicle Coverage?"] in {"Yes", "No"} and row["NONOWN-PRTNR"] in {"Yes", "No"}
               for row in sheets["Policy"])


# --- Underwriter Questionaire (7:20-8:30) --------------------------------------------------------------

def test_prior_coverage_and_carrier_only_together(sheets):
    # 2026-12-08 call replaced "Yes on 3 of 10": Prior Coverage is No on every test case.
    prior = {}
    for scenario, rows in _by_scenario(sheets["Underwriter Questionaire"]).items():
        answers = {row["Prior Coverage"] for row in rows}
        assert len(answers) == 1, scenario
        prior[scenario] = answers.pop()
        for row in rows:
            filled = [row[h] not in ("", None) for h in ("Carrier", "Policy Number", "Expiration Date", "Expiring Premium")]
            assert filled == [prior[scenario] == "Yes"] * 4, row["Test Case No"]
    assert set(prior.values()) == {"No"}


def test_agent_remarks_blank_or_one_or_two_words(sheets):
    values = [row[f"Agent Remarks {n}"] for row in sheets["Underwriter Questionaire"] for n in (1, 2, 3)]
    assert all(len(str(value).split()) <= 2 for value in values)
    assert "Property maintenance" in values and "Verified" in values  # cut at a word, trailing stop dropped


# --- Related Policy (1:19-1:50) --------------------------------------------------------------------------

def test_related_policy_is_bo_or_tbd_with_account_credit(sheets):
    related = set()
    for row in sheets["Policy"]:
        if row["Account Credit"] == "Yes":
            related.add(row["Related Policy"])
            assert row["Related policy #"] == "100074"
        else:
            assert row["Related Policy"] == row["Related policy #"] == ""
    assert related == {"BO", "TBD"}


# --- Coverage tabs Edit / Delete (5:22-5:45) -------------------------------------------------------------

@pytest.mark.parametrize("tab", list(TABS))
def test_coverage_tab_edit_or_delete_on_the_first_endorsement(sheets, tab):
    flag, edited = TABS[tab]
    kinds = set()
    for scenario, rows in _by_scenario(sheets[tab]).items():
        if _policy(sheets, scenario, 1)[flag] != "Yes":
            assert all(row["Transaction"] == "" for row in rows)
            continue
        change = _change_step(sheets, scenario)
        steps = {_case(row)[1]: row for row in rows}
        action = steps[change]["Transaction"]
        kinds.add(action)
        for step, row in steps.items():
            expected = "Add" if step == 1 else action if step == change else ""
            assert row["Transaction"] == expected, (scenario, step)
        policy_flags = [_policy(sheets, scenario, step)[flag] for step in sorted(steps)]
        if action == "Delete":  # the coverage is off from its Delete transaction on
            assert policy_flags == ["Yes"] * (change - 1) + ["No"] * (len(steps) - change + 1)
            assert all(value in ("", None) for step, row in steps.items() if step > change
                       for header, value in row.items() if header not in {"Test Case No", "Transactions"})
        else:
            assert set(policy_flags) == {"Yes"}, (scenario, policy_flags)
        if action == "Edit":
            assert steps[change][edited] not in ("", None) and steps[change][edited] != steps[1][edited]
    assert kinds == {"Edit", "Delete", ""}, kinds


def test_drive_other_car_edit_holds_the_new_deductibles(sheets):
    edits = 0
    for scenario, rows in _by_scenario(sheets["Drive Other Car"]).items():
        steps = {_case(row)[1]: row for row in rows}
        change = _change_step(sheets, scenario)
        if steps[change]["Transaction"] != "Edit":
            continue
        edits += 1
        before = (steps[1]["Collision"], steps[1]["Comprehensive"])
        after = (steps[change]["Collision"], steps[change]["Comprehensive"])
        assert all(old != new for old, new in zip(before, after))
        assert all((row["Collision"], row["Comprehensive"]) == (before if step < change else after)
                   for step, row in steps.items())
    assert edits


def test_nonown_prtnr_repeats_the_non_owned_vehicle_change(sheets):
    non_owned = {row["Test Case No"]: row for row in sheets["Non Owned Vehicle"]}
    deleted = 0
    for row in sheets["NONOWN-PRTNR"]:
        scenario, step, _ = _case(row)
        partnered = _policy(sheets, scenario, 1)["NONOWN-PRTNR"] == "Yes"
        action = non_owned[row["Test Case No"]]["Transaction"]
        assert row["Transaction"] == (action if partnered else ""), row["Test Case No"]
        assert row["Delete Coverage"] == ("Yes" if partnered and action == "Delete" else ""), row["Test Case No"]
        if row["Delete Coverage"]:
            deleted += 1
            assert _policy(sheets, scenario, step)["NONOWN-PRTNR"] == "No"
        if partnered and action == "Edit":
            assert row["# of Employees (If Any)"] == non_owned[row["Test Case No"]]["# of Employees (If Any)"]
    assert deleted


# --- Delete Loss Payee 1 / 2 (5:03-5:22) -------------------------------------------------------------------

def test_delete_loss_payee_on_the_first_endorsement_then_the_payee_is_gone(sheets):
    book = load_rulebook(RULEBOOK)
    (spec,) = book.part_deletes
    rows = defaultdict(dict)
    for row in sheets["Vehicle"]:
        scenario, step, detail = _case(row)
        rows[(scenario, detail)][step] = row
    deleting = set()
    for (scenario, detail), steps in rows.items():
        change = _change_step(sheets, scenario)
        for step, row in steps.items():
            marks = (row["Delete Loss Payee 1"], row["Delete Loss Payee 2"])
            if marks == ("", ""):
                continue
            assert step == change and spec.cycle[(scenario - 1) % len(spec.cycle)], row["Test Case No"]
            assert scenario not in deleting  # one deleted payee per test case
            deleting.add(scenario)
            later = [steps[s] for s in sorted(steps) if s > change]
            assert step - 1 in steps and later, "the vehicle existed before and stays after its payee is deleted"
            if marks == ("", "Yes"):
                assert row["Loss Payee 2 Type"] and all(r[h] == "" for r in later for h in LP2)
                assert all(r["Auto Loan/Lease"] == "Yes" and r["Loss Payee Type"] for r in later)
            else:
                assert marks == ("Yes", "") and row["Loss Payee Type"] and not row["Loss Payee 2 Type"]
                assert all(r["Auto Loan/Lease"] == "No" and all(r[h] == "" for h in LP1 + LP2) for r in later)
    chosen = {n for n in range(1, SCENARIOS + 1) if spec.cycle[(n - 1) % len(spec.cycle)]}
    assert 1 <= len(deleting) <= len(chosen) == 3


def test_non_owned_tab_is_filled_when_the_share_rule_turns_the_coverage_on(monkeypatch):
    """The model wrote Non-Owned No everywhere; the 8-of-10 rule says Yes, so the covered entry rows
    still get their values (the tab follows the final Policy flag, not the model's)."""
    def says_no(**kwargs):
        rows = _stub_model(**kwargs)
        for row in rows:
            for header in ("Non-Owned Vehicle Coverage?", "Hired Vehicle Coverage?"):
                if header in row:
                    row[header] = "No"
            if "# of Employees (If Any)" in row:
                row["# of Employees (If Any)"] = ""
        return rows

    monkeypatch.setattr(main.secrets, "randbelow", lambda _: 4242)
    monkeypatch.setattr(review, "_stub_model", says_no)
    generated = review._generate(monkeypatch, scenarios=4, drivers=1, vehicles=1)
    covered = 0
    for row in generated["Non Owned Vehicle"]:
        scenario, step, _ = _case(row)
        if step == 1 and _policy(generated, scenario, 1)["Non-Owned Vehicle Coverage?"] == "Yes":
            covered += 1
            assert row["Transaction"] == "Add" and row["# of Employees (If Any)"] not in ("", None, 0)
            assert row["Employees as Addl Insureds?"] in {"Yes", "No"}
        elif row["Transaction"] != "Edit":
            assert row["# of Employees (If Any)"] == row["Employees as Addl Insureds?"] == ""
    assert covered == 3                                    # test case 4 is the share's No
    for row in generated["Hired Vehicle Coverage"]:       # the model's No holds for Hired
        assert row["Transaction"] == row["Excess Hired (If Any)"] == ""
