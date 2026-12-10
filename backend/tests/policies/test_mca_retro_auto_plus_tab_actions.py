"""MCA rules from the 2026-11-30 QA call (cancellation mix, retroactive, Auto Plus, coverage-tab actions).

Source: "Call with Praveen Kumar" recording and transcript, 2026-11-30.

* Not every test case cancels: about 3-4 of 10, never more than half - 0:27-1:29.
* Endorsement paths: endorsements, then a retroactive endorsement - 1:32-1:56. Retro active
  ``Endorse`` / Retro Option ``1`` (on screen 0:30, and the Quincy retro rules in ``pap_quincy.py``).
  (2026-12-02 call: at most 3 of 10 are Retroactive, the others only endorse, and the Retroactive
  is back-dated to the transaction before its immediate predecessor - see
  ``test_mca_path_mix_questionnaire_company_info.py``.)
* Driver/vehicle counts match Test Case Details on Issue From Quote: the test cases whose first change
  was a Delete started with one record too many - 2:11-4:20.
* Auto Plus Endorsement is not mandatory: Yes or No per test case - 2:29, 8:14.
* With Auto Plus No, Rental ($30/30 days, $50/30 days) for Private Passenger and Truck, Towing (50, 100)
  for Private Passenger only; with Auto Plus Yes both are No Coverage - 5:15-8:14 (dropdowns at 5:35, 8:00).
* Coverage-tab Transaction is Add / Edit / Delete like the Driver and Vehicle sheets, blank when nothing
  happens; Add only when the Policy flag is Yes ("Yes but no data" at 8:45-9:22) - 9:27-17:06.
* Excess Hired fits the portal's 6-digit box: about 1,000-4,500, under 5,000 - 11:01-12:00.
* Drive Other Car Listed Drivers is not always two names; it never lists more than # of Individuals - 12:00-12:52.
"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pytest

from app import main
from app.rulebook.configured import load_rulebook
from app.rulebook.primitives import parse_date
from tests.policies import test_mca_review_rules as review

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
PATH_LENGTH = 5          # the shortest path
SCENARIOS, DRIVERS, VEHICLES = 10, 2, 2
ENDORSEMENTS = ("Issue From Quote", "New Business", "Endorsement", "Endorsement")
TABS = {"Drive Other Car": "Drive Other Car Coverage?", "Hired Vehicle Coverage": "Hired Vehicle Coverage?",
        "Non Owned Vehicle": "Non-Owned Vehicle Coverage?", "NONOWN-PRTNR": "NONOWN-PRTNR"}
NAMES = "; ".join(f"Person{n} Q Listed{n}" for n in range(10))

_BASE_STUB = review._stub_model


def _covered(scenario_index: int) -> bool:
    """Even test cases (0-based) buy Non-Owned, Hired and DOC; odd ones buy none."""
    return scenario_index % 2 == 0


def _stub_model(**kwargs):
    rows = _BASE_STUB(**kwargs)
    for index, row in enumerate(rows):
        flag = "Yes" if _covered(review.scenario_index(index)) else "No"
        for header, value in (("Non-Owned Vehicle Coverage?", flag), ("Hired Vehicle Coverage?", flag),
                              ("Drive Other Car Coverage?", flag), ("# of Employees (If Any)", "3"),
                              ("Employees as Addl Insureds?", "Yes"), ("Excess Hired (If Any)", "1000000"),
                              ("Listed Drivers", NAMES), ("Retro Endorsement Date(mmddyyyy)", "01012020"),
                              ("Collision", "500"), ("Comprehensive", "500")):
            if header in row:
                row[header] = value
    return rows


@pytest.fixture(scope="module")
def sheets():
    patch = pytest.MonkeyPatch()
    try:
        patch.setattr(main.secrets, "randbelow", lambda _: 4242)  # fixed dropdown seed: deterministic picks
        patch.setattr(review, "_stub_model", _stub_model)        # review._generate installs this stub
        yield review._generate(patch, scenarios=SCENARIOS, drivers=DRIVERS, vehicles=VEHICLES)
    finally:
        patch.undo()


def _case(row) -> tuple[int, int, int]:
    parts = [int(part) for part in row["Test Case No"].split("-")[1:]]
    return parts[0], parts[1], parts[2] if len(parts) > 2 else 0


def _paths(sheets) -> dict[int, tuple[str, ...]]:
    paths = defaultdict(list)
    for row in sheets["Policy"]:
        paths[_case(row)[0]].append(row["Transactions"])
    return {scenario: tuple(names) for scenario, names in paths.items()}


def _policy(sheets, scenario: int, step: int = 1) -> dict:
    return next(row for row in sheets["Policy"] if _case(row)[:2] == (scenario, step))


# --- Cancellation mix and retroactive ---------------------------------------------------------------

def test_at_most_half_of_the_test_cases_cancel(sheets):
    paths = _paths(sheets)
    cancelled = [scenario for scenario, path in paths.items() if "Cancellation" in path]
    assert 3 <= len(cancelled) <= SCENARIOS // 2, paths
    # The rest endorse, some ending (or continuing after) a Retroactive (2026-12-02 call).
    assert all(path[:4] == ENDORSEMENTS for scenario, path in paths.items() if scenario not in cancelled)
    assert all(len(path) >= PATH_LENGTH for path in paths.values())  # at least five transactions each


def test_retroactive_follows_two_endorsements_and_is_back_dated(sheets):
    """2026-12-02 call: back-dated to the Endorsement Date of the transaction before its predecessor."""
    retro_rows = [row for row in sheets["Policy"] if row["Transactions"] == "Retroactive"]
    assert retro_rows
    for row in retro_rows:
        scenario, step, _ = _case(row)
        assert [_policy(sheets, scenario, s)["Transactions"] for s in (step - 2, step - 1)] == ["Endorsement"] * 2
        assert (row["Retro active"], row["Retro Option"], row["Policy Change"]) == ("Endorse", "1", "Yes")
        last_endorsement = parse_date(_policy(sheets, scenario, step - 1)["Endorsement Date(mmddyyyy)"])
        retro = parse_date(row["Retro Endorsement Date(mmddyyyy)"])
        effective = parse_date(row["Effective Date(mmddyyyy)"])
        assert effective <= retro < last_endorsement
        assert row["Endorsement Date(mmddyyyy)"] == row["Retro Endorsement Date(mmddyyyy)"] == _policy(
            sheets, scenario, step - 2)["Endorsement Date(mmddyyyy)"]
    for row in sheets["Policy"]:
        if row["Transactions"] != "Retroactive":
            assert row["Retro active"] == row["Retro Option"] == row["Retro Endorsement Date(mmddyyyy)"] == ""


# --- Driver/vehicle counts ---------------------------------------------------------------------------

@pytest.mark.parametrize(("sheet", "count"), [("Driver", DRIVERS), ("Vehicle", VEHICLES)])
def test_issue_from_quote_has_exactly_the_requested_count(sheets, sheet, count):
    for scenario in range(1, SCENARIOS + 1):
        issued = [row for row in sheets[sheet] if _case(row)[:2] == (scenario, 1)]
        assert len(issued) == count, (sheet, scenario)
        assert all(row["Transaction"] == "Add" for row in issued)
    assert _policy(sheets, 1)["Test Case Details"] == f"{DRIVERS} Driver & {VEHICLES} Vehicle"


@pytest.mark.parametrize(("sheet", "count"), [("Driver", DRIVERS), ("Vehicle", VEHICLES)])
def test_a_delete_removes_one_of_the_issued_records(sheets, sheet, count):
    deletes = 0
    for scenario, path in _paths(sheets).items():
        rows = [row for row in sheets[sheet] if _case(row)[0] == scenario]
        per_step = [sum(1 for row in rows if _case(row)[1] == step) for step in range(1, len(path) + 1)]
        actions = [[row["Transaction"] for row in rows if _case(row)[1] == step] for step in range(1, len(path) + 1)]
        for step in range(1, len(path)):
            if "Delete" in actions[step]:
                deletes += 1
                if step + 1 < len(path):  # one record fewer next time, unless that transaction adds one
                    expected = per_step[step] - 1 + ("Add" in actions[step + 1])
                    if path[step + 1] == "Retroactive":
                        # v27 (2026-12-09 call): the Retroactive takes the date before the Delete,
                        # so it shows the records of that date, the deleted one included.
                        expected = per_step[step]
                    assert per_step[step + 1] == expected, (sheet, scenario, per_step)
        assert per_step[0] == count
    assert deletes, "the rotation gives some test cases a Delete"


# --- Auto Plus, Rental and Towing --------------------------------------------------------------------

def test_auto_plus_endorsement_is_yes_or_no_per_test_case(sheets):
    answers = defaultdict(set)
    for row in sheets["Policy"]:
        answers[_case(row)[0]].add(row["Auto Plus Endorsement"])
    assert all(len(values) == 1 for values in answers.values())
    assert set().union(*answers.values()) == {"Yes", "No"}


def test_rental_and_towing_follow_auto_plus_and_vehicle_type(sheets):
    seen = set()
    for row in sheets["Vehicle"]:
        auto_plus = _policy(sheets, _case(row)[0])["Auto Plus Endorsement"]
        kind = row["Type"]
        if row["FreeForm Type"]:
            continue  # FreeForm vehicles keep their own FreeForm Rental rules
        if auto_plus == "Yes" or kind == "Service/Utility Trailer":
            assert (row["Rental"], row["Towing"]) == ("No Coverage", "No Coverage"), row["Test Case No"]
            continue
        assert row["Rental"] in {"$30/30 days", "$50/30 days"}, row["Test Case No"]
        if kind == "Private Passenger":
            assert row["Towing"] in {"50", "100"}, row["Test Case No"]
        else:
            assert row["Towing"] == "No Coverage", row["Test Case No"]
        seen.add(kind)
    assert "Private Passenger" in seen, "Auto Plus No vehicles get Rental and Towing values"


# --- Coverage-tab actions ----------------------------------------------------------------------------

@pytest.mark.parametrize("sheet", sorted(TABS))
def test_coverage_tab_transaction_is_add_on_a_covered_entry_row_else_blank(sheets, sheet):
    """Add on a covered Issue From Quote row; later only the 2026-12-03 Edit / Delete on the
    first Endorsement (test_mca_shares_and_coverage_changes); never Yes/No or a model value."""
    adds = 0
    for row in sheets[sheet]:
        scenario, step, _ = _case(row)
        covered = _policy(sheets, scenario)[TABS[sheet]] == "Yes"
        first_endorsement = row["Transactions"] == "Endorsement" and not any(
            _case(other)[:2] == (scenario, earlier) and other["Transactions"] == "Endorsement"
            for other in sheets["Policy"] for earlier in range(1, step))
        if step == 1:
            assert row["Transaction"] == ("Add" if covered else ""), (sheet, row["Test Case No"])
        elif first_endorsement and covered:
            assert row["Transaction"] in {"", "Edit", "Delete"}, (sheet, row["Test Case No"])
        else:
            assert row["Transaction"] == "", (sheet, row["Test Case No"])
        adds += row["Transaction"] == "Add"
    assert adds, f"some test cases add the {sheet} coverage"


def test_company_information_is_added_on_issue_from_quote_only(sheets):
    for row in sheets["Company Information"]:
        assert row["Transaction"] == ("Add" if _case(row)[1] == 1 else "")


def test_coverage_tab_transaction_offers_the_driver_vehicle_actions():
    book = load_rulebook(RULEBOOK)
    fields = {(field.sheet, field.header): field for field in book.fields}
    for sheet in [*TABS, "Company Information"]:
        assert fields[(sheet, "Transaction")].allowed_values == ("Add", "Edit", "Delete")


# --- Excess Hired and Listed Drivers -----------------------------------------------------------------

def test_excess_hired_fits_the_six_digit_box_and_stays_under_5000(sheets):
    values = [row["Excess Hired (If Any)"] for row in sheets["Hired Vehicle Coverage"]
              if row["Excess Hired (If Any)"] != ""]
    assert values, "covered test cases fill Excess Hired"
    assert all(isinstance(value, int) and 1000 <= value < 5000 for value in values), values


def test_listed_drivers_vary_and_never_exceed_the_individuals(sheets):
    counts = []
    for row in sheets["Drive Other Car"]:
        if not row["Listed Drivers"]:
            continue
        names = row["Listed Drivers"].split("; ")
        assert len(names) == len(set(names))
        assert 2 <= len(names) <= min(10, int(row["# of Individuals"])), row["Test Case No"]
        counts.append(len(names))
    assert len(counts) >= 3 and len(set(counts)) > 1, counts
