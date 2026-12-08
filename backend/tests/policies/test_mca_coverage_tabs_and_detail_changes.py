"""MCA rules from the 2026-11-26 QA call (coverage tabs, NONOWN-PRTNR, loss payees, driver/vehicle changes).

Source: "Call with Praveen Kumar" recording and transcript, 2026-11-26.

* Vehicle Loss Payee 2 is filled (about half of the vehicles with a loan) - 0:33.
* Hired Vehicle Coverage / Non Owned Vehicle carry Loss Payee 1 and 2 when the Policy flag is Yes - 1:30-2:40.
* NONOWN-PRTNR is Yes only with Non-Owned Vehicle coverage and # of Partners >= 1; its sheet repeats
  the Non Owned Vehicle values, and is blank otherwise - 4:50-6:45.
* Drive Other Car # of Individuals is 1-99 - 3:33.
* Drivers/vehicles are added, edited and deleted on later transactions (Endorsement, Add From Cancel) - 0:33.

2026-12-03 call: the Policy Non-Owned flag and NONOWN-PRTNR come from per-test-case shares, the coverage tabs
also Edit / Delete on the first Endorsement, and a vehicle loss payee may be deleted there
(``test_mca_shares_and_coverage_changes``). These tests read the issued Policy flags instead of the stub's.
"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pytest

from app import main
from app.rulebook.configured import detail_change_plan, detail_change_target, load_rulebook
from tests.policies import test_mca_review_rules as review

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
LENDERS = {"Cambridge": "Cambridge Savings Bank", "Worcester": "Commerce Bank & Trust",
           "Springfield": "Berkshire Bank", "Lowell": "Enterprise Bank"}
NEXT_CITY = {"Cambridge": "Worcester", "Worcester": "Springfield", "Springfield": "Lowell", "Lowell": "Cambridge"}
LP1 = ("Loss Payee Transaction", "Loss Payee Type", "Loss Payee Name", "Loss Payee Address",
       "Loss Payee City", "Loss Payee State", "Loss Payee Zip")
LP2 = tuple(header.replace("Loss Payee", "Loss Payee 2") for header in LP1)
IDENTITY = ("Full Name", "Driver First Name", "Driver Last Name", "License Number", "Date of Birth (mmddyyyy)")


_BASE_STUB = review._stub_model


FLAGS = {"Hired Vehicle Coverage": "Hired Vehicle Coverage?", "Non Owned Vehicle": "Non-Owned Vehicle Coverage?"}


def _covered(scenario_index: int) -> bool:
    """Even test cases (0-based) buy Non-Owned, Hired and DOC; odd ones buy none."""
    return scenario_index % 2 == 0


def _stub_model(**kwargs):
    rows = _BASE_STUB(**kwargs)
    for index, row in enumerate(rows):
        flag = "Yes" if _covered(review.scenario_index(index)) else "No"
        for header, value in (("Non-Owned Vehicle Coverage?", flag), ("Hired Vehicle Coverage?", flag),
                              ("Drive Other Car Coverage?", flag), ("# of Employees (If Any)", "3"),
                              ("Employees as Addl Insureds?", "Yes"), ("Excess Hired (If Any)", "100000"),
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
        yield review._generate(patch, scenarios=12, drivers=1, vehicles=2)
    finally:
        patch.undo()


def _case(row) -> tuple[int, int, int]:
    parts = [int(part) for part in row["Test Case No"].split("-")[1:]]
    return parts[0], parts[1], parts[2] if len(parts) > 2 else 0


def _policy(sheets, scenario: int, step: int = 1) -> dict:
    return next(row for row in sheets["Policy"] if _case(row)[:2] == (scenario, step))


# --- Vehicle Loss Payee 2 -------------------------------------------------------------------------

def test_vehicle_loss_payee_2_on_some_loans_with_a_second_lender(sheets):
    loans = [row for row in sheets["Vehicle"] if row["Auto Loan/Lease"] == "Yes"]
    assert loans, "the stub gives every vehicle physical damage, so some vehicles have a loan"
    with_second = [row for row in loans if row["Loss Payee 2 Type"]]
    assert with_second and len(with_second) < len(loans)  # about half, never all or none
    for row in with_second:
        city = row["Loss Payee 2 City"]
        assert city == NEXT_CITY[row["Loss Payee City"]]
        assert row["Loss Payee 2 Name"] == LENDERS[city] != row["Loss Payee Name"]
        assert row["Loss Payee 2 State"] == "MA" and row["Loss Payee 2 Zip"] and row["Loss Payee 2 Address"]
        assert row["Loss Payee 2 Transaction"] == ("Add" if row["Loss Payee Transaction"] == "Add" else "")
    for row in sheets["Vehicle"]:
        if row["Auto Loan/Lease"] != "Yes" or not row["Loss Payee 2 Type"]:
            assert all(row[header] == "" for header in LP2)
    # Delete Loss Payee 1/2 are never the model's: only the 2026-12-03 payee delete marks one row of a test case.
    marked = [row for row in sheets["Vehicle"] if row["Delete Loss Payee 1"] or row["Delete Loss Payee 2"]]
    assert len({row["Test Case No"][:5] for row in marked}) == len(marked)
    assert all(row["Transactions"] == "Endorsement" and "Yes" in (row["Delete Loss Payee 1"], row["Delete Loss Payee 2"])
               for row in marked)


# --- Hired Vehicle Coverage / Non Owned Vehicle payees ----------------------------------------------

@pytest.mark.parametrize("sheet", ["Hired Vehicle Coverage", "Non Owned Vehicle"])
def test_coverage_tab_loss_payees_only_on_a_covered_entry_row(sheets, sheet):
    delete_headers = [header for header in sheets[sheet][0] if header.startswith("Delete")]
    second_payees = 0
    for row in sheets[sheet]:
        scenario, step, _ = _case(row)
        assert all(row[header] == "" for header in delete_headers)
        if step != 1 or _policy(sheets, scenario)[FLAGS[sheet]] != "Yes":
            assert all(row[header] == "" for header in LP1 + LP2), row["Test Case No"]
            continue
        city = _policy(sheets, scenario)["City"]
        assert row["Loss Payee Transaction"] == "Add"
        assert row["Loss Payee Type"] in {"Loss Payee", "Lessor - Leased Vehicle"}
        assert (row["Loss Payee City"], row["Loss Payee State"], row["Loss Payee Name"]) == (city, "MA", LENDERS[city])
        if row["Loss Payee 2 Type"]:
            second_payees += 1
            assert row["Loss Payee 2 Transaction"] == "Add"
            assert row["Loss Payee 2 Name"] == LENDERS[NEXT_CITY[city]]
        else:
            assert all(row[header] == "" for header in LP2)
    assert second_payees, "some covered test cases get a second payee"


# --- NONOWN-PRTNR ---------------------------------------------------------------------------------

def test_nonown_prtnr_flag_needs_non_owned_coverage_and_partners(sheets):
    deleted = {_case(row)[:2] for row in sheets["Non Owned Vehicle"] if row["Transaction"] == "Delete"}
    issued = {}
    for row in sheets["Policy"]:
        scenario, step, _ = _case(row)
        assert row["NONOWN-PRTNR"] in {"Yes", "No"}
        if row["Non-Owned Vehicle Coverage?"] != "Yes":
            assert row["NONOWN-PRTNR"] == "No"
        issued.setdefault(scenario, row["NONOWN-PRTNR"])
        gone = any(case == scenario and step >= change for case, change in deleted)
        # One answer per test case, until a Non-Owned Delete (2026-12-03) turns it off.
        assert row["NONOWN-PRTNR"] == ("No" if gone else issued[scenario]), row["Test Case No"]
    covered = {issued[n] for n in issued if _policy(sheets, n)["Non-Owned Vehicle Coverage?"] == "Yes"}
    assert covered == {"Yes", "No"}  # both NONOWN-PRTNR outcomes appear
    for row in sheets["Non Owned Vehicle"]:
        scenario, step, _ = _case(row)
        partnered = step == 1 and _policy(sheets, scenario)["NONOWN-PRTNR"] == "Yes"
        assert (row["# of Partners (If Any)"] in {1, 2, 3, 4, 5}) if partnered else row["# of Partners (If Any)"] == ""


def test_nonown_prtnr_sheet_repeats_non_owned_vehicle_or_stays_blank(sheets):
    owned = {row["Test Case No"]: row for row in sheets["Non Owned Vehicle"]}
    structural = {"Test Case No", "Transactions", "Transaction"}
    for row in sheets["NONOWN-PRTNR"]:
        scenario, step, _ = _case(row)
        source = owned[row["Test Case No"]]
        values = {header: value for header, value in row.items() if header not in structural}
        if _policy(sheets, scenario)["NONOWN-PRTNR"] == "Yes" and step == 1:
            assert values.pop("Auto Loan/Lease") == "Yes"
            assert values.pop("Delete Coverage") == ""
            assert values == {header: source[header] for header in values}
            assert values["# of Partners (If Any)"] >= 1 and values["Loss Payee Transaction"] == "Add"
        elif row["Transaction"] == "Edit":  # 2026-12-03: repeats the Non Owned Vehicle edit
            assert values.pop("Auto Loan/Lease") == values.pop("Delete Coverage") == ""
            assert values == {header: source[header] for header in values} and values["# of Employees (If Any)"]
        elif row["Transaction"] == "Delete":
            assert values.pop("Delete Coverage") == "Yes" and all(value == "" for value in values.values())
        else:
            assert all(value == "" for value in values.values()), row["Test Case No"]


# --- Drive Other Car --------------------------------------------------------------------------------

def test_doc_individuals_range_up_to_99(sheets):
    entries = [row for row in sheets["Drive Other Car"] if _case(row)[1] == 1 and _covered(_case(row)[0] - 1)]
    assert entries and all(1 <= int(row["# of Individuals"]) <= 99 for row in entries)
    assert all(row["# of Individuals"] == "" for row in sheets["Drive Other Car"] if row not in entries)


# --- Driver / vehicle Add, Edit, Delete on later transactions ----------------------------------------

def _rows_by_step(rows):
    grouped = defaultdict(dict)
    for row in rows:
        scenario, step, detail = _case(row)
        grouped[(scenario, step)][detail] = row
    return grouped


@pytest.mark.parametrize("sheet", ["Driver", "Vehicle"])
def test_detail_rows_follow_the_change_plan(sheets, sheet):
    book = load_rulebook(RULEBOOK)
    grouped = _rows_by_step(sheets[sheet])
    actions = {"add": "Add", "edit": "Edit", "delete": "Delete"}
    base = 1 if sheet == "Driver" else 2
    seen = set()
    for scenario in range(1, 13):
        path = tuple(row["Transactions"] for row in sheets["Policy"] if _case(row)[0] == scenario)
        kinds, extras, lasts = detail_change_plan(book.detail_changes, path, scenario, count=base)
        seen.update(kind for kind in kinds if kind)
        for step, (kind, extra, last) in enumerate(zip(kinds, extras, lasts), 1):
            details = grouped[(scenario, step)]
            # Issue From Quote has the requested count; a deleted requested record is gone after its Delete.
            wanted = [d for d in range(1, base + 1) if d < base or last] + ([base + 1] if extra else [])
            assert sorted(details) == wanted, (scenario, step)
            expected = {detail: ("Add" if step == 1 else "") for detail in details}
            if kind:
                expected[detail_change_target(kind, extra, base)] = actions[kind]
            assert {detail: row["Transaction"] for detail, row in details.items()} == expected, (scenario, step)
            policy = _policy(sheets, scenario, step)
            change = "Driver Change" if sheet == "Driver" else "Vehicle Change"
            assert policy[change] == ("Yes" if step == 1 or kind else "No"), (scenario, step)
    # A single driver is never deleted (the policy keeps one); it is edited instead.
    assert seen == ({"add", "edit", "delete"} if base > 1 else {"add", "edit"})


def test_deleted_and_edited_drivers_keep_their_identity(sheets):
    grouped = _rows_by_step(sheets["Driver"])
    for (scenario, step), details in grouped.items():
        if step == 1:
            continue
        for detail, row in details.items():
            before = grouped[(scenario, step - 1)].get(detail)
            if row["Transaction"] in {"Edit", "Delete", ""} and before is not None:
                assert {h: row[h] for h in IDENTITY} == {h: before[h] for h in IDENTITY}, row["Test Case No"]


def test_vehicle_edit_changes_physical_damage_and_add_brings_its_loss_payee(sheets):
    grouped = _rows_by_step(sheets["Vehicle"])
    edits = adds = 0
    for (scenario, step), details in grouped.items():
        for detail, row in details.items():
            if row["Transaction"] == "Edit":
                edits += 1
                before = grouped[(scenario, step - 1)][detail]
                assert row["VIN"] == before["VIN"]
                assert row["Collision"] != before["Collision"] and row["Collision"] in {"500", "1,000"}
                assert row["Comprehensive"] != before["Comprehensive"]
            if row["Transaction"] == "Add" and step > 1:
                adds += 1
                assert row["Loss Payee Transaction"] == ("Add" if row["Auto Loan/Lease"] == "Yes" else "")
    assert edits and adds
