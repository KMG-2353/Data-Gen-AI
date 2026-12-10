"""MCA rules from the 2026-12-09 QA call and the IRPM Worksheet requirement message.

Source: "Call with Praveen Kumar" recording and transcript, 2026-12-09 (14m 35s), and the IRPM Worksheet
requirement text the user pasted with it.

* Transactions must map to the test case's drivers and vehicles (0:47-2:52; confirmed with the user: all three
  mismatches occurred):
  - Policy / Summary `Test Case Details` states the drivers and vehicles each transaction has on the Driver and
    Vehicle sheets (an endorsement Add made a "3 Driver & 2 Vehicle" test case show 4 drivers and 3 vehicles).
  - A Retroactive is back-dated to the transaction before its predecessor, so its Driver/Vehicle rows are the
    records of that date (a Retroactive after a Delete showed one record fewer than it had on its date).
* IRPM Transaction (IRPM Adjustment and IRPM Screen since the v28 template) is `Add` on Issue From Quote, `Edit` when a value changed from the previous transaction and
  blank otherwise, never a transaction name (8:50-11:13; Add / Edit typed into C2:C3 at 9:15-9:45).
* Cancellation and Reinstatement change nothing: they repeat the previous transaction on every sheet, IRPM
  Worksheet and Underwriter Questionaire included (10:05-11:24; row 4 copied into rows 5-6 at 10:40).
* No percent sign on any IRPM value (8:50, 12:36; `-28` typed into D3 at 12:11); a debit keeps its plus sign
  (user's choice, the message's "-40 to +25").
* A credit or debit always has its justification and a justification always has one (12:45-13:50).
* `I judge this risk to be` / `Based on review of information contained in` use the requirement message text
  (user's choice).
* Vehicle Anti-Theft has no Category V option (28 / 32 / 36 %, 3:23-6:18; U15 highlighted at 5:10).
* Company Information: Declaration Print Option is always `DO NOT Print` (8:01); Send IPM and Send MRB are Yes on
  8 of 10 test cases, because No gives errors (8:17).
"""
from __future__ import annotations

import re
from collections import defaultdict

import pytest

from app import main
from tests.policies import test_mca_review_rules as review

CREDIT_JUDGMENT = "Above Underwriting standards, credit applied."
DEBIT_JUDGMENT = "Below standard risk characteristics, debit applied."
REVIEW_SOURCES = {"Underwriting File reference", "Inspection Report", "Producer or Insured Information", "Other"}
# v28 (2026-12-10 template): IRPM Transaction became IRPM Adjustment; IRPM Screen repeats it.
MARKS = ("IRPM Adjustment", "IRPM Screen")
CASE_COLUMNS = {"Test Case No", "Transactions", *MARKS}
_BASE_STUB = review._stub_model


def _stub_model(**kwargs):
    """The model writes the values QA flagged on the call."""
    rows = _BASE_STUB(**kwargs)
    for index, row in enumerate(rows):
        for header, value in (("Anti-Theft", "32% Category V + Category II"), ("IRPM Adjustment", "Endorsement"), ("IRPM Screen", "Issue From Quote"),
                              ("Declaration Print Option", "Print the Declaration and Forms"),
                              ("Send IPM", "No"), ("Send MRB", "No"),
                              ("Based on review of information contained in", "Underwriting File"),
                              ("Liability IRPM Adjustment", "-8%"), ("LC Safety Organization Credit", "3%")):
            if header in row:
                row[header] = value
        for header in ("Is any snowplowing/snow removal done for a fee?", "Any exposure to flammables, explosives, "
                       "or chemicals?", "Agent Remarks 1"):
            if header in row:  # answers drift per row, as the model's did on the Cancellation rows
                row[header] = ("Yes", "No", f"remark {index}")[index % 3] if header == "Agent Remarks 1" else (
                    "Yes" if index % 2 else "No")
    return rows


def _generate(drivers: int, vehicles: int, scenarios: int = 10):
    patch = pytest.MonkeyPatch()
    try:
        patch.setattr(main.secrets, "randbelow", lambda _: 4242)  # fixed dropdown seed: deterministic picks
        patch.setattr(review, "_stub_model", _stub_model)        # review._generate installs this stub
        return review._generate(patch, scenarios=scenarios, drivers=drivers, vehicles=vehicles)
    finally:
        patch.undo()


@pytest.fixture(scope="module")
def sheets():
    """Two drivers and two vehicles: Add, Edit and Delete all happen (one record cannot be deleted)."""
    return _generate(drivers=2, vehicles=2)


@pytest.fixture(scope="module")
def fleet():
    """Five vehicles: Fleet Vehicles? Yes, so IRPM debits occur."""
    return _generate(drivers=2, vehicles=5)


def _case(row) -> tuple[int, int, int]:
    parts = [int(part) for part in row["Test Case No"].split("-")[1:]]
    return parts[0], parts[1], parts[2] if len(parts) > 2 else 0


def _steps(rows) -> dict[tuple[int, int], dict[int, dict]]:
    """(test case, step) -> detail position -> row."""
    result: dict[tuple[int, int], dict[int, dict]] = defaultdict(dict)
    for row in rows:
        scenario, step, detail = _case(row)
        result[(scenario, step)][detail] = row
    return result


def _by_test_case(rows) -> dict[int, list[dict]]:
    result: dict[int, list[dict]] = defaultdict(list)
    for row in rows:
        result[_case(row)[0]].append(row)
    return result


# --- Transactions map to the test case's drivers and vehicles ----------------------------------------

@pytest.mark.parametrize("sheet", ["Policy", "Summary"])
def test_test_case_details_state_each_transactions_drivers_and_vehicles(sheets, fleet, sheet):
    changed = 0
    for workbook, requested in ((sheets, (2, 2)), (fleet, (2, 5))):
        drivers, vehicles = _steps(workbook["Driver"]), _steps(workbook["Vehicle"])
        for row in workbook[sheet]:
            scenario, step, _ = _case(row)
            counts = (len(drivers[(scenario, step)]), len(vehicles[(scenario, step)]))
            assert row["Test Case Details"] == f"{counts[0]} Driver & {counts[1]} Vehicle", (sheet, _case(row))
            if step == 1:
                assert counts == requested, _case(row)  # issuance has the requested count
            changed += counts != requested
    assert changed  # later transactions do differ (an Add, or the transactions after a Delete)


def test_a_retroactive_shows_the_records_of_the_transaction_it_is_dated_as(sheets, fleet):
    checked = 0
    for workbook in (sheets, fleet):
        transactions = {(_case(row)[0], _case(row)[1]): row["Transactions"] for row in workbook["Policy"]}
        for sheet, compare in (("Driver", ("License Number", "Date of Birth (mmddyyyy)", "Named Insured")),
                               ("Vehicle", ("VIN", "Collision", "Comprehensive", "Anti-Theft"))):
            steps = _steps(workbook[sheet])
            for (scenario, step), name in transactions.items():
                if name != "Retroactive":
                    continue
                dated_as = steps[(scenario, step - 2)]
                existing = {detail for detail, row in dated_as.items() if row["Transaction"] != "Delete"}
                assert set(steps[(scenario, step)]) == existing, (sheet, scenario, step)
                for detail, row in steps[(scenario, step)].items():
                    assert row["Transaction"] == "", (sheet, scenario, step, detail)
                    assert [row[h] for h in compare] == [dated_as[detail][h] for h in compare], (sheet, scenario)
                checked += 1
    assert checked >= 6


def test_a_retroactive_right_after_a_delete_keeps_the_deleted_record(sheets):
    transactions = {(_case(row)[0], _case(row)[1]): row["Transactions"] for row in sheets["Policy"]}
    vehicles = _steps(sheets["Vehicle"])
    seen = 0
    for (scenario, step), name in transactions.items():
        before = vehicles[(scenario, step - 1)] if step > 1 else {}
        if name == "Retroactive" and any(row["Transaction"] == "Delete" for row in before.values()):
            assert len(vehicles[(scenario, step)]) == len(before), scenario
            seen += 1
    assert seen


# --- IRPM Adjustment / IRPM Screen (the IRPM Transaction column until v28) --------------------------------------------------------------------------------

def test_irpm_transaction_is_add_then_edit_on_a_change_and_blank_otherwise(sheets, fleet):
    marks = defaultdict(int)
    for workbook in (sheets, fleet):
        for scenario, rows in _by_test_case(workbook["IRPM Worksheet"]).items():
            previous = None
            for row in rows:
                values = {h: v for h, v in row.items() if h not in CASE_COLUMNS}
                expected = "Add" if previous is None else "Edit" if values != previous else ""
                assert [row[mark] for mark in MARKS] == [expected, expected], _case(row)
                marks[(row["Transactions"], expected)] += 1
                previous = values
    assert marks[("Endorsement", "Edit")] and marks[("Cancellation", "")] and marks[("Reinstatement", "")]


# --- Cancellation and Reinstatement repeat the previous transaction ----------------------------------

@pytest.mark.parametrize("sheet", ["IRPM Worksheet", "Underwriter Questionaire"])
def test_cancellation_and_reinstatement_repeat_the_previous_transaction(sheets, fleet, sheet):
    seen = 0
    for workbook in (sheets, fleet):
        for rows in _by_test_case(workbook[sheet]).values():
            for previous, row in zip(rows, rows[1:]):
                if row["Transactions"] in ("Cancellation", "Reinstatement"):
                    assert {h: v for h, v in row.items() if h not in CASE_COLUMNS} == {
                        h: v for h, v in previous.items() if h not in CASE_COLUMNS}, _case(row)
                    seen += 1
    assert seen >= 4


def test_cancellation_irpm_values_are_filled_not_blank(fleet):
    rows = [row for row in fleet["IRPM Worksheet"] if row["Transactions"] == "Cancellation"]
    assert rows and all(row["Liability IRPM Adjustment"] != "" for row in rows)


# --- IRPM values and dropdowns -----------------------------------------------------------------------

def test_irpm_values_have_no_percent_sign(sheets, fleet):
    adjustment = re.compile(r"0|-[1-9]\d?|\+[1-9]\d?")
    share = re.compile(r"[1-9]|10")
    plus = 0
    for workbook in (sheets, fleet):
        for row in workbook["IRPM Worksheet"]:
            assert not any("%" in str(value) for value in row.values()), _case(row)
            for header, value in row.items():
                if header in MARKS:
                    continue  # Add / Edit markers, not amounts
                if header.endswith("Adjustment"):
                    assert adjustment.fullmatch(value), (_case(row), header, value)
                    plus += value.startswith("+")
                elif header.endswith(("Credit", "Debit")) and value != "":
                    assert share.fullmatch(value), (_case(row), header, value)
    assert plus  # fleet debits keep the plus sign


def test_a_credit_or_debit_always_has_its_justification_and_only_then(sheets, fleet):
    for workbook in (sheets, fleet):
        for row in workbook["IRPM Worksheet"]:
            for header in row:
                if header.endswith("Justification"):
                    stem = header[: -len("Justification")]
                    assert (row[header] != "") == (row[stem + "Credit"] != "" or row[stem + "Debit"] != ""), (
                        _case(row), header)


def test_irpm_dropdowns_use_the_requirement_text(sheets, fleet):
    judgments, sources = set(), set()
    for workbook in (sheets, fleet):
        for row in workbook["IRPM Worksheet"]:
            judgments.add(row["I judge this risk to be"])
            sources.add(row["Based on review of information contained in"])
    assert {CREDIT_JUDGMENT, DEBIT_JUDGMENT} <= judgments <= {CREDIT_JUDGMENT, DEBIT_JUDGMENT, ""}
    assert sources <= REVIEW_SOURCES and "Underwriting File reference" in sources


# --- Vehicle and Company Information -----------------------------------------------------------------

def test_anti_theft_has_no_category_v(sheets, fleet):
    values = {row["Anti-Theft"] for workbook in (sheets, fleet) for row in workbook["Vehicle"]}
    assert not any("Category V" in value for value in values) and len(values) > 3


def test_declaration_print_option_is_always_do_not_print(sheets):
    for row in sheets["Company Information"]:
        assert row["Declaration Print Option"] == ("DO NOT Print" if _case(row)[1] == 1 else ""), _case(row)


@pytest.mark.parametrize("header", ["Send IPM", "Send MRB"])
def test_send_ipm_and_send_mrb_are_yes_on_eight_of_ten_test_cases(sheets, header):
    issued = {_case(row)[0]: row[header] for row in sheets["Company Information"] if _case(row)[1] == 1}
    assert len(issued) == 10
    assert sorted(issued.values()).count("Yes") == 8 and set(issued.values()) == {"Yes", "No"}
    assert all(row[header] == "" for row in sheets["Company Information"] if _case(row)[1] > 1)


def test_review_source_is_held_for_the_test_case(sheets):
    """The underwriter's review source does not flip per transaction, so an unchanged worksheet stays unmarked."""
    sources = defaultdict(set)
    for row in sheets["IRPM Worksheet"]:
        sources[_case(row)[0]].add(row["Based on review of information contained in"])
    assert all(len(values) == 1 for values in sources.values()), sources


# --- v28 (2026-12-10 template): Explain columns for three fleet questions ------------------------------

FLEET_EXPLAINS = ("Is a formal safety program in operation?", "Is there a vehicle maintenance program in operation?",
                  "Does the applicant obtain MVR verifications?")


def test_a_fleet_question_is_explained_only_when_it_is_yes(sheets, fleet):
    """Call 2026-12-09 7:25: a Yes on these questions asks for an explanation in the portal."""
    explained = 0
    for workbook in (sheets, fleet):
        for row in workbook["Underwriter Questionaire"]:
            for question in FLEET_EXPLAINS:
                explain = row[question + "Explain"]
                assert (explain != "") == (row[question] == "Yes"), (_case(row), question)
                explained += explain != ""
    assert explained  # the fleet workbook answers some of them Yes
    assert all(row[q + "Explain"] == "" for row in sheets["Underwriter Questionaire"] for q in FLEET_EXPLAINS)
