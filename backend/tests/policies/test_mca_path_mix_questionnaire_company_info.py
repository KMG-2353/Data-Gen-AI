"""MCA rules from the 2026-12-02 QA calls (path mix, retroactive dates, vehicle limits,
Underwriter Questionaire, Company Information).

Sources: "Call with Praveen Kumar" recordings and transcripts, 2026-12-02 - the 17-minute
call (11:16) and the 4-minute follow-up (12:03).

* Of 10 test cases at least 3 cancel and at most 3 are Retroactive; the rest are
  endorsements - 0:15-1:34 (Q&A: Issue From Quote > New Business > three Endorsements).
* One retroactive test case has three endorsements before the Retroactive, one has an
  endorsement after it - 2:49-4:46.
* The Retroactive Endorsement Date is the Endorsement Date of the transaction before its
  immediate predecessor (on screen 2:05: TS-02-03's 01192027 copied to the TS-02-05
  retro row; 3:50: the sixth-step retro takes the fourth step's 02182027), and Retro
  Endorsement Date holds the same date - 1:34-2:43, 4:50-5:30.
* Optional BI, Uninsured and Underinsured start at 100/200 (single limits allowed) - 6:04-7:20
  (dropdown on screen 6:22).
* All vehicles of a test case carry the same Optional BI / Uninsured / Underinsured /
  Property Damage, because the portal updates every vehicle at once - 7:20-7:51 (on screen
  7:55: row 2's block copied to row 3; Property Damage confirmed in Q&A).
* Medical is 5,000 only - 7:51-8:12.
* Cost New is 50,000 or more, around 50,000 (RMV value cannot be reduced) - 4-min call 2:41-4:01.
* Underwriter Questionaire: ICC/PUC filings and hazardous materials are always No; with
  snowplowing for a fee No, Town/State/Municipalities, Residential and Other are blank; with
  Yes, Town/State is No and Residential/Other are Yes/No, No/Yes or Yes/Yes - 9:18-11:32
  (typed on screen 10:30-11:35).
* Every question is Yes/No only; an explanation is filled only when its question is Yes -
  11:32-12:52.
* Prior Coverage Yes fills Carrier, an 8-digit Policy Number and an mmddyyyy Expiration Date;
  otherwise they are blank - 12:52-13:56.
* The four fleet questions are answered (Yes/No) only when Fleet Vehicles? is Yes (5+
  vehicles), else blank - 14:20-16:45.
* Company Information: CAR ID Code "0 - Voluntary Retained" (portal dropdown, 4-min call 0:50),
  Send IPM No (Q&A), New Business Add Date on or after the Effective Date, Send MRB Yes/No,
  Declaration Print Option mostly "DO NOT Print" (dropdown on screen 1:20), Non-Renewal Flag
  No and Print Non-Renewal Notice No - 4-min call 0:45-2:12.
"""
from __future__ import annotations

from collections import Counter, defaultdict
import re

import pytest

from app import main
from app.rulebook.primitives import parse_date
from tests.policies import test_mca_review_rules as review

SCENARIOS, DRIVERS, VEHICLES = 10, 2, 2
IFQ, NB, END, RETRO = "Issue From Quote", "New Business", "Endorsement", "Retroactive"
ENDORSEMENT_ONLY = (IFQ, NB, END, END, END)
THREE_BEFORE_RETRO = (IFQ, NB, END, END, END, RETRO)
ENDORSEMENT_AFTER_RETRO = (IFQ, NB, END, END, RETRO, END)

OPTIONAL_BI = {"100/200", "100/300", "100/500", "200/200", "200/400", "250/500", "300/300", "300/600",
               "500/500", "500/1,000", "1,000/1,000", "100,000", "300,000", "500,000", "1,000,000"}
UNINSURED = {"100/200", "100/300", "100/500", "250/500", "300/500", "500/500", "500/1,000", "1,000/1,000"}
UNDERINSURED = {"100/200", "100/300", "100/500", "250/500", "500/500", "500/1,000"}

ICC, HAZMAT = "Are there any ICC or PUC filings required?", "Do operations involve transportation of hazardous materials?"
SNOW = "Is any snowplowing/snow removal done for a fee?"
TOWN, RESIDENTIAL, OTHER = "Town, State, Municipalities, Big box stores", "Residential ", "Other"
QUESTIONS = ("Does Insured have valid FEIN/FID#?", ICC, HAZMAT, SNOW,
             "Any exposure to flammables, explosives, or chemicals?",
             "Any policy or coverage declined, cancelled, or non-renewed during the prior 3 years?",
             "Does the insured provide delivery service?", "Are any deliveries subject to time constraints?",
             "Do employees use their personal autos to perform any delivery services?",
             "Are any vehicles used by family members, NOT employed in the business?", "Prior Coverage")
EXPLANATIONS = {
    "Question 2 Explain": "Any policy or coverage declined, cancelled, or non-renewed during the prior 3 years?",
    "Does the insured provide delivery service?Explain": "Does the insured provide delivery service?",
    "Are any deliveries subject to time constraints?Explain": "Are any deliveries subject to time constraints?",
    "Do employees use their personal autos to perform any delivery services?Explain":
        "Do employees use their personal autos to perform any delivery services?",
}
PRIOR = ("Carrier", "Policy Number", "Expiration Date", "Expiring Premium")
FLEET = ("Is a formal safety program in operation?", "Do over 50% of the employees use their autos in the business?",
         "Is there a vehicle maintenance program in operation?", "Does the applicant obtain MVR verifications?")
DECLARATION = ("DO NOT Print", "Print the Declaration and Forms", "Print Only the Declaration (No forms)")
COMPANY_FIELDS = ("CAR ID Code", "Send IPM", "New Business Add Date", "Send MRB", "Declaration Print Option",
                  "Non-Renewal Flag", "Non-Renew Reason", "Print Non-Renewal Notice")

_BASE_STUB = review._stub_model


def _stub_model(**kwargs):
    """The values QA saw in the 2026-11-30 output, plus explanation/question mismatches."""
    rows = _BASE_STUB(**kwargs)
    for index, row in enumerate(rows):
        values = {
            # Vehicle (17-min call 5:43, 4-min call 3:10)
            "Optional BI": "30/60", "Uninsured": "50/100", "Underinsured": "35/80", "Medical": "25,000",
            "Cost New": "39800", "Property Damage": "250,000" if index % 2 else "150,000",
            # Underwriter Questionaire (9:30-13:20)
            ICC: "Yes", HAZMAT: "Yes", SNOW: "Yes" if index % 2 else "No",
            TOWN: "Springfield and nearby Massachusetts municipalities", RESIDENTIAL: "65%",
            OTHER: "10% commercial landscaping",
            "Any exposure to flammables, explosives, or chemicals?": "Yes — small quantities of fuel",
            "Any policy or coverage declined, cancelled, or non-renewed during the prior 3 years?":
                "Yes" if index % 2 == 0 else "No",
            "Question 2 Explain": "The prior policy was cancelled for nonpayment." if index % 4 < 2 else "",
            "Does the insured provide delivery service?": "Yes",
            "Does the insured provide delivery service?Explain": "",
            "Are any deliveries subject to time constraints?": "No",
            "Are any deliveries subject to time constraints?Explain": "Deliveries are scheduled in advance.",
            "Prior Coverage": "Yes" if index % 2 == 0 else "No", "Carrier": "Bay State Mutual Insurance Company",
            "Policy Number": "BSA-PL-8402716", "Expiration Date": "01/21/2028", "Expiring Premium": "$4,860",
            **{question: "Yes" for question in FLEET},
            # Company Information (4-min call 0:35-1:50)
            "CAR ID Code": "MA-48127", "Send IPM": "Yes", "Send MRB": "Yes", "Declaration Print Option": "Print",
            "Non-Renewal Flag": "Yes", "Non-Renew Reason": "13 - CO REQ UNDERWRITING",
            "Print Non-Renewal Notice": "Yes", "New Business Add Date": "",
        }
        for header, value in values.items():
            if header in row:
                row[header] = value
    return rows


def _generate(scenarios: int, drivers: int, vehicles: int, seed: int = 4242):
    patch = pytest.MonkeyPatch()
    try:
        patch.setattr(main.secrets, "randbelow", lambda _: seed)  # fixed dropdown seed: deterministic picks
        patch.setattr(review, "_stub_model", _stub_model)        # review._generate installs this stub
        return review._generate(patch, scenarios=scenarios, drivers=drivers, vehicles=vehicles)
    finally:
        patch.undo()


@pytest.fixture(scope="module")
def sheets():
    return _generate(SCENARIOS, DRIVERS, VEHICLES)


@pytest.fixture(scope="module")
def fleet_sheets():
    return _generate(2, 1, 5)


def _case(row) -> tuple[int, int]:
    parts = [int(part) for part in row["Test Case No"].split("-")[1:3]]
    return parts[0], parts[1]


def _paths(sheets) -> dict[int, tuple[str, ...]]:
    paths = defaultdict(list)
    for row in sheets["Policy"]:
        paths[_case(row)[0]].append(row["Transactions"])
    return {scenario: tuple(names) for scenario, names in paths.items()}


def _policy_rows(sheets) -> dict[int, list[dict]]:
    rows = defaultdict(list)
    for row in sheets["Policy"]:
        rows[_case(row)[0]].append(row)
    return rows


def _by_scenario(rows) -> dict[int, list[dict]]:
    grouped = defaultdict(list)
    for row in rows:
        grouped[_case(row)[0]].append(row)
    return grouped


# --- Path mix (0:15-1:34, 2:49-4:46) -------------------------------------------------------------------

def test_ten_test_cases_cancel_at_least_three_and_retro_at_most_three(sheets):
    paths = _paths(sheets)
    cancelled = [path for path in paths.values() if "Cancellation" in path]
    retro = [path for path in paths.values() if RETRO in path]
    endorsed = [path for path in paths.values() if path == ENDORSEMENT_ONLY]
    assert len(paths) == SCENARIOS
    assert len(cancelled) >= 3 and len(retro) <= 3, paths
    assert len(cancelled) + len(retro) + len(endorsed) == SCENARIOS, paths
    assert len(endorsed) >= len(retro), paths     # more endorsements, fewer retroactives


def test_one_retro_case_has_three_endorsements_before_and_one_an_endorsement_after(sheets):
    paths = set(_paths(sheets).values())
    assert THREE_BEFORE_RETRO in paths and ENDORSEMENT_AFTER_RETRO in paths, paths


# --- Retroactive dates (1:34-2:43, 4:50-5:30) ------------------------------------------------------------

def test_retroactive_date_is_the_endorsement_date_before_its_immediate_predecessor(sheets):
    checked = 0
    for rows in _policy_rows(sheets).values():
        for step, row in enumerate(rows):
            if row["Transactions"] != RETRO:
                continue
            source = rows[step - 2]["Endorsement Date(mmddyyyy)"]
            assert row["Endorsement Date(mmddyyyy)"] == source, (row["Test Case No"], source)
            assert row["Retro Endorsement Date(mmddyyyy)"] == source, row["Test Case No"]
            assert parse_date(source) < parse_date(rows[step - 1]["Endorsement Date(mmddyyyy)"])
            checked += 1
    assert checked == 3


def test_transactions_other_than_retroactive_never_move_backwards(sheets):
    for rows in _policy_rows(sheets).values():
        effective = parse_date(rows[0]["Effective Date(mmddyyyy)"])
        dates = [parse_date(row["Endorsement Date(mmddyyyy)"]) for row in rows if row["Transactions"] != RETRO]
        assert dates == sorted(dates) and dates[0] == effective
        if rows[-1]["Transactions"] == END and rows[-2]["Transactions"] == RETRO:
            assert parse_date(rows[-1]["Endorsement Date(mmddyyyy)"]) > parse_date(rows[-3]["Endorsement Date(mmddyyyy)"])


# --- Vehicle limits (6:04-8:12; 4-min call 2:41-4:01) ----------------------------------------------------

@pytest.mark.parametrize(("header", "allowed"), [
    ("Optional BI", OPTIONAL_BI), ("Uninsured", UNINSURED), ("Underinsured", UNDERINSURED)])
def test_liability_limits_start_at_100_200(sheets, header, allowed):
    values = Counter(row[header] for row in sheets["Vehicle"])
    assert set(values) <= allowed, values


@pytest.mark.parametrize("header", ["Optional BI", "Uninsured", "Underinsured", "Property Damage"])
def test_every_vehicle_of_a_test_case_has_the_same_limit(sheets, header):
    for scenario, rows in _by_scenario(sheets["Vehicle"]).items():
        assert len({row[header] for row in rows}) == 1, (header, scenario, [row[header] for row in rows])
    assert len({rows[0][header] for rows in _by_scenario(sheets["Vehicle"]).values()}) > 1  # still varies by case


def test_property_damage_still_follows_optional_bi(sheets):
    for row in sheets["Vehicle"]:
        single = row["Optional BI"] in {"100,000", "300,000", "500,000", "1,000,000"}
        assert (row["Property Damage"] == "Included") == single, row["Test Case No"]


def test_medical_is_5000_on_every_vehicle(sheets):
    assert {row["Medical"] for row in sheets["Vehicle"]} == {"5,000"}


def test_cost_new_is_at_least_50000_and_around_it(sheets):
    for row in sheets["Vehicle"]:
        assert 50000 <= int(row["Cost New"]) <= 55000, row["Test Case No"]


# --- Underwriter Questionaire (9:18-16:45) ---------------------------------------------------------------

def test_icc_filings_and_hazardous_materials_are_always_no(sheets):
    for row in sheets["Underwriter Questionaire"]:
        assert (row[ICC], row[HAZMAT]) == ("No", "No"), row["Test Case No"]


def test_snowplowing_drives_town_residential_and_other(sheets):
    answers = Counter()
    for row in sheets["Underwriter Questionaire"]:
        answers[row[SNOW]] += 1
        if row[SNOW] == "No":
            assert (row[TOWN], row[RESIDENTIAL], row[OTHER]) == ("", "", ""), row["Test Case No"]
        else:
            assert row[SNOW] == "Yes" and row[TOWN] == "No", row["Test Case No"]
            assert (row[RESIDENTIAL], row[OTHER]) in {("Yes", "No"), ("No", "Yes"), ("Yes", "Yes")}, row["Test Case No"]
    assert answers["Yes"] and answers["No"], answers


def test_snowplowing_answer_holds_for_the_whole_test_case(sheets):
    for scenario, rows in _by_scenario(sheets["Underwriter Questionaire"]).items():
        assert len({(row[SNOW], row[RESIDENTIAL], row[OTHER]) for row in rows}) == 1, scenario


def test_every_question_is_yes_or_no(sheets):
    for row in sheets["Underwriter Questionaire"]:
        for question in QUESTIONS:
            assert row[question] in {"Yes", "No"}, (question, row[question])


def test_explanation_only_when_its_question_is_yes(sheets):
    for row in sheets["Underwriter Questionaire"]:
        for explanation, question in EXPLANATIONS.items():
            assert (row[question] == "Yes") == (row[explanation] != ""), (row["Test Case No"], explanation)


def test_prior_coverage_details_only_with_prior_coverage(sheets):
    # 2026-12-08 call: Prior Coverage is No on every test case, so the prior details are always blank
    # (the Yes branch - 8-digit Policy Number, mmddyyyy Expiration Date - stays in the rulebook, unused).
    answers = Counter()
    for row in sheets["Underwriter Questionaire"]:
        answers[row["Prior Coverage"]] += 1
        assert all(row[header] == "" for header in PRIOR), row["Test Case No"]
    assert set(answers) == {"No"}, answers


def test_prior_coverage_holds_for_the_whole_test_case(sheets):
    for scenario, rows in _by_scenario(sheets["Underwriter Questionaire"]).items():
        assert len({tuple(row[h] for h in ("Prior Coverage", *PRIOR)) for row in rows}) == 1, scenario


def test_fleet_questions_blank_under_five_vehicles(sheets):
    assert {row["Fleet Vehicles?"] for row in sheets["Policy"]} == {"No"}
    for row in sheets["Underwriter Questionaire"]:
        assert all(row[question] == "" for question in FLEET), row["Test Case No"]


def test_fleet_questions_answered_with_five_vehicles(fleet_sheets):
    assert {row["Fleet Vehicles?"] for row in fleet_sheets["Policy"]} == {"Yes"}
    for row in fleet_sheets["Underwriter Questionaire"]:
        assert all(row[question] in {"Yes", "No"} for question in FLEET), row["Test Case No"]


# --- Company Information (4-min call 0:45-2:12) ----------------------------------------------------------

def test_company_information_entry_row_values(sheets):
    effective = {_case(row)[0]: row["Effective Date(mmddyyyy)"] for row in sheets["Policy"] if _case(row)[1] == 1}
    entries = [row for row in sheets["Company Information"] if row["Transactions"] == IFQ]
    assert len(entries) == SCENARIOS
    for row in entries:
        assert row["CAR ID Code"] == "0 - Voluntary Retained"
        assert (row["Non-Renewal Flag"], row["Print Non-Renewal Notice"]) == ("No", "No")
        assert row["Send IPM"] in {"Yes", "No"}  # v27 (2026-12-09 call): Yes on 8 of 10 test cases
        assert row["Non-Renew Reason"] == "" and row["Send MRB"] in {"Yes", "No"}
        assert row["New Business Add Date"] == effective[_case(row)[0]]


def test_company_information_blank_after_issuance(sheets):
    for row in sheets["Company Information"]:
        if row["Transactions"] != IFQ:
            assert all(row[header] == "" for header in COMPANY_FIELDS), row["Test Case No"]


def test_declaration_print_option_is_mostly_do_not_print(sheets):
    picks = Counter(row["Declaration Print Option"] for row in sheets["Company Information"]
                    if row["Transactions"] == IFQ)
    assert set(picks) <= set(DECLARATION), picks
    assert picks["DO NOT Print"] >= 7, picks
