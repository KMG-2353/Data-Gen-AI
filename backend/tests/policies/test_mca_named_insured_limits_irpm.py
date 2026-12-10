"""MCA rules from the 2026-12-08 QA call (Named Insured, vehicle limits, Prior Coverage, IRPM Worksheet).

Source: "Call with Praveen Kumar" recording and transcript, 2026-12-08 (21m 51s).

* Driver Named Insured is Primary / Secondary / None (the portal's three buttons on screen at 10:28; typed in
  column M at 6:10-6:28), not a company name: one driver is Primary, every other driver Secondary or None -
  1:00-3:36. It is set once and an endorsement (driver Add or Edit) never changes it - 6:32-6:55.
* Vehicle Anti-Theft is never `25% Category V` (cell U16 selected at 7:20-7:45: "this value is not there
  anymore").
* Uninsured is at most Optional BI and Underinsured at most Uninsured (columns W, Y, Z highlighted at
  8:05-8:30; "if you put greater than, we will get an error") - 7:50-9:30.
* Collision is never 200, 250 or 300 (No Coverage or 500-5,000; portal dropdown at 11:25) - 9:34-11:37.
* Auto Plus Endorsement Yes leaves Rental and Towing at No Coverage - 11:48-13:16 (a v20/v22 rule; QA had typed
  `$50/30 days` / `50` into the shared copy to show the portal error).
* Prior Coverage is No; Carrier, Policy Number, Expiration Date and Expiring Premium are blank - 14:06-14:40.
* IRPM Worksheet (Azure story 1000 on screen at 16:10 and 17:40; portal at 20:30 and 21:00): the adjustment is
  -40..+25 with Fleet Vehicles? Yes (5+ vehicles) and -40..0 without; a credit fills Safety Organization,
  Management, Equipment, Employees with up to 10 each, a debit fills 5 / 5 / 10 / 5; a category has a credit or a
  debit, never both; 0 leaves the worksheet empty; justifications are the portal's auto-filled texts.

IRPM reference: irpm-credit-debit-allocation.docx (CMBP262U waterfall), given 2026-12-08 after the call:
* Caps and order (section 1-2): credit 10 / 10 / 10 / 10, debit 5 / 5 / 10 / 5 over Protection, Property
  Management, Equipment, Employee; justifications Above/Below Average Protection, Property Management, Equipment,
  Condition (section 1); a debit adjustment is written with its sign, `+5%` (section 4 tables).
* Decided with the user: a transaction never mixes a credit with a debit (TEXT12 would depend on which adjustment
  is entered last), and a debit's risk judgment is the portal dropdown text, not the doc's TEXT12 wording.
"""
from __future__ import annotations

from collections import defaultdict

import pytest

from app import main
from tests.policies import test_mca_review_rules as review

FACTORS = ("Safety Organization", "Management", "Equipment", "Employees")
CREDIT_SPLIT, DEBIT_SPLIT = (10, 10, 10, 10), (5, 5, 10, 5)
CREDIT_NOTES = ("Above Average Protection", "Above Average Property Management", "Above Average Equipment",
                "Above Average Condition")
DEBIT_NOTES = ("Below Average Protection", "Below Average Property Management", "Below Average Equipment",
               "Below Average Condition")
# v27 (2026-12-09): the IRPM requirement message's dropdown texts (user's choice).
CREDIT_JUDGMENT = "Above Underwriting standards, credit applied."
DEBIT_JUDGMENT = "Below standard risk characteristics, debit applied."
SECTIONS = (("LC", "Liability IRPM Adjustment"), ("PD", "Physical Damage IRPM Adjustment"))
PRIOR = ("Carrier", "Policy Number", "Expiration Date", "Expiring Premium")
_BASE_STUB = review._stub_model


def _stub_model(**kwargs):
    """The model writes every value QA flagged on the call."""
    rows = _BASE_STUB(**kwargs)
    for row in rows:
        for header, value in (("Named Insured", "SAMPLE INSURED LLC"), ("Anti-Theft", "25% Category V"),
                              ("Collision", "250"), ("Optional BI", "200/400"), ("Uninsured", "300/500"),
                              ("Underinsured", "500/1,000"), ("Rental", "$50/30 days"), ("Towing", "50"),
                              ("Prior Coverage", "Yes"), ("Carrier", "Arbella"), ("Policy Number", "12345678"),
                              ("Expiration Date", "12122027"), ("Expiring Premium", "$6,925"),
                              ("Liability IRPM Adjustment", "-8%"), ("LC Safety Organization Credit", "3%"),
                              ("LC Management Debit", "4%"), ("LC Safety Organization Justification",
                                                               "Formal safety program in place")):
            if header in row:
                row[header] = value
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
    """Three drivers so Named Insured has Secondary/None rows; two vehicles, so no fleet."""
    return _generate(drivers=3, vehicles=2)


@pytest.fixture(scope="module")
def fleet():
    """Five vehicles: Fleet Vehicles? Yes, so IRPM debits are allowed."""
    return _generate(drivers=1, vehicles=5)


def _case(row) -> tuple[int, int, int]:
    parts = [int(part) for part in row["Test Case No"].split("-")[1:]]
    return parts[0], parts[1], parts[2] if len(parts) > 2 else 0


def _limit(value: str) -> tuple[float, float]:
    """A split limit is per person / per accident in thousands; a single limit covers both."""
    if "/" in value:
        person, accident = value.split("/")
        return float(person.replace(",", "")) * 1000, float(accident.replace(",", "")) * 1000
    amount = float(value.replace(",", ""))
    return amount, amount


def _at_most(value: str, bound: str) -> bool:
    return all(mine <= theirs for mine, theirs in zip(_limit(value), _limit(bound)))


def _percent(value) -> int:
    return int(str(value).rstrip("%")) if value not in ("", None) else 0


# --- Driver Named Insured ----------------------------------------------------------------------------

def test_named_insured_is_one_primary_and_the_rest_secondary_or_none(sheets):
    by_transaction = defaultdict(list)
    for row in sheets["Driver"]:
        scenario, step, detail = _case(row)
        by_transaction[(scenario, step)].append((detail, row["Named Insured"]))
    assert by_transaction
    for key, drivers in by_transaction.items():
        values = dict(drivers)
        assert values[1] == "Primary", key
        assert [detail for detail, value in drivers if value == "Primary"] == [1], key
        assert {value for detail, value in drivers if detail != 1} <= {"Secondary", "None"}, key
    others = {value for drivers in by_transaction.values() for detail, value in drivers if detail != 1}
    assert others == {"Secondary", "None"}


def test_named_insured_never_changes_on_a_later_transaction(sheets):
    by_driver = defaultdict(set)
    actions = set()
    for row in sheets["Driver"]:
        scenario, _, detail = _case(row)
        by_driver[(scenario, detail)].add(row["Named Insured"])
        actions.add(row["Transaction"])
    assert {"Add", "Edit"} <= actions  # endorsements add and edit drivers in this workbook
    assert all(len(values) == 1 for values in by_driver.values()), by_driver


# --- Vehicle coverages -------------------------------------------------------------------------------

def test_anti_theft_never_25_percent_category_v(sheets, fleet):
    values = {row["Anti-Theft"] for workbook in (sheets, fleet) for row in workbook["Vehicle"]}
    assert "25% Category V" not in values and len(values) > 3


def test_uninsured_at_most_optional_bi_and_underinsured_at_most_uninsured(sheets, fleet):
    rows = [row for workbook in (sheets, fleet) for row in workbook["Vehicle"]]
    for row in rows:
        assert _at_most(row["Uninsured"], row["Optional BI"]), (_case(row), row["Optional BI"], row["Uninsured"])
        assert _at_most(row["Underinsured"], row["Uninsured"]), (_case(row), row["Uninsured"], row["Underinsured"])
    assert len({row["Optional BI"] for row in rows}) > 3


def test_collision_never_200_250_or_300(sheets, fleet):
    values = {row["Collision"] for workbook in (sheets, fleet) for row in workbook["Vehicle"]}
    assert not values & {"200", "250", "300"}
    assert values <= {"No Coverage", "500", "1,000", "2,000", "3,000", "4,000", "5,000"} and len(values) > 3


def test_auto_plus_yes_leaves_rental_and_towing_at_no_coverage(sheets):
    auto_plus = {_case(row)[0] for row in sheets["Policy"] if row["Auto Plus Endorsement"] == "Yes"}
    assert auto_plus
    for row in sheets["Vehicle"]:
        if _case(row)[0] in auto_plus:
            assert (row["Rental"], row["Towing"]) == ("No Coverage", "No Coverage"), _case(row)


# --- Underwriter Questionaire ------------------------------------------------------------------------

def test_prior_coverage_is_no_and_prior_carrier_fields_blank(sheets):
    for row in sheets["Underwriter Questionaire"]:
        assert row["Prior Coverage"] == "No", _case(row)
        assert all(row[header] == "" for header in PRIOR), _case(row)


# --- IRPM Worksheet ----------------------------------------------------------------------------------

def _expected_split(total: int) -> tuple[tuple[int, ...], tuple[int, ...]]:
    """Credits (negative total) or debits (positive total), filled in category order up to each cap."""
    remaining, parts = abs(total), []
    for cap in (CREDIT_SPLIT if total < 0 else DEBIT_SPLIT):
        parts.append(min(cap, remaining))
        remaining -= parts[-1]
    zero = (0,) * len(FACTORS)
    return (tuple(parts), zero) if total < 0 else (zero, tuple(parts) if total > 0 else zero)


def _check_worksheet(rows, low: int, high: int) -> list[int]:
    totals = []
    for row in rows:  # v27 (2026-12-09 call): a Cancellation repeats the previous transaction's values
        credited = debited = False
        for section, header in SECTIONS:
            total = _percent(row[header])
            assert row[header] == (f"+{total}" if total > 0 else f"{total}"), (_case(row), header, row[header])
            assert low <= total <= high, (_case(row), header, row[header])
            totals.append(total)
            credits, debits = _expected_split(total)
            for index, factor in enumerate(FACTORS):
                credit, debit = row[f"{section} {factor} Credit"], row[f"{section} {factor} Debit"]
                note = row[f"{section} {factor} Justification"]
                assert credit == (f"{credits[index]}" if credits[index] else ""), (_case(row), section, factor)
                assert debit == (f"{debits[index]}" if debits[index] else ""), (_case(row), section, factor)
                assert note == (CREDIT_NOTES[index] if credits[index] else
                                DEBIT_NOTES[index] if debits[index] else ""), (_case(row), section, factor)
            credited |= any(credits)
            debited |= any(debits)
        assert not (credited and debited), _case(row)  # never a credit and a debit on one transaction
        judgment = CREDIT_JUDGMENT if credited else DEBIT_JUDGMENT if debited else ""
        assert row["I judge this risk to be"] == judgment, _case(row)
    return totals


def test_irpm_without_fleet_is_minus_40_to_0_credits_split_ten_per_category(sheets):
    assert {row["Fleet Vehicles?"] for row in sheets["Policy"]} == {"No"}
    totals = _check_worksheet(sheets["IRPM Worksheet"], -40, 0)
    assert min(totals) <= -21  # Equipment (and Employees past -30) are reached
    assert any(row["Transactions"] == "Cancellation" for row in sheets["IRPM Worksheet"])


def test_irpm_with_fleet_is_minus_40_to_plus_25_and_debits_split_5_5_10_5(fleet):
    assert {row["Fleet Vehicles?"] for row in fleet["Policy"]} == {"Yes"}
    totals = _check_worksheet(fleet["IRPM Worksheet"], -40, 25)
    assert max(totals) >= 11 and min(totals) < 0  # debits reach Equipment; credits still occur
    assert any(row["Liability IRPM Adjustment"].startswith("+") for row in fleet["IRPM Worksheet"])
