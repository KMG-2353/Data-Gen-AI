"""MCA rules from the 2026-11-20 reference pack (rulebook v20).

Sources:
* "User Story 1875, 1987 - Client call notes 20261103" (DOC deductibles, Freeform/Auto Plus rental).
* "MCA Vehicle Information Screen Panel 704 - Business Logic" (704, 704FREEFRM, 704DOC, 704HIRED, 704NONOWN).
* "MCA Modernization Business Logic Checklist" (704 type rules, 707 IRPM worksheet, 706 IRPM range).
* "Vehicle Screen.xlsx" (Vehicle Screen Error / Dropdown Values / Vehicle Information sheets).

Each test drives the full template through /api/generate with a stub model that
returns the reported wrong values, and checks the deterministic output.
"""
from __future__ import annotations

from io import BytesIO
import re

from fastapi.testclient import TestClient
from openpyxl import Workbook
import pytest

from app import main
from app.rulebook.configured import active_rulebook
from tests.policies.test_mca_review_rules import TEMPLATE, _stub_model

PP, TRUCK, TRAILER = "Private Passenger", "Truck", "Service/Utility Trailer"
EXTRA_HEAVY = "Extra Heavy (Over 45,000 lbs.)"
SINGLE_LIMITS = {"100,000", "300,000", "500,000", "1,000,000"}
# v27 (2026-12-09 IRPM requirement message): the dropdown texts as the message words them.
CREDIT = "Above Underwriting standards, credit applied."
REVIEW_SOURCES = {"Inspection Report", "Producer or Insured Information", "Underwriting File reference", "Other"}
FACTORS = ("Safety Organization", "Management", "Equipment", "Employees")
LONG_TEXT = "Written safety procedures and documented driver orientation are in place."


def _model(**kwargs):
    """The review stub plus the defects this reference pack describes."""
    rows = _stub_model(**kwargs)
    for row in rows:
        defects = {
            # US 1875: comp/coll "apply to all vehicles" wrote $2,000 into DOC.
            "Collision": "2,000", "Comprehensive": "2,000", "# of Individuals": "",
            "Plate Type": "PAR",
            "Excess Hired (If Any)": "$1,000,000", "# of Employees (If Any)": "1,200",
            "# of Partners (If Any)": "2 partners", "Employees as Addl Insureds?": "Y",
            # 707 IRPM worksheet: out-of-range factor, a non-fleet debit, free-text dropdowns.
            "Liability IRPM Adjustment": "5%", "Physical Damage IRPM Adjustment": "5%",
            "LC Safety Organization Credit": "15%", "LC Management Credit": "5%",
            "LC Equipment Debit": "5%", "LC Employees Credit": "", "LC Employees Debit": "",
            "PD Safety Organization Credit": "10%", "PD Management Debit": "10%",
            "PD Equipment Credit": "", "PD Employees Credit": "",
            "Based on review of information contained in": "Application, vehicle schedule, driver records",
            "I judge this risk to be": "Better than average",
        }
        for header in row:
            if header in defects:
                row[header] = defects[header]
            elif header.endswith("Justification"):
                row[header] = LONG_TEXT
            elif re.fullmatch(r"(LC|PD) \w+( \w+)? (Credit|Debit)", header) and header not in defects:
                row[header] = ""
    return rows


OVERRIDES = [
    # Scenario 1: every coverage tab on; a heavy truck, a FreeForm trailer, a bare private passenger.
    {"scenario": 1, "field": "policy.drive_other_car_coverage", "value": "Yes"},
    {"scenario": 1, "field": "policy.hired_vehicle_coverage", "value": "Yes"},
    {"scenario": 1, "field": "policy.non_owned_vehicle_coverage", "value": "Yes"},
    {"scenario": 1, "field": "vehicle.type", "value": TRUCK, "details": [1]},
    {"scenario": 1, "field": "vehicle.size", "value": EXTRA_HEAVY, "details": [1]},
    {"scenario": 1, "field": "vehicle.type", "value": TRAILER, "details": [2]},
    {"scenario": 1, "field": "vehicle.freeform_type",
     "value": "Mobile Home – Trailer Equipped as Living Quarters", "details": [2]},
    {"scenario": 1, "field": "vehicle.type", "value": PP, "details": [3]},
    {"scenario": 1, "field": "vehicle.optional_bl", "value": "No Coverage", "details": [3]},
    {"scenario": 1, "field": "vehicle.collision", "value": "No Coverage", "details": [3]},
    {"scenario": 1, "field": "vehicle.freeform_type", "value": "", "details": [1, 3]},
    # Scenario 2: no DOC, no Auto Plus; a private passenger, a light truck, a FreeForm with Auto Plus.
    {"scenario": 2, "field": "policy.drive_other_car_coverage", "value": "No"},
    {"scenario": 2, "field": "policy.auto_plus_endorsement", "value": "No"},
    {"scenario": 2, "field": "vehicle.type", "value": PP, "details": [1, 3]},
    {"scenario": 2, "field": "vehicle.type", "value": TRUCK, "details": [2]},
    {"scenario": 2, "field": "vehicle.size", "value": "Light (0-10,000 lbs.)", "details": [2]},
    {"scenario": 2, "field": "vehicle.freeform_type", "value": "", "details": [1, 2]},
    {"scenario": 2, "field": "vehicle.freeform_type", "value": "Funeral Directors – Limousines", "details": [3]},
    {"scenario": 2, "field": "vehicle.freeform_auto_plus", "value": "Yes", "details": [3]},
    {"scenario": 2, "field": "vehicle.collision", "value": "500", "details": [1]},
]


def _generate(monkeypatch, overrides=OVERRIDES, scenarios=6, vehicles=3):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in TEMPLATE.items():
        workbook.create_sheet(sheet).append(headers)
    stream = BytesIO()
    workbook.save(stream)
    monkeypatch.setattr(main, "generate_test_data", _model)
    monkeypatch.setattr(main.secrets, "randbelow", lambda _limit: 4242)      # fixed dropdown seed
    monkeypatch.delenv("LOCAL_AUTO_DATA_DIR", raising=False)
    client = TestClient(main.app)
    upload = client.post("/api/upload", data={"lob_selection": "Commercial Auto Package"}, files={"file": (
        "MCA_Policy_Transaction_Lifecycle.xlsx", stream.getvalue(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert upload.status_code == 200, upload.text
    session_id = upload.json()["session_id"]
    try:
        response = client.post("/api/generate", json={
            "session_id": session_id, "row_count": scenarios, "driver_count": 1, "vehicle_count": vehicles,
            "lob_selection": ["Commercial Auto Package"], "scenario_overrides": list(overrides),
        })
        assert response.status_code == 200, response.text
        assert all(item["status"] == "pass" for item in response.json()["scenario_overrides"]["results"])
        return {name: sheet["data"] for name, sheet in main.sessions[session_id]["generated_data_by_sheet"].items()}
    finally:
        main.sessions.pop(session_id, None)


@pytest.fixture(scope="module")
def sheets():
    monkeypatch = pytest.MonkeyPatch()
    try:
        yield _generate(monkeypatch)
    finally:
        monkeypatch.undo()


def _case(row):
    return row.get("Test Case No") or ""


def _scenario(row):
    return int(_case(row).split("-")[1])


def _vehicle(sheets, scenario, detail):
    return [row for row in sheets["Vehicle"] if _scenario(row) == scenario and _case(row).endswith(f"-{detail:02d}")]


def _auto_plus(sheets):
    return {_case(row): row["Auto Plus Endorsement"] for row in sheets["Policy"]}


def _policy_of(row, policies):
    return policies[_case(row)[:8]]


# --- Vehicle screen (704) coverages ----------------------------------------------------------------

def test_property_damage_offers_350000_and_is_included_only_with_a_single_limit(sheets):
    """704 PD list from July 2025: Included; 30,000 ... 350,000 ... 1,000,000. Error sheet row 74."""
    field = next(f for f in active_rulebook("MCA").fields if f.id == "vehicle.properti_damage")
    assert field.allowed_values[9:12] == ("300,000", "350,000", "400,000")
    for row in sheets["Vehicle"]:
        assert (row["Property Damage"] == "Included") == (row["Optional BI"] in SINGLE_LIMITS), _case(row)


def test_uninsured_is_never_no_coverage_and_is_compulsory_without_optional_bi(sheets):
    """Vehicle Information J34/J36: UM = No Coverage is rejected; without Optional BI it cannot exceed 25/50."""
    assert all(row["Uninsured"] != "No Coverage" for row in sheets["Vehicle"])
    bare = _vehicle(sheets, 1, 3)
    assert bare and all(row["Optional BI"] == "No Coverage" and row["Uninsured"] == "25/50" for row in bare)


def test_pip_is_the_8000_dropdown_and_required_for_private_passenger_or_collision(sheets):
    """Dropdown Values: PIP No Coverage / 8,000. Errors: PP requires PIP; No Coverage invalid with Collision."""
    for row in sheets["Vehicle"]:
        assert row["PIP Limit"] in {"No Coverage", "8,000"}, _case(row)
        if row["Type"] == PP or row["Collision"] != "No Coverage":
            assert row["PIP Limit"] == "8,000", _case(row)


def test_truck_medical_payments_is_the_policy_level_5000(sheets):
    """Vehicle Information J39: a Truck's Medical above 5,000 is rejected (policy-level $5,000)."""
    trucks = [row for row in sheets["Vehicle"] if row["Type"] == TRUCK]
    assert trucks and {row["Medical"] for row in trucks} == {"5,000"}


def test_extra_heavy_size_sets_use_to_extra_heavy(sheets):
    """704 Use: Extra Heavy Size replaces the normal values and sets Use to Extra Heavy."""
    heavy = _vehicle(sheets, 1, 1)
    assert heavy and {(row["Size"], row["Use"]) for row in heavy} == {(EXTRA_HEAVY, "Extra Heavy")}
    for row in sheets["Vehicle"]:
        if row["Type"] == TRUCK and row["Size"] != EXTRA_HEAVY:
            assert row["Use"] in {"Service", "Retail", "Commercial"}, _case(row)


def test_truck_towing_is_no_coverage(sheets):
    """704 / checklist: Towing is hidden for Truck after the 704 update runs."""
    trucks = [row for row in sheets["Vehicle"] if row["Type"] == TRUCK]
    assert trucks and {row["Towing"] for row in trucks} == {"No Coverage"}


def test_auto_plus_includes_rental_and_light_vehicle_towing(sheets):
    """US 1987 + errors: Auto Plus includes $75/day rental; towing included under 12,000 lbs."""
    policies = _auto_plus(sheets)
    with_plus = [row for row in sheets["Vehicle"] if _policy_of(row, policies) == "Yes"]
    assert with_plus and {row["Rental"] for row in with_plus} == {"No Coverage"}
    assert {row["Towing"] for row in with_plus if row["Type"] == PP} <= {"No Coverage"}
    without = [row for row in sheets["Vehicle"] if _policy_of(row, policies) == "No"]
    assert {row["Type"] for row in without} >= {PP, TRUCK}
    rentals = {row["Rental"] for row in without if row["Type"] != TRAILER}
    towing = {row["Towing"] for row in without if row["Type"] == PP}
    assert rentals - {"No Coverage"} and towing - {"No Coverage"}       # the dropdown is offered again


def test_freeform_auto_plus_is_off_for_trailers_and_freeform_rental_repeats_rental(sheets):
    """704FREEFRM: Auto Plus suppressed for Service/Utility Trailer. 2026-12-03 call (4:17-4:54): FreeForm
    Rental is the vehicle's Rental value, also under FreeForm Auto Plus (it replaced "No Coverage")."""
    for row in sheets["Vehicle"]:
        if not row["FreeForm Type"]:
            continue
        assert row["FreeForm Rental"] == row["Rental"], _case(row)
        if row["Type"] == TRAILER:
            assert (row["FreeForm Auto Plus"], row["FreeForm Rental"]) == ("No", "No Coverage"), _case(row)
    assert {row["FreeForm Auto Plus"] for row in _vehicle(sheets, 1, 2)} == {"No"}
    plus = _vehicle(sheets, 2, 3)          # FreeForm Auto Plus Yes without Policy Auto Plus
    assert {row["FreeForm Auto Plus"] for row in plus} == {"Yes"}
    assert {row["FreeForm Rental"] for row in plus} == {row["Rental"] for row in plus} != {"No Coverage"}


def test_auto_loan_lease_needs_physical_damage_coverage(sheets):
    """Vehicle Information J47: Auto Loan/Lease is invalid without a physical damage deductible."""
    bare = _vehicle(sheets, 1, 3)
    assert bare and {row["Auto Loan/Lease"] for row in bare} == {"No"}
    for row in sheets["Vehicle"]:
        if "No Coverage" in (row["Collision"], row["Comprehensive"]):
            assert row["Auto Loan/Lease"] == "No" and row["Loss Payee Name"] == "", _case(row)


def test_plate_type_matches_the_vehicle_type(sheets):
    """Error sheet: Plate Type must match the vehicle type (no PAN plate on a TRK vehicle)."""
    expected = {PP: "PAN", TRUCK: "CON", TRAILER: "TRN"}
    for row in sheets["Vehicle"]:
        assert row["Plate Type"] == expected[row["Type"]], _case(row)


# --- Drive Other Car (US 1875 / 704DOC) ------------------------------------------------------------

def test_doc_deductibles_are_no_coverage_or_500_and_never_follow_the_vehicles(sheets):
    rows = [row for row in sheets["Drive Other Car"] if _scenario(row) == 1]
    assert len(rows) == 5
    for header in ("Collision", "Comprehensive"):
        assert {row[header] for row in rows} <= {"No Coverage", "500"}          # never the vehicles' 2,000
        # Driver/vehicle changes never touch DOC; only a DOC Edit (2026-12-03 call) moves it, from its row on.
        edit = next((i for i, row in enumerate(rows) if row["Transaction"] == "Edit"), len(rows))
        assert len({row[header] for row in rows[:edit]}) == 1 and len({row[header] for row in rows[edit:]}) <= 1


def test_doc_selection_requires_deductibles_and_individuals_on_the_entry_row(sheets):
    rows = [row for row in sheets["Drive Other Car"] if _scenario(row) == 1]
    entry = rows[0]
    assert entry["Transaction"] == "Add" and entry["Collision"] and entry["Comprehensive"]  # 2026-11-30: Add, not Yes
    assert entry["# of Individuals"] in {str(n) for n in range(1, 100)}      # 1-99 (2026-11-26 call)
    assert all(row["# of Individuals"] == "" for row in rows[1:])
    without_doc = [row for row in sheets["Drive Other Car"] if _scenario(row) == 2]
    assert all(row[h] == "" for row in without_doc for h in ("Collision", "Comprehensive", "# of Individuals"))


# --- Hired / Non-Owned (704HIRED, 704NONOWN) -------------------------------------------------------

def test_hired_and_non_owned_counts_are_plain_numbers_and_addl_insureds_is_yes_no(sheets):
    hired = next(row for row in sheets["Hired Vehicle Coverage"] if _case(row) == "TS-01-01")
    # 2026-11-30 call: the portal box holds 6 digits; 1,000,000 snaps to an amount under 5,000.
    assert hired["Excess Hired (If Any)"] in {1000, 1500, 2000, 2500, 3000, 3500, 4000, 4500}
    owned = next(row for row in sheets["Non Owned Vehicle"] if _case(row) == "TS-01-01")
    # v24 (2026-12-03): a plain-number pick 1-25 on the covered entry row, whatever the model wrote
    # (the model may not know the rule-set Non-Owned flag), so an Edit can move it.
    assert owned["# of Employees (If Any)"] in range(1, 26)
    # 2026-11-26: # of Partners is 1-5 only when Policy NONOWN-PRTNR is Yes, otherwise blank.
    nonown = next(row for row in sheets["Policy"] if _case(row) == "TS-01-01")["NONOWN-PRTNR"]
    assert owned["# of Partners (If Any)"] in ({1, 2, 3, 4, 5} if nonown == "Yes" else {""})
    assert owned["Employees as Addl Insureds?"] in {"Yes", "No"}
    for sheet in ("Non Owned Vehicle", "NONOWN-PRTNR"):
        assert {row["Employees as Addl Insureds?"] for row in sheets[sheet]} <= {"Yes", "No", ""}


# --- IRPM worksheet (707) and IRPM range (706) -----------------------------------------------------

def _percent(value):
    return int(str(value).rstrip("%")) if value not in ("", None) else 0


def test_irpm_factors_stay_within_ten_percent_credits_only(sheets):
    for row in sheets["IRPM Worksheet"]:
        for section in ("LC", "PD"):
            for factor in FACTORS:
                credit, debit = row[f"{section} {factor} Credit"], row[f"{section} {factor} Debit"]
                justification = row[f"{section} {factor} Justification"]
                assert credit == "" or 1 <= _percent(credit) <= 10, (_case(row), factor, credit)
                assert debit == "", (_case(row), factor)                      # non-fleet range tops out at 0
                assert (justification != "") == (credit != ""), (_case(row), factor)
                assert len(justification) <= 35, (_case(row), justification)


def test_irpm_adjustment_is_the_worksheet_net_within_the_irpm_range(sheets):
    for row in sheets["IRPM Worksheet"]:
        for section, header in (("LC", "Liability IRPM Adjustment"), ("PD", "Physical Damage IRPM Adjustment")):
            # v27 (2026-12-09 call): a Cancellation repeats the previous transaction; no percent sign.
            net = -sum(_percent(row[f"{section} {factor} Credit"]) for factor in FACTORS)
            assert row[header] == f"{net}", (_case(row), header)
            assert -40 <= net <= 0
    # 2026-12-08 call: the rulebook picks the adjustment (the model's "5%" is not kept) and splits it.
    totals = {row[header] for row in sheets["IRPM Worksheet"] for header in
              ("Liability IRPM Adjustment", "Physical Damage IRPM Adjustment")} - {""}
    assert "5%" not in totals and "5" not in totals and len(totals) > 3


def test_irpm_review_source_and_risk_judgment_are_the_707_dropdowns(sheets):
    for row in sheets["IRPM Worksheet"]:
        assert row["Based on review of information contained in"] in REVIEW_SOURCES | {""}
        modified = {row["Liability IRPM Adjustment"], row["Physical Damage IRPM Adjustment"]} - {"0", ""}
        assert row["I judge this risk to be"] == (CREDIT if modified else ""), _case(row)
