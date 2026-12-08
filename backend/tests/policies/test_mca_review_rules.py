"""MCA rules from the 2026-11-03 QA review of the Summary/Policy/Driver/Vehicle sheets.

Each test drives the full 14-sheet template through /api/generate with a stub
model that returns plausible-but-wrong values, and checks the deterministic
rulebook/code-hook output.
"""
from __future__ import annotations

from collections import Counter
from io import BytesIO
import json
import sys
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook
import pytest

from app import main
from app.rulebook.configured import RulebookError, active_rulebook, apply_links, load_rulebook, scenario_path_index
from app.rulebook.primitives import parse_date

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
TEMPLATE = json.loads(RULEBOOK.read_text())["template"]["sheets"]
COVERAGES = ("Optional BI", "Uninsured", "Underinsured", "Medical", "Collision", "Comprehensive", "Rental", "Towing")
_BOOK = load_rulebook(RULEBOOK)


def scenario_index(row_index: int) -> int:
    """0-based test case of a Policy (transaction-sheet) row. Paths differ in length
    (2026-12-02: six-step retroactive test cases), so a fixed stride no longer finds it."""
    paths, cycle = _BOOK.transaction_paths, _BOOK.path_cycle
    scenario, end = 0, 0
    while True:
        end += len(paths[scenario_path_index(len(paths), cycle, scenario + 1)])
        if row_index < end:
            return scenario
        scenario += 1


def policy_by_scenario(rows) -> list[list[dict]]:
    """Policy rows grouped per test case, in order."""
    grouped: dict[str, list[dict]] = {}
    for row in rows:
        grouped.setdefault(row["Test Case No"][:5], []).append(row)
    return list(grouped.values())


def _stub_model(**kwargs):
    """Model output with every defect class QA reported: per-row drift, wrong dates, $ amounts."""
    rows = []
    for index in range(kwargs["row_count_override"]):
        row = {header: f"model-{index}" for header in kwargs["headers"]}
        row.update({
            "Effective Date(mmddyyyy)": "12152026",
            "Endorsement Date(mmddyyyy)": "01012026",          # before the effective date
            "Cancel Date(mmddyyyy)": "02022026",
            "Reinstate Date(mmddyyyy)": "01012020",
            "Retro active": "No", "Retro Option": "Permit Retroactive Endorsement",
            "Days of Notice": "10", "Cancel Reason(Notice)": "Nonpayment",
            "Execute Transaction": "No", "Hold Transaction": "Yes", "Status": "Passed",
            "1.0 Referrence Quote": "QMA-1", "Comments": "done",
            "Auto Plus Endorsement": "No", "Fleet Vehicles?": "Yes", "Phone Type": "Business",
            "Transaction": "Endorsement", "License Number": f"LIC{index:04d}",
            "Driver First Name": f"First{index}", "Driver Last Name": f"Last{index}",
            "Date of Birth (mmddyyyy)": "01011980", "License Status": "N",
            "Cost New": "$32,500", "Registration State": "NY",
            "Loss Payee Transaction": "Add", "Loss Payee 2 Transaction": "Add", "Delete Loss Payee 1": "Yes",
            "Loss Payee Name": f"Bank {index}",
        })
        rows.append({header: row[header] for header in kwargs["headers"]})
    return rows


def _generate(monkeypatch, scenarios=2, drivers=1, vehicles=2):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in TEMPLATE.items():
        workbook.create_sheet(sheet).append(headers)
    stream = BytesIO()
    workbook.save(stream)
    monkeypatch.setattr(main, "generate_test_data", _stub_model)
    client = TestClient(main.app)
    upload = client.post("/api/upload", data={"lob_selection": "Commercial Auto Package"}, files={"file": (
        "MCA_Policy_Transaction_Lifecycle.xlsx", stream.getvalue(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert upload.status_code == 200, upload.text
    session_id = upload.json()["session_id"]
    try:
        response = client.post("/api/generate", json={
            "session_id": session_id, "row_count": scenarios, "driver_count": drivers,
            "vehicle_count": vehicles, "lob_selection": ["Commercial Auto Package"],
        })
        assert response.status_code == 200, response.text
        return {name: sheet["data"] for name, sheet in main.sessions[session_id]["generated_data_by_sheet"].items()}
    finally:
        main.sessions.pop(session_id, None)


@pytest.fixture
def sheets(monkeypatch):
    return _generate(monkeypatch)


def _by_case(rows):
    return {row["Test Case No"]: row for row in rows}


def test_summary_keeps_only_test_case_columns_and_default_execution(sheets):
    for row in sheets["Summary"]:
        assert row["Execute Transaction"] == "Yes" and row["Hold Transaction"] == "No"
        for header in ("1.0 Referrence Quote", "2.0 Referrence Quote", "1.0 Policy Number", "2.0 Policy Number",
                       "1.0 Premium", "2.0 Premium", "Status", "1.0 Screenshot Link", "2.0 Screenshot Link",
                       "Comments"):
            assert row[header] == "", header
        assert row["Test Case Details"]


def test_policy_retro_fields_only_on_retroactive_and_notice_fields_blank(sheets):
    retro_rows = 0
    for row in sheets["Policy"]:
        for header in ("Days of Notice", "Cancel Reason(Notice)"):
            assert row[header] == "", header
        if row["Transactions"] == "Retroactive":  # 2026-11-30 call: Endorse / option 1
            retro_rows += 1
            assert (row["Retro active"], row["Retro Option"]) == ("Endorse", "1")
            assert row["Retro Endorsement Date(mmddyyyy)"]
            continue
        for header in ("Retro active", "Retro Option", "Retro Endorsement Date(mmddyyyy)"):
            assert row[header] == "", header
    assert retro_rows


def test_endorsement_date_never_before_effective_and_flat_cancel_uses_effective(sheets):
    for scenario in policy_by_scenario(sheets["Policy"]):
        effective = parse_date(scenario[0]["Effective Date(mmddyyyy)"])
        dates = [parse_date(row["Endorsement Date(mmddyyyy)"]) for row in scenario]
        assert all(row["Effective Date(mmddyyyy)"] == scenario[0]["Effective Date(mmddyyyy)"] for row in scenario)
        forward = [date for date, row in zip(dates, scenario) if row["Transactions"] != "Retroactive"]
        assert dates[0] == dates[1] == effective and forward == sorted(forward) and min(dates) >= effective
        cancellation = scenario[3]
        if cancellation["Transactions"] != "Cancellation":
            # Endorsement path: endorsements on later dates; a Retroactive (2026-12-02) is back-dated
            # to the transaction before its immediate predecessor.
            assert [row["Transactions"] for row in scenario[2:4]] == ["Endorsement", "Endorsement"]
            assert dates[1] < dates[2] < dates[3]
            if scenario[4]["Transactions"] == "Retroactive":
                assert dates[4] == dates[2]
            continue
        assert parse_date(cancellation["Cancel Date(mmddyyyy)"]) == dates[3]
        if scenario[4]["Transactions"] == "Add From Cancel":
            assert set(dates) == {effective}
        else:
            # 2026-11-10: reinstatement is transacted on, and reinstates to, the cancel date.
            assert dates[4] == dates[3]
            assert scenario[4]["Reinstate Date(mmddyyyy)"] == scenario[3]["Cancel Date(mmddyyyy)"]


def test_cancel_and_reinstate_fields_only_on_their_transactions(sheets):
    cancel_fields = ("Cancel Reason", "Cancel Date(mmddyyyy)", "Cancel Comments", "New Carrier",
                     "Was this policy retained by the agency?", "Cancel Method")
    for row in sheets["Policy"]:
        is_cancel = row["Transactions"] == "Cancellation"
        assert all((row[header] != "") == is_cancel for header in cancel_fields), row["Test Case No"]
        assert (row["Reinstate Date(mmddyyyy)"] != "") == (row["Transactions"] == "Reinstatement")


def test_policy_defaults_phone_type_and_fleet_threshold(monkeypatch, sheets):
    auto_plus = {}
    for row in sheets["Policy"]:
        # 2026-11-30 call: Auto Plus is not mandatory - one Yes/No answer per test case.
        assert auto_plus.setdefault(row["Test Case No"][:5], row["Auto Plus Endorsement"]) == row["Auto Plus Endorsement"]
        assert row["Auto Plus Endorsement"] in {"Yes", "No"}
        assert row["Fleet Vehicles?"] == "No"                       # 2 vehicles
        assert row["Phone Type"] in {"Cell", "Home", "Work"}           # the portal has no "Other"
    fleet = _generate(monkeypatch, scenarios=1, vehicles=5)["Policy"]
    assert {row["Fleet Vehicles?"] for row in fleet} == {"Yes"}


def test_cancellation_and_reinstatement_repeat_the_previous_transaction(sheets):
    rows = sheets["Policy"]
    owned = {"Test Case No", "Transactions", "Policy Change", "Driver Change", "Vehicle Change",
             "Endorsement Date(mmddyyyy)", "Endorsement Comments", "Cancel Reason", "Cancel Date(mmddyyyy)",
             "Cancel Comments", "New Carrier", "Was this policy retained by the agency?", "Cancel Method",
             "Reinstate Date(mmddyyyy)"}
    for previous, row in zip(rows, rows[1:]):
        if row["Transactions"] in {"Cancellation", "Reinstatement"}:
            changed = {header for header in row if row[header] != previous[header]}
            assert changed <= owned, (row["Test Case No"], changed - owned)


def test_policy_license_is_the_first_driver_license(sheets):
    drivers = _by_case(sheets["Driver"])
    for row in sheets["Policy"]:
        assert row["License # / FEIN"] == drivers[f"{row['Test Case No']}-01"]["License Number"]


def test_driver_actions_drive_policy_change_flags_and_details_stay_fixed(sheets):
    # Issue From Quote adds every driver/vehicle; since 2026-11-26 the Endorsement and Add From Cancel
    # add, edit or delete one (structure.detail_changes; test_mca_coverage_tabs_and_detail_changes).
    actions = {}
    for sheet in ("Driver", "Vehicle"):
        for row in sheets[sheet]:
            if row["Transactions"] == "Issue From Quote":
                assert row["Transaction"] == "Add", (sheet, row["Test Case No"])
            elif row["Transactions"] not in {"Endorsement", "Add From Cancel"}:
                assert row["Transaction"] == "", (sheet, row["Test Case No"])
            actions.setdefault((sheet, row["Test Case No"][:8]), set()).add(row["Transaction"])
    for row in sheets["Policy"]:
        for sheet, flag in (("Driver", "Driver Change"), ("Vehicle", "Vehicle Change")):
            assert row[flag] == ("Yes" if actions[(sheet, row["Test Case No"])] - {""} else "No")
    # No action (or Delete) => the previous transaction's record (VIN, type, status, coverages), except a
    # loss payee deleted on the previous transaction (2026-12-03 call): it is gone from the next row on.
    marks = ("Delete Loss Payee 1", "Delete Loss Payee 2")
    payee = {f"Loss Payee{n} {part}" for n in ("", " 2") for part in ("Type", "Name", "Address", "City", "State", "Zip")}
    for sheet, owned in (("Driver", {"Test Case No", "Transactions", "Transaction"}),
                         ("Vehicle", {"Test Case No", "Transactions", "Transaction", "Loss Payee Transaction",
                                      "Loss Payee 2 Transaction", "FreeForm Vehicle Transaction", *marks})):
        last = {}
        for row in sheets[sheet]:
            scenario, _step, detail = row["Test Case No"].rsplit("-", 2)
            key = (scenario, detail)
            if key in last and row["Transaction"] in {"", "Delete"}:
                deleted = payee | {"Auto Loan/Lease"} if any(last[key].get(mark) for mark in marks) else set()
                assert {h for h in row if row[h] != last[key][h]} <= owned | deleted, row["Test Case No"]
            last[key] = row


def test_license_status_is_mostly_active_from_the_requirement_list(monkeypatch):
    rows = _generate(monkeypatch, scenarios=20, drivers=1, vehicles=1)["Driver"]
    statuses = Counter(row["License Status"] for row in rows[::5])     # one per license
    # 2026-11-10: Active by default (the RMV data sheet's licenses are active); other
    # statuses only through an explicit scenario pin.
    assert set(statuses) == {"Active"}


def test_cancel_method_is_pro_rata_unless_pinned(sheets):
    for row in sheets["Policy"]:
        assert row["Cancel Method"] == ("Pro rata" if row["Transactions"] == "Cancellation" else "")


def test_vehicle_cost_registration_owner_and_bodily_injury(sheets):
    drivers = _by_case(sheets["Driver"])
    for row in sheets["Vehicle"]:
        assert 50000 <= row["Cost New"] <= 55000      # 2026-12-02: plain integer, 50,000 or more
        assert row["Registration State"] == "MA" and row["Bodily Injury"] == "25/50"
        # One driver, two vehicles: vehicle 2 is owned by driver 2 only where the driver added or
        # deleted later (position 2) exists on every transaction of that vehicle.
        case, detail = row["Test Case No"][:8], row["Test Case No"][-2:]
        own = {key[6:8] for key in drivers if key.startswith(case[:6]) and key.endswith(detail)}
        vehicle_steps = {r["Test Case No"][6:8] for r in sheets["Vehicle"]
                         if r["Test Case No"].startswith(case[:6]) and r["Test Case No"].endswith(detail)}
        same = f"{case}-{detail}" in drivers and own >= vehicle_steps
        driver = drivers[f"{case}-{detail}" if same else f"{case}-01"]
        assert (row["License Number"], row["DOB"], row["First Name"], row["Last Name"]) == (
            driver["License Number"], driver["Date of Birth (mmddyyyy)"],
            driver["Driver First Name"], driver["Driver Last Name"])


def test_no_coverage_is_a_rare_pick(monkeypatch):
    rows = _generate(monkeypatch, scenarios=10, drivers=1, vehicles=2)["Vehicle"]
    # v20: Rental and Towing are No Coverage by rule under Auto Plus / for Truck
    # (test_mca_vehicle_screen_rules); the check covers the randomly picked coverages.
    random_picks = [header for header in COVERAGES if header not in {"Rental", "Towing"}]
    picks = [row[header] for row in rows[::5] for header in random_picks]
    assert picks.count("No Coverage") <= len(picks) // 4


def test_loss_payee_follows_auto_loan_and_is_added_once(sheets):
    for row in sheets["Vehicle"]:
        financed = row["Auto Loan/Lease"] == "Yes"
        # Added with the vehicle (Issue From Quote, or a later vehicle Add, 2026-11-26).
        assert row["Loss Payee Transaction"] == ("Add" if financed and row["Transaction"] == "Add" else "")
        assert (row["Loss Payee Name"] != "") == financed
        assert row["Loss Payee 2 Name"] == "" or financed                  # Loss Payee 2: about half of loans
        for header, name in (("Delete Loss Payee 1", "Loss Payee Name"), ("Delete Loss Payee 2", "Loss Payee 2 Name")):
            # Never the model's "Yes": only a 2026-12-03 payee delete, on an Endorsement naming that payee.
            assert row[header] == "" or (row[header] == "Yes" and row["Transactions"] == "Endorsement" and row[name])


def test_links_rerun_after_an_export_merge_keep_sheets_joined():
    book = active_rulebook("MCA")
    data = {
        "Policy": {"unique_headers": ["Test Case No", "License # / FEIN", "Driver Change"],
                   "data": [{"Test Case No": "TS-01-01", "License # / FEIN": "old", "Driver Change": "No"}]},
        "Driver": {"unique_headers": ["Test Case No", "License Number", "Transaction"],
                   "data": [{"Test Case No": "TS-01-01-01", "License Number": "MERGED", "Transaction": "Add"}]},
    }
    apply_links(book, data)
    assert data["Policy"]["data"][0] == {"Test Case No": "TS-01-01", "License # / FEIN": "MERGED", "Driver Change": "Yes"}
    assert apply_links(book, data) == data                                # idempotent


@pytest.mark.parametrize("change, message", [
    (lambda d: d["fields"][0].update(weights=[1]), "weights"),
    (lambda d: d["fields"][0].update(format="money"), "format"),
    (lambda d: d.update(links=[{"id": "x", "target": "policy.agent", "copy": "policy.city"}]), "different sheets"),
    (lambda d: d.update(links=[{"id": "x", "target": "policy.license_fein", "copy": "driver.license_number",
                                "detail": "last"}]), "invalid options"),
    (lambda d: d.update(links=[{"id": "x", "target": "policy.agent", "copy": "driver.license_number"}]),
     "rule target and a link target"),
    (lambda d: d.update(carry_forward=[{"sheet": "Driver", "when": {"ref": "vehicle.vin", "op": "is_blank",
                                                                   "value": True}, "keep": []}]), "unrelated"),
    (lambda d: d.update(carry_forward=[{"sheet": "Driver", "when": {"ref": "driver.transaction", "op": "is_blank",
                                                                   "value": True}, "keep": ["policy.agent"]}]),
     "unknown field"),
])
def test_new_rulebook_sections_are_validated(tmp_path, change, message):
    data = json.loads(RULEBOOK.read_text())
    change(data)
    path = tmp_path / "mca.json"
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match=message):
        load_rulebook(path)


# --- 2026-11-06 portal dropdowns (Apple Notes "Quincy Data notes") ---------------------------------

# 2026-11-10: "EFT - 10 Pay Pick a Day" is rejected by the portal, so it is not offered.
PAYMENT_PLANS = ["Direct Bill - 01 Pay", "Direct Bill - 02 Pay", "Direct Bill - 04 Pay", "Direct Bill - 09 Pay",
                 "EFT – 12 Month Installment Plan", "Agency Bill - Account Current"]
CANCEL_REASONS = ["Non Payment of premium", "Underwriting reasons", "Internal cancel transaction", "Insured request",
                  "Vehicle sold", "Rewritten with other company - 2A", "Plate returned",
                  "Rewritten with Quincy Mutual", "Cancel rewrite/add from cancel"]
BUSINESS_TYPES = ["Corporation", "Individual", "Joint Venture", "LLC", "Estate", "NOC", "Non Profit",
                  "Partnership", "Other Organization", "Trust"]
BUSINESS_DESCRIPTIONS = ["Contractors", "Contractors (Excavation)", "Contractors (Septic Install)",
                         "Contractors (Paving Operations)", "Landscaper", "Landscaper (Tree Removal)",
                         "Landscaper (Pruning)", "Office", "Manufacturer", "Retail", "Retail (With Delivery)",
                         "Restaurant", "Restaurant (With Delivery)", "Wholesale", "Wholesale (With Delivery)",
                         "Livery", "Trucking Operations"]


def test_rulebook_carries_the_portal_dropdown_lists():
    fields = {field.id: field for field in load_rulebook(RULEBOOK).fields}
    expected = {
        "policy.payment_plan": PAYMENT_PLANS, "policy.cancel_reason": CANCEL_REASONS,
        "policy.business_type": BUSINESS_TYPES, "policy.business_description": BUSINESS_DESCRIPTIONS,
    }
    for field_id, options in expected.items():
        assert list(fields[field_id].allowed_values) == options and fields[field_id].snap_to_allowed, field_id


def test_off_list_model_values_snap_into_the_portal_dropdowns(sheets):
    # The stub model writes "model-N" everywhere: each cell must land on its dropdown list.
    for row in sheets["Policy"]:
        assert row["Payment Plan"] in PAYMENT_PLANS
        assert row["Business Type"] in BUSINESS_TYPES
        assert row["Business Description"] in BUSINESS_DESCRIPTIONS
        if row["Transactions"] == "Cancellation":
            assert row["Cancel Reason"] in CANCEL_REASONS
        else:
            assert row["Cancel Reason"] == ""


@pytest.mark.parametrize("plan", [
    "EFT-10 Pay Pick A Day",                  # withdrawn option: snapped onto the current list
    "Direct Bill - 09 Pay",
    "Agency Bill - Account Current",
])
def test_monthly_due_day_blank_without_a_pick_a_day_plan(monkeypatch, plan):
    base = _stub_model

    def model(**kwargs):
        rows = base(**kwargs)
        for row in rows:
            if "Payment Plan" in row:
                row.update({"Payment Plan": plan, "Monthly Due Day": "15"})
        return rows

    monkeypatch.setattr(sys.modules[__name__], "_stub_model", model, raising=True)
    rows = _generate(monkeypatch, scenarios=1)["Policy"]
    for row in rows:
        if row["Transactions"] in ("Cancellation", "Reinstatement"):
            continue                          # these copy the previous transaction
        assert row["Payment Plan"] in PAYMENT_PLANS
        assert row["Payment Plan"] == plan or plan not in PAYMENT_PLANS
        assert row["Monthly Due Day"] == ""


# --- 2026-11-10 call review with QA (Policy / Driver / Vehicle) -------------------------------------

def test_policy_change_is_yes_for_any_change_and_no_for_cancel_and_reinstate(sheets):
    expected = {"Issue From Quote": "Yes", "New Business": "Yes", "Endorsement": "Yes", "Add From Cancel": "Yes",
                "Retroactive": "Yes", "Cancellation": "No", "Reinstatement": "No"}
    for row in sheets["Policy"]:
        assert row["Policy Change"] == expected[row["Transactions"]], row["Test Case No"]


def test_related_policy_and_number_only_with_account_credit(monkeypatch):
    """2026-11-12 review: Related Policy / # are filled only when Account Credit is Yes; never "No".
    2026-12-03 call (1:19-1:50): Related Policy is BO or, on some test cases, TBD."""
    rows = _generate(monkeypatch, scenarios=4)["Policy"]
    for row in rows:
        assert row["Account Credit"] in {"Yes", "No"}
        if row["Account Credit"] == "Yes":
            assert row["Related Policy"] in {"BO", "TBD"} and row["Related policy #"] == "100074", row["Test Case No"]
        else:
            assert (row["Related Policy"], row["Related policy #"]) == ("", ""), row["Test Case No"]
    per_case = {}
    for row in rows:
        per_case.setdefault(row["Test Case No"][:5], set()).add(row["Account Credit"])
    assert all(len(values) == 1 for values in per_case.values())     # one choice per test case
    assert set().union(*per_case.values()) == {"Yes", "No"}


def test_endorsement_comments_only_on_endorsements(sheets):
    for row in sheets["Policy"]:
        endorsement = row["Transactions"] in {"Endorsement", "Retroactive"}
        assert (row["Endorsement Comments"] != "") == endorsement, row["Test Case No"]


NEW_CARRIERS = {"Allstate", "Amica", "Arbella", "Commerce/MAPFRE", "GEICO", "Hanover", "Liberty", "MetLife",
                "Norfolk and Dedham", "Plymouth Rock", "Preferred Mutual", "Premier", "Progressive", "Safety",
                "Travelers/Standard Fire", "USAA", "Vermont Mutual", "Unknown"}  # never "Other" (2026-11-12)


def test_new_carrier_comes_from_the_cancellation_screen_list(sheets):
    for row in sheets["Policy"]:
        if row["Transactions"] == "Cancellation":
            assert row["New Carrier"] in NEW_CARRIERS
            assert row["Was this policy retained by the agency?"] in {"Yes", "No"}


def test_driver_full_name_is_the_rmv_first_middle_initial_last(sheets):
    for row in sheets["Driver"]:
        first, middle, last = row["Driver First Name"], row["Driver Middle Name"], row["Driver Last Name"]
        assert row["Full Name"] == " ".join(part for part in (first, middle[:1], last) if part)


def test_private_passenger_leaves_use_through_secondary_class_blank(monkeypatch):
    rows = _generate(monkeypatch, scenarios=6, vehicles=2)["Vehicle"]
    passenger = [row for row in rows if row["Type"] == "Private Passenger"]
    assert passenger
    for row in passenger:
        assert all(row[h] == "" for h in ("Use", "Trailer Use", "Size", "Radius", "Secondary Class")), row
    assert all(row["Use"] for row in rows if row["Type"] == "Truck")


def test_reg_status_is_mostly_active(monkeypatch):
    monkeypatch.setattr(main.secrets, "randbelow", lambda _limit: 4242)    # fixed dropdown seed (was ~8% flaky)
    rows = _generate(monkeypatch, scenarios=20, drivers=1, vehicles=1)["Vehicle"]
    statuses = Counter(row["Reg Status"] for row in rows[::5])         # one per vehicle
    assert statuses["Active"] >= 15


def test_loss_payee_type_and_massachusetts_address(monkeypatch):
    rows = _generate(monkeypatch, scenarios=6, vehicles=2)["Vehicle"]
    financed = [row for row in rows if row["Auto Loan/Lease"] == "Yes"]
    assert financed
    city_zip = {"Cambridge": "02139", "Worcester": "01608", "Springfield": "01103", "Lowell": "01852"}
    for row in financed:
        assert row["Loss Payee Type"] in {"Loss Payee", "Lessor - Leased Vehicle"}
        assert row["Loss Payee State"] == "MA"
        assert row["Loss Payee Zip"] == city_zip[row["Loss Payee City"]]


def test_vehicle_sheet_no_longer_carries_business_or_auto_plus_columns(sheets):
    # Template rev 4 (2026-11-16) removed these columns from the Vehicle sheet.
    assert not {"Business Description", "Business Type", "Auto Plus"} & set(sheets["Vehicle"][0])


# --- 2026-11-12 QA review (policy + vehicle screens) -------------------------------

SECONDARY_CLASS_CODES = {"810", "820", "830", "840", "850", "890", "990", "310", "320", "330", "340", "350",
                         "390", "420", "430", "440", "490", "120", "130", "140", "150", "160", "190", "790",
                         "590", "690"}
SINGLE_LIMIT_BI = {"100,000", "300,000", "500,000", "1,000,000"}
PD_AMOUNTS = {"30,000", "35,000", "50,000", "75,000", "100,000", "150,000", "200,000", "250,000", "300,000",
              "350,000", "400,000", "500,000", "750,000", "1,000,000"}
FREEFORM_TYPES = {"Funeral Directors – Limousines", "Funeral Directors – Hearses and Flower Cars",
                  "Special or Mobile Equipment – Capable of moving on own power",
                  "Special or Mobile Equipment – Not capable of moving on own power",
                  "Mobile Home – Trailer Equipped as Living Quarters"}
FREEFORM_COLUMNS = ("FreeForm Vehicle Transaction", "FreeForm Type", "FreeForm Street Address", "FreeForm Auto Plus")
LENDERS = {"Cambridge": ("Cambridge Savings Bank", "1374 Massachusetts Avenue"),
           "Worcester": ("Commerce Bank & Trust", "386 Main Street"),
           "Springfield": ("Berkshire Bank", "1500 Main Street"),
           "Lowell": ("Enterprise Bank", "222 Merrimack Street")}


@pytest.fixture
def many(monkeypatch):
    monkeypatch.setattr(main.secrets, "randbelow", lambda _limit: 4242)    # fixed dropdown seed
    return _generate(monkeypatch, scenarios=20, drivers=1, vehicles=2)


def test_payment_plan_is_fixed_for_the_whole_test_case(many):
    """Pay plan is not editable on endorsement: every transaction keeps the Issue From Quote plan."""
    plans = {}
    for row in many["Policy"]:
        plans.setdefault(row["Test Case No"][:5], set()).add(row["Payment Plan"])
    assert all(len(values) == 1 for values in plans.values()), plans
    assert set().union(*plans.values()) <= set(PAYMENT_PLANS)


def test_new_carrier_never_picks_other(many):
    carriers = [row["New Carrier"] for row in many["Policy"] if row["Transactions"] == "Cancellation"]
    assert carriers and "Other" not in carriers and set(carriers) <= NEW_CARRIERS


def test_size_secondary_class_rental_towing_follow_vehicle_type(many):
    rows = many["Vehicle"]
    assert {row["Type"] for row in rows} == {"Private Passenger", "Truck", "Service/Utility Trailer"}
    for row in rows:
        commercial = row["Type"] in {"Truck", "Service/Utility Trailer"}
        assert (row["Size"] != "") == (row["Type"] == "Truck"), row["Test Case No"]
        assert (row["Secondary Class"] in SECONDARY_CLASS_CODES) == commercial, row["Test Case No"]
        assert commercial or row["Secondary Class"] == ""
        if row["Type"] == "Service/Utility Trailer":
            assert row["Rental"] == "No Coverage" and row["Towing"] == "No Coverage", row["Test Case No"]
        assert row["LCL"] == ""


def test_property_damage_included_only_with_single_limit_optional_bi(many):
    rows = many["Vehicle"]
    assert any(row["Optional BI"] in SINGLE_LIMIT_BI for row in rows)
    for row in rows:
        if row["Optional BI"] in SINGLE_LIMIT_BI:
            assert row["Property Damage"] == "Included", row["Test Case No"]
        else:
            assert row["Property Damage"] in PD_AMOUNTS, row["Test Case No"]


def test_freeform_vehicles_are_a_minority_with_dependent_columns(many):
    rows = many["Vehicle"]
    freeform = [row for row in rows if row["FreeForm Type"]]
    issue_from_quote = [row for row in rows if row["Transactions"] == "Issue From Quote"]
    picked = [row for row in issue_from_quote if row["FreeForm Type"]]
    assert 0 < len(picked) < len(issue_from_quote) / 2
    for row in freeform:
        assert row["FreeForm Type"] in FREEFORM_TYPES
        assert row["FreeForm Vehicle Transaction"] == "Yes"
        assert row["FreeForm Street Address"] == row["Street Address"] != ""
        assert row["FreeForm Auto Plus"] in {"Yes", "No"}
    for row in rows:
        if not row["FreeForm Type"]:
            assert all(row[column] == "" for column in FREEFORM_COLUMNS), row["Test Case No"]


def test_loss_payee_name_and_address_are_filled_for_every_financed_vehicle(many):
    financed = [row for row in many["Vehicle"] if row["Auto Loan/Lease"] == "Yes"]
    assert financed
    for row in financed:
        assert (row["Loss Payee Name"], row["Loss Payee Address"]) == LENDERS[row["Loss Payee City"]], row
