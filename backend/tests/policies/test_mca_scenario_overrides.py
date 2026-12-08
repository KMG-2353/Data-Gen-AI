"""/api/generate scenario_overrides on the full 14-sheet MCA template (stub model)."""
import json
from io import BytesIO
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook

from app import main

SNAPSHOT = json.loads((Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json").read_text())
LABEL = SNAPSHOT["ui"]["label"]


def _template() -> bytes:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in SNAPSHOT["template"]["sheets"].items():
        workbook.create_sheet(sheet).append(headers)
    stream = BytesIO()
    workbook.save(stream)
    return stream.getvalue()


def _generate(monkeypatch, overrides, row_count=2, vehicles=2):
    prompts = []

    def stub(**kwargs):
        prompts.append(kwargs.get("special_instruction", ""))
        return [{h: ("01152027" if "mmddyyyy" in h.casefold() else "model") for h in kwargs["headers"]}
                for _ in range(kwargs["row_count_override"])]

    monkeypatch.setattr(main, "generate_test_data", stub)
    monkeypatch.delenv("LOCAL_AUTO_DATA_DIR", raising=False)
    client = TestClient(main.app)
    upload = client.post("/api/upload", files={"file": (
        "MCA_Policy_Transaction_Lifecycle.xlsx", _template(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert upload.status_code == 200, upload.text
    session_id = upload.json()["session_id"]
    response = client.post("/api/generate", json={
        "session_id": session_id, "row_count": row_count, "driver_count": 1,
        "vehicle_count": vehicles, "lob_selection": [LABEL], "scenario_overrides": overrides,
    })
    return response, main.sessions.pop(session_id, {}), prompts


def _rows(session, sheet, scenario):
    return [row for row in session["generated_data_by_sheet"][sheet]["data"]
            if str(next(iter(row.values()))).startswith(f"TS-{scenario:02d}-")]


def test_coverage_include_exclude_drives_the_coverage_tab(monkeypatch):
    response, session, prompts = _generate(monkeypatch, [
        {"scenario": 1, "field": "policy.hired_vehicle_coverage", "value": "No"},
        {"scenario": 2, "field": "policy.hired_vehicle_coverage", "value": "Yes"},
    ])
    assert response.status_code == 200, response.text
    excluded = _rows(session, "Hired Vehicle Coverage", 1)[0]
    included = _rows(session, "Hired Vehicle Coverage", 2)[0]
    # 2026-11-30 call: Excess Hired is a portal amount under 5,000, so the model's text snaps into that list.
    assert excluded["Excess Hired (If Any)"] == "" and 1000 <= included["Excess Hired (If Any)"] < 5000
    assert included["Transaction"] == "Add" and excluded["Transaction"] == ""
    assert "SCENARIO REQUIREMENTS" in prompts[0] and "Scenario 2" in prompts[0]
    results = response.json()["scenario_overrides"]["results"]
    assert [item["status"] for item in results] == ["pass", "pass"]


def test_detail_and_transaction_scoped_override_with_dependents(monkeypatch):
    response, session, _ = _generate(monkeypatch, [
        {"scenario": 1, "field": "vehicle.type", "value": "Service/Utility Trailer", "details": [2]},
        {"scenario": 2, "field": "driver.license_status", "value": "Suspended", "transactions": ["Endorsement"]},
        {"scenario": 1, "field": "policy.account_credit", "value": "Yes"},
        {"scenario": 2, "field": "policy.account_credit", "value": "No"},
    ])
    assert response.status_code == 200, response.text
    trailers = [row for row in _rows(session, "Vehicle", 1) if row["Test Case No"].endswith("-02")]
    assert {row["Type"] for row in trailers} == {"Service/Utility Trailer"}
    assert {row["Use"] for row in trailers} == {""} and all(row["Trailer Use"] for row in trailers)
    status = {row["Transactions"]: row["License Status"] for row in _rows(session, "Driver", 2)}
    assert status["Endorsement"] == "Suspended"
    assert {(row["Related Policy"], row["Related policy #"]) for row in _rows(session, "Policy", 1)} == {
        ("BO", "100074")}                                                                     # dependent rules
    assert {(row["Related Policy"], row["Related policy #"]) for row in _rows(session, "Policy", 2)} == {("", "")}
    assert all(item["status"] == "pass" for item in response.json()["scenario_overrides"]["results"])


def test_effective_date_override_realigns_transaction_dates(monkeypatch):
    response, session, _ = _generate(monkeypatch, [
        {"scenario": 1, "field": "policy.effective_date_mmddyyyy", "value": "03012027"},
    ])
    assert response.status_code == 200, response.text
    policy = _rows(session, "Policy", 1)
    assert {row["Effective Date(mmddyyyy)"] for row in policy} == {"03012027"}
    from datetime import datetime
    endorsement = [datetime.strptime(row["Endorsement Date(mmddyyyy)"], "%m%d%Y") for row in policy]
    assert endorsement[0] == datetime(2027, 3, 1) and endorsement == sorted(endorsement)


def test_invalid_override_is_rejected_before_any_model_call(monkeypatch):
    response, _, prompts = _generate(monkeypatch, [
        {"scenario": 1, "field": "vehicle.type", "value": "Motorcycle"},
        {"scenario": 5, "field": "policy.agent", "value": "1"},
    ])
    assert response.status_code == 422
    assert "Motorcycle" in response.text and "scenario must be 1..2" in response.text
    assert prompts == []


def test_rule_override_warning_is_returned(monkeypatch):
    response, session, _ = _generate(monkeypatch, [
        {"scenario": 1, "field": "policy.agent", "value": "00777"},
    ])
    assert response.status_code == 200, response.text
    assert {row["Agent"] for row in _rows(session, "Policy", 1)} == {"00777"}
    assert {row["Agent"] for row in _rows(session, "Policy", 2)} == {"00130"}
    assert "fixed_policy_agent" in response.json()["scenario_overrides"]["warnings"][0]
