"""Routing and cross-sheet behavior for the Quincy MCA template."""
from io import BytesIO

from fastapi.testclient import TestClient
from openpyxl import Workbook

from app import main
from app.llm_service import detect_policy_type_from_headers
from app.policies import get_handler


MCA_HEADERS = {
    "Policy": [
        "Test Case No", "Business Type", "License # / FEIN",
        "Non-Owned Vehicle Coverage?", "Hired Vehicle Coverage?",
        "Drive Other Car Coverage?",
    ],
    "Driver": ["Test Case #", "Full Name"],
    "Vehicle": ["Test Case", "VIN", "Year", "Make/Model"],
    "Hired Vehicle Coverage": ["Test Case #", "Transaction Type", "Bodily Injury"],
    "Non Owned Vehicle": ["Test Case #", "Transaction Type", "Bodily Injury"],
    "Drive Other Car": ["Test Case #", "Transaction Type", "Bodily Injury"],
}


def test_mca_signature_wins_over_generic_ims_and_pap_signals():
    assert detect_policy_type_from_headers(MCA_HEADERS) == "MCA"
    assert detect_policy_type_from_headers({**MCA_HEADERS, "Assignment": ["Test Case"]}) == "MCA"
    assert get_handler("MCA").policy_type == "MCA"


def test_mca_signature_requires_commercial_policy_fields_and_sheets():
    personal = {k: v for k, v in MCA_HEADERS.items() if k != "Policy"}
    assert detect_policy_type_from_headers(personal) != "MCA"
    without_coverages = {k: v for k, v in MCA_HEADERS.items() if k not in {"Hired Vehicle Coverage", "Non Owned Vehicle", "Drive Other Car"}}
    assert detect_policy_type_from_headers(without_coverages) != "MCA"


def test_upload_reports_mca_even_with_pap_filename():
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, headers in MCA_HEADERS.items():
        workbook.create_sheet(name).append(headers)
    stream = BytesIO()
    workbook.save(stream)
    response = TestClient(main.app).post(
        "/api/upload",
        files={"file": ("PAP-MCA-1.0-Sample.xlsx", stream.getvalue())},
    )
    assert response.status_code == 200
    assert response.json()["lob_name"] == "Commercial Auto Package"
    assert "policy_type" not in response.json()
    main.sessions.pop(response.json()["session_id"], None)


def test_explicit_mca_filename_is_not_overridden_by_generic_ims_header():
    workbook = Workbook()
    workbook.active.title = "Policy"
    workbook.active.append(["Test Case No", "Transaction Type"])
    stream = BytesIO()
    workbook.save(stream)
    response = TestClient(main.app).post(
        "/api/upload",
        files={"file": ("MCA_example.xlsx", stream.getvalue())},
    )
    assert response.status_code == 200
    assert response.json()["lob_name"] == "Commercial Auto Package"
    main.sessions.pop(response.json()["session_id"], None)


def test_mca_generation_rejects_mismatched_lob_selection(monkeypatch):
    calls = []

    def fake_generate(**kwargs):
        calls.append(kwargs)
        return [dict.fromkeys(kwargs["headers"], "wrong") for _ in range(kwargs["row_count_override"])]

    monkeypatch.setattr(main, "generate_test_data", fake_generate)
    monkeypatch.setattr(main, "_enforce_personal_auto_vehicle_fields", lambda *_: (_ for _ in ()).throw(AssertionError("personal auto rule ran")))
    main.sessions["mca-test"] = {
        "policy_type": "MCA", "filename": "PAP-MCA-1.0-Sample.xlsx",
        "headers_by_sheet": {"Policy": MCA_HEADERS["Policy"], "Vehicle": MCA_HEADERS["Vehicle"]},
        "unique_headers_by_sheet": {"Policy": MCA_HEADERS["Policy"], "Vehicle": MCA_HEADERS["Vehicle"]},
    }
    try:
        client = TestClient(main.app)
        for selection in (["Personal Auto Policy"], ["Property"],
                          ["Commercial Auto Package", "Property"]):
            response = client.post("/api/generate", json={
                "session_id": "mca-test", "row_count": 1,
                "lob_selection": selection,
            })
            assert response.status_code == 422, response.text
            assert "LOB" in response.json()["detail"]
        assert calls == []
    finally:
        main.sessions.pop("mca-test", None)


def test_mca_generate_uses_selected_detail_count_and_validates_it(monkeypatch):
    calls = []

    def fake_generate(**kwargs):
        calls.append(kwargs)
        return [dict.fromkeys(kwargs["headers"], "wrong") for _ in range(kwargs["row_count_override"])]

    monkeypatch.setattr(main, "generate_test_data", fake_generate)
    main.sessions["mca-counts"] = {
        "policy_type": "MCA", "filename": "PAP-MCA-1.0-Sample.xlsx",
        "headers_by_sheet": {"Policy": ["Test Case No"], "Driver": ["Test Case #", "Full Name"]},
        "unique_headers_by_sheet": {"Policy": ["Test Case No"], "Driver": ["Test Case #", "Full Name"]},
    }
    client = TestClient(main.app)
    try:
        invalid_scenarios = client.post("/api/generate", json={"session_id": "mca-counts", "row_count": 0})
        assert invalid_scenarios.status_code == 422
        invalid = client.post("/api/generate", json={"session_id": "mca-counts", "driver_count": 0})
        assert invalid.status_code == 422
        assert calls == []
        valid = client.post("/api/generate", json={
            "session_id": "mca-counts", "row_count": 2, "driver_count": 3,
            "lob_selection": ["Commercial Auto Package"],
        })
        assert valid.status_code == 200, valid.text
        assert [call["row_count_override"] for call in calls] == [8, 24]
        rows = main.sessions["mca-counts"]["generated_data_by_sheet"]["Driver"]["data"]
        assert [row["Test Case #"] for row in rows[:3]] == [f"TS-01-01-{i:02d}" for i in range(1, 4)]
        assert rows[-1]["Test Case #"] == "TS-02-04-03"
    finally:
        main.sessions.pop("mca-counts", None)


def test_mca_policy_expands_scenarios_into_reference_transaction_paths():
    handler = get_handler("MCA")
    count, _ = handler.build_sheet_context("Policy", None, None, 2)
    assert count == 8
    rows = [{"Test Case No": "wrong", "Transaction Type": "wrong", "Policy Change": "wrong", "Driver Change": "wrong", "Vehicle Change": "wrong", "Effective Date(mmddyyyy)": "10/19/2026"} for _ in range(8)]
    result = handler.post_process(rows, "Policy", "")
    assert [row["Test Case No"] for row in result] == [
        "TS-01-01", "TS-01-02", "TS-01-03", "TS-01-04",
        "TS-02-01", "TS-02-02", "TS-02-03", "TS-02-04",
    ]
    assert [row["Transaction Type"] for row in result] == [
        "New Business", "Endorsement", "Cancellation", "Reinstatement",
        "New Business", "Endorsement", "Cancellation", "Add From Cancel",
    ]
    assert [row["Policy Change"] for row in result] == ["Yes", "No", "No", "No"] * 2
    assert all(row["Effective Date(mmddyyyy)"] == "10192026" for row in result)


def test_mca_transaction_and_scenario_tabs_have_distinct_cardinality():
    handler = get_handler("MCA")
    policies = handler.post_process([{"Test Case No": "x", "Transaction Type": "x"} for _ in range(8)], "Policy", "")
    for sheet in ("Summary", "Drive Other Car", "Hired Vehicle Coverage", "Non Owned Vehicle", "NONOWN-PRTNR", "Underwriter Questionaire", "Company Information"):
        count, _ = handler.build_sheet_context(sheet, policies, None, 2)
        assert count == 8, sheet
    for sheet in ("Hired Vehicle", "Non-Owned Vehicle", "Application"):
        count, _ = handler.build_sheet_context(sheet, policies, None, 2)
        assert count == 2, sheet
        result = handler.post_process([{"Test Case #": "bad"} for _ in range(2)], sheet, "", {"Policy": policies})
        assert [row["Test Case #"] for row in result] == ["TS-01-01", "TS-02-01"]


def test_mca_detail_ids_align_to_policy_transaction_and_selected_count():
    handler = get_handler("MCA")
    policies = handler.post_process([{"Test Case No": "x", "Transaction Type": "x"} for _ in range(4)], "Policy", "")
    instruction = "MCA DRIVER COUNT: 2. MCA VEHICLE COUNT: 1."
    assert handler.build_sheet_context("Driver", policies, None, 1, instruction)[0] == 8
    rows = [{"Test Case": "wrong", "Transaction Type": "wrong", "VIN": str(index)} for index in range(4)]
    result = handler.post_process(rows, "Vehicle", instruction, {"Policy": policies})
    assert [row["Test Case"] for row in result] == [f"TS-01-{step:02d}-01" for step in range(1, 5)]
    assert [row["Transaction Type"] for row in result] == [row["Transaction Type"] for row in policies]


def test_mca_coverage_keeps_no_transaction_rows_without_invented_details():
    handler = get_handler("MCA")
    policies = handler.post_process([
        {"Test Case No": "x", "Hired Vehicle Coverage?": "Yes"},
        {"Test Case No": "x", "Hired Vehicle Coverage?": "No"},
        {"Test Case No": "x", "Hired Vehicle Coverage?": "No"},
        {"Test Case No": "x", "Hired Vehicle Coverage?": "No"},
    ], "Policy", "")
    rows = [{"Test Case #": "bad", "Transaction": "bad", "Bodily Injury": "invented"} for _ in range(4)]
    result = handler.post_process(rows, "Hired Vehicle Coverage", "", {"Policy": policies})
    assert [row["Transaction"] for row in result] == ["Yes", "No", "No", "No"]
    assert [row["Bodily Injury"] for row in result] == ["invented", "", "", ""]
    assert [row["Test Case #"] for row in result] == [row["Test Case No"] for row in policies]


def test_mca_new_business_transaction_yes_even_without_policy_coverage_flag():
    handler = get_handler("MCA")
    policy = handler.post_process([{"Test Case No": "x"} for _ in range(8)], "Policy", "")
    rows = [{"Test Case #": "x", "Transaction": "x", "Loss Payee Name": "invented"} for _ in range(8)]
    result = handler.post_process(rows, "Hired Vehicle Coverage", "", {"Policy": policy})
    assert [row["Transaction"] for row in result] == ["Yes", "No", "No", "No"] * 2
    assert all(row["Loss Payee Name"] == "" for row in result)


def test_mca_policy_effective_date_reused_within_each_scenario():
    handler = get_handler("MCA")
    rows = [{"Test Case No": "x", "Effective Date(mmddyyyy)": "10/19/2026"}] + [
        {"Test Case No": "x", "Effective Date(mmddyyyy)": "1/1/2027"} for _ in range(3)
    ] + [{"Test Case No": "x", "Effective Date(mmddyyyy)": "10/20/2026"}] + [
        {"Test Case No": "x", "Effective Date(mmddyyyy)": "1/1/2027"} for _ in range(3)
    ]
    result = handler.post_process(rows, "Policy", "")
    assert [row["Effective Date(mmddyyyy)"] for row in result] == ["10192026"] * 4 + ["10202026"] * 4


def test_mca_scenario_placeholder_tabs_keep_only_ids():
    handler = get_handler("MCA")
    policy = handler.post_process([{"Test Case No": "x"} for _ in range(8)], "Policy", "")
    source = [{"Test Case No": "x", "Transaction": "Yes", "Bodily Injury": "provided"} for _ in range(2)]
    hired = handler.post_process(source, "Hired Vehicle", "", {"Policy": policy})
    assert hired == [
        {"Test Case No": "TS-01-01", "Transaction": "", "Bodily Injury": ""},
        {"Test Case No": "TS-02-01", "Transaction": "", "Bodily Injury": ""},
    ]
    non_owned = handler.post_process(source, "Non-Owned Vehicle", "", {"Policy": policy})
    assert non_owned == [
        {"Test Case No": "TS-01-01", "Transaction": "", "Bodily Injury": ""},
        {"Test Case No": "TS-02-01", "Transaction": "", "Bodily Injury": ""},
    ]
    application = handler.post_process(source, "Application", "", {"Policy": policy})
    assert application == [
        {"Test Case No": "TS-01-01", "Transaction": "Yes", "Bodily Injury": "provided"},
        {"Test Case No": "TS-02-01", "Transaction": "", "Bodily Injury": ""},
    ]


def test_mca_coverage_first_new_business_keeps_details_second_blank_does_not():
    handler = get_handler("MCA")
    source = [
        {"Test Case No": "x", "Hired Vehicle Coverage?": "Yes"},
        *({"Test Case No": "x", "Hired Vehicle Coverage?": "No"} for _ in range(3)),
        *({"Test Case No": "x", "Hired Vehicle Coverage?": ""} for _ in range(4)),
    ]
    policy = handler.post_process(source, "Policy", "")
    rows = [{"Test Case #": "x", "Transaction": "x", "Loss Payee Name": "Provided"} for _ in range(8)]
    result = handler.post_process(rows, "Hired Vehicle Coverage", "", {"Policy": policy})
    assert [row["Transaction"] for row in result] == ["Yes", "No", "No", "No"] * 2
    assert [row["Loss Payee Name"] for row in result] == ["Provided", "", "", "", "", "", "", ""]


def test_mca_drive_other_car_preserves_vehicle_coverages_across_transactions():
    handler = get_handler("MCA")
    policy = handler.post_process([{"Test Case No": "x", "Drive Other Car Coverage?": ""} for _ in range(8)], "Policy", "")
    rows = [
        {"Test Case #": "bad", "Transaction": "bad", "Collision": 500, "Comprehensive": 500, "Bodily Injury": "invented"}
        for _ in range(4)
    ] + [
        {"Test Case #": "bad", "Transaction": "bad", "Collision": "No Coverage", "Comprehensive": "No Coverage", "Bodily Injury": "invented"}
        for _ in range(4)
    ]
    result = handler.post_process(rows, "Drive Other Car", "", {"Policy": policy})
    assert [row["Transaction"] for row in result] == ["Yes", "No", "No", "No"] * 2
    assert [row["Collision"] for row in result] == [500] * 4 + ["No Coverage"] * 4
    assert [row["Comprehensive"] for row in result] == [500] * 4 + ["No Coverage"] * 4
    assert all(row["Bodily Injury"] == "" for row in result)


def test_mca_nonown_partner_first_new_business_keeps_details_without_policy_flag():
    handler = get_handler("MCA")
    policy = handler.post_process([{"Test Case No": "x", "NONOWN-PRTNR": ""} for _ in range(4)], "Policy", "")
    rows = [{"Test Case #": "bad", "Transaction": "bad", "Loss Payee Name": "Provided"} for _ in range(4)]
    result = handler.post_process(rows, "NONOWN-PRTNR", "", {"Policy": policy})
    assert [row["Transaction"] for row in result] == ["Yes", "No", "No", "No"]
    assert [row["Loss Payee Name"] for row in result] == ["Provided", "", "", ""]


def test_mca_non_owned_scenario_keeps_only_reference_payee_fields():
    handler = get_handler("MCA")
    policy = handler.post_process([{"Test Case No": "x"} for _ in range(8)], "Policy", "")
    row = {
        "Test Case #": "wrong", "Bodily Injury": "invented", "Property Damage": "invented",
        "Auto Loan/Lease": "Yes", "Loss Payee Type": "Loss Payee",
        "Loss Payee Name": "Provided", "Address": "1 Main St", "City": "Boston",
        "State": "MA", "Zip": "02101",
    }
    result = handler.post_process([row, row], "Non-Owned Vehicle", "", {"Policy": policy})
    assert result[0] == {
        "Test Case #": "TS-01-01", "Bodily Injury": "", "Property Damage": "",
        "Auto Loan/Lease": "Yes", "Loss Payee Type": "Loss Payee",
        "Loss Payee Name": "Provided", "Address": "1 Main St", "City": "Boston",
        "State": "MA", "Zip": "02101",
    }
    assert result[1] == {key: ("TS-02-01" if key == "Test Case #" else "") for key in row}


def test_mca_unclassified_sheet_passes_through_instead_of_failing_generation():
    handler = get_handler("MCA")
    policies = handler.post_process([{"Test Case No": "x", "Transaction Type": "x"} for _ in range(4)], "Policy", "")
    rows = [{"Test Case No": "x", "Year": "2020"} for _ in range(5)]
    assert handler.detect_sheet_type("Rating Notes") == "unknown"
    assert handler.build_sheet_context("Rating Notes", policies, None, 5)[0] == 5
    assert handler.post_process(rows, "Rating Notes", "", {"Policy": policies}) == rows


def test_mca_premium_screen_rows_follow_selected_vehicle_count():
    handler = get_handler("MCA")
    policies = handler.post_process([{"Test Case No": "x", "Transactions": "x"} for _ in range(4)], "Policy", "")
    instruction = "MCA DRIVER COUNT: 3. MCA VEHICLE COUNT: 2."
    assert handler.build_sheet_context("Premium screen", policies, None, 5, instruction)[0] == 8
    rows = [{"Test Case No": "x", "Transactions": "x", "Year": str(i)} for i in range(8)]
    result = handler.post_process(rows, "Premium screen", instruction, {"Policy": policies})
    assert [row["Test Case No"] for row in result] == [
        f"TS-01-{step:02d}-{vehicle:02d}" for step in range(1, 5) for vehicle in (1, 2)]
    assert [row["Transactions"] for row in result][::2] == [row["Transactions"] for row in policies]


def test_mca_coverage_clearing_keeps_renamed_transactions_column():
    handler = get_handler("MCA")
    policies = handler.post_process([{"Test Case No": "x", "Transactions": "x", "Drive Other Car Coverage?": "Yes"}
                                     for _ in range(4)], "Policy", "")
    rows = [{"Test Case No": "x", "Transactions": "x", "Transaction": "x", "Bodily Injury": "100"} for _ in range(4)]
    result = handler.post_process(rows, "Hired Vehicle Coverage", "", {"Policy": policies})
    assert [row["Transactions"] for row in result] == [row["Transactions"] for row in policies]
    assert [row["Bodily Injury"] for row in result] == ["", "", "", ""]


def test_revised_lifecycle_template_uploads_and_generates_every_sheet(monkeypatch):
    """The 14-sheet revision (renamed IDs, Premium screen) must generate end to end."""
    import json
    from pathlib import Path

    snapshot = json.loads((Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json").read_text())
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in snapshot["template"]["sheets"].items():
        workbook.create_sheet(sheet).append(headers)
    stream = BytesIO()
    workbook.save(stream)

    monkeypatch.setattr(main, "generate_test_data", lambda **kwargs: [
        dict.fromkeys(kwargs["headers"], "model") for _ in range(kwargs["row_count_override"])])
    client = TestClient(main.app)
    upload = client.post("/api/upload", data={"lob_selection": "Commercial Auto Package"}, files={"file": (
        "MCA_Policy_Transaction_Lifecycle.xlsx", stream.getvalue(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert upload.status_code == 200, upload.text
    session_id = upload.json()["session_id"]
    try:
        response = client.post("/api/generate", json={
            "session_id": session_id, "row_count": 2, "driver_count": 1, "vehicle_count": 2,
            "lob_selection": ["Commercial Auto Package"],
        })
        assert response.status_code == 200, response.text
        sheets = main.sessions[session_id]["generated_data_by_sheet"]
        assert set(sheets) == set(snapshot["template"]["sheets"])
        policy = sheets["Policy"]["data"]
        premium = sheets["Premium screen"]["data"]
        assert len(policy) == 8 and len(premium) == 16
        assert premium[0]["Test Case No"] == "TS-01-01-01" and premium[-1]["Test Case No"] == "TS-02-04-02"
        assert [row["Transactions"] for row in premium[::2]] == [row["Transactions"] for row in policy]
        assert [row["Driver Change"] for row in policy] == ["Yes", "No", "No", "No"] * 2
    finally:
        main.sessions.pop(session_id, None)


def test_vehicle_dropdowns_only_emit_quincy_screen_options(monkeypatch):
    """Model output outside the Vehicle screen dropdowns is snapped onto the approved list."""
    import json
    from pathlib import Path

    rulebook = json.loads((Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json").read_text())
    dropdowns = {f["header"]: f["allowed_values"] for f in rulebook["fields"]
                 if f["sheet"] == "Vehicle" and f.get("snap_to_allowed")}
    assert {"Type", "Reg Status", "Anti-Theft", "Optional BI", "Collision", "Towing"} <= set(dropdowns)
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in rulebook["template"]["sheets"].items():
        workbook.create_sheet(sheet).append(headers)
    stream = BytesIO()
    workbook.save(stream)
    prompts = []

    def junk_model(**kwargs):
        prompts.append(kwargs.get("additional_rules", ""))
        junk = {"Collision": "1000", "Rental": "$30/30 Days", "Waiver": "Y", "Type": "Pickup",
                "Optional BI": "999/999", "Anti-Theft": "Alarm"}
        return [{h: junk.get(h, "model") for h in kwargs["headers"]} for _ in range(kwargs["row_count_override"])]

    monkeypatch.setattr(main, "generate_test_data", junk_model)
    client = TestClient(main.app)
    upload = client.post("/api/upload", data={"lob_selection": "Commercial Auto Package"}, files={"file": (
        "MCA_Policy_Transaction_Lifecycle.xlsx", stream.getvalue(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    session_id = upload.json()["session_id"]
    try:
        response = client.post("/api/generate", json={
            "session_id": session_id, "row_count": 2, "driver_count": 1, "vehicle_count": 2,
            "lob_selection": ["Commercial Auto Package"],
        })
        assert response.status_code == 200, response.text
        rows = main.sessions[session_id]["generated_data_by_sheet"]["Vehicle"]["data"]
        for header, allowed in dropdowns.items():
            assert all(row[header] in allowed for row in rows if row[header] != ""), header
        assert {row["Collision"] for row in rows} == {"1,000"}
        assert {row["Rental"] for row in rows} == {"$30/30 days"}
        assert {row["Waiver"] for row in rows} == {"Yes"}
        assert any('"Anti-Theft" must be exactly one of' in prompt for prompt in prompts)
    finally:
        main.sessions.pop(session_id, None)
