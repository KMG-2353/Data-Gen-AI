"""Auto Policy exports retain formulas from the uploaded template."""

from io import BytesIO

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from app import main


def test_auto_upload_and_download_translate_source_formulas(monkeypatch):
    monkeypatch.setenv("LOCAL_AUTO_DATA_DIR", "")
    source = Workbook()
    policy = source.active
    policy.title = "Policy"
    policy.append([
        "Test Case No", "Business Type", "Hired Vehicle Coverage?",
        "Non-Owned Vehicle Coverage?",
    ])
    for name in ("Hired Vehicle Coverage", "Non Owned Vehicle"):
        source.create_sheet(name).append(["Test Case #"])
    driver = source.create_sheet("Driver")
    driver.append([
        "Test Case #", "Transaction Type", "Transaction", "Full Name",
        "Driver First Name", "Driver Middle Name", "Driver Last Name",
    ])
    driver["D2"] = '=CONCATENATE(E2," ",F2," ",G2)'
    content = BytesIO()
    source.save(content)

    client = TestClient(main.app)
    uploaded = client.post(
        "/api/upload",
        files={"file": ("MCA_example.xlsx", content.getvalue())},
    )
    assert uploaded.status_code == 200, uploaded.text
    session_id = uploaded.json()["session_id"]
    try:
        assert main.sessions[session_id]["formula_templates_by_sheet"]["Driver"][4]["origin"] == "D2"
        main.sessions[session_id]["generated_data_by_sheet"] = {
            "Driver": {
                "original_headers": main.sessions[session_id]["headers_by_sheet"]["Driver"],
                "unique_headers": main.sessions[session_id]["unique_headers_by_sheet"]["Driver"],
                "data": [
                    {"Test Case #": "TS-01-01-01", "Driver First Name": "A", "Driver Last Name": "B"},
                    {"Test Case #": "TS-01-02-01", "Driver First Name": "C", "Driver Last Name": "D"},
                ],
            },
        }
        downloaded = client.get(f"/api/download/{session_id}")
        assert downloaded.status_code == 200
        result = load_workbook(BytesIO(downloaded.content), data_only=False)
        assert result["Driver"]["D2"].value == '=CONCATENATE(E2," ",F2," ",G2)'
        assert result["Driver"]["D3"].value == '=CONCATENATE(E3," ",F3," ",G3)'
    finally:
        main.sessions.pop(session_id, None)
