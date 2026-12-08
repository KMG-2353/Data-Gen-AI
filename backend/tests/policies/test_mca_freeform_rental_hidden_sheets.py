"""2026-11-19 QA observations on the v18 output workbook.

* Vehicle `FreeForm Rental` takes only the portal options No Coverage / 30 / 90
  (screenshot: the column held "No"). Like the other FreeForm columns it is
  filled only for a FreeForm vehicle and blank otherwise (user decision).
* "Duplicate sheets": QA's template hides Hired Vehicle, Non-Owned Vehicle and
  Application, but the export showed every sheet, so Hired Vehicle / Non-Owned
  Vehicle appeared beside Hired Vehicle Coverage / Non Owned Vehicle. The export
  must keep the template's sheet visibility.
"""
from __future__ import annotations

from io import BytesIO
import json
import sys
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
import pytest

from app import main
from app.rulebook.configured import RulebookError, active_rulebook, load_rulebook
from tests.policies.test_mca_review_rules import TEMPLATE, _generate, _stub_model

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
# 2026-12-03 call: FreeForm Rental repeats the vehicle Rental, so it takes the Rental options.
RENTAL_OPTIONS = {"No Coverage", "$30/30 days", "$50/30 days"}
HIDDEN = ["Hired Vehicle", "Non-Owned Vehicle", "Application"]


def _rental_no_model(**kwargs):
    rows = _stub_model(**kwargs)
    for row in rows:
        if "FreeForm Rental" in row:
            row["FreeForm Rental"] = "No"            # the reported defect
    return rows


def test_freeform_rental_is_a_portal_option_on_freeform_vehicles_only(monkeypatch):
    from tests.policies import test_mca_review_rules as review

    monkeypatch.setattr(main.secrets, "randbelow", lambda _limit: 4242)   # fixed dropdown seed
    monkeypatch.setattr(review, "_stub_model", _rental_no_model)          # model writes "No"
    rows = _generate(monkeypatch, scenarios=20, drivers=1, vehicles=2)["Vehicle"]
    assert any(row["FreeForm Type"] for row in rows)
    for row in rows:
        if row["FreeForm Type"]:
            assert row["FreeForm Rental"] in RENTAL_OPTIONS and row["FreeForm Rental"] == row["Rental"], row["Test Case No"]
        else:
            assert row["FreeForm Rental"] == "", row["Test Case No"]


def test_rulebook_records_the_templates_hidden_sheets():
    book = active_rulebook("MCA")
    assert book.hidden_sheets == tuple(HIDDEN)


def test_hidden_sheets_must_be_template_sheets(tmp_path):
    data = json.loads(RULEBOOK.read_text())
    data["template"]["hidden_sheets"] = ["Hired Vehicle", "Not A Sheet"]
    path = tmp_path / "mca.json"
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match="hidden"):
        load_rulebook(path)


def _upload_generate_download(monkeypatch, workbook_bytes):
    monkeypatch.delenv("LOCAL_AUTO_DATA_DIR", raising=False)              # plain (synthetic) export
    monkeypatch.setattr(main, "generate_test_data", _stub_model)
    client = TestClient(main.app)
    upload = client.post("/api/upload", files={"file": (
        "MCA_Policy_Transaction_Lifecycle.xlsx", workbook_bytes,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert upload.status_code == 200, upload.text
    session_id = upload.json()["session_id"]
    try:
        response = client.post("/api/generate", json={
            "session_id": session_id, "row_count": 1, "driver_count": 1, "vehicle_count": 1,
            "lob_selection": ["Commercial Auto Package"]})
        assert response.status_code == 200, response.text
        download = client.get(f"/api/download/{session_id}")
        assert download.status_code == 200, download.text
        return load_workbook(BytesIO(download.content))
    finally:
        main.sessions.pop(session_id, None)


def _template_bytes(hidden):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in TEMPLATE.items():
        workbook.create_sheet(sheet).append(headers)
        if sheet in hidden:
            workbook[sheet].sheet_state = "hidden"
    stream = BytesIO()
    workbook.save(stream)
    return stream.getvalue()


def test_download_keeps_the_uploaded_templates_hidden_sheets(monkeypatch):
    output = _upload_generate_download(monkeypatch, _template_bytes(HIDDEN))
    assert output.sheetnames == list(TEMPLATE)                      # no duplicates, template order
    states = {ws.title: ws.sheet_state for ws in output.worksheets}
    assert [name for name, state in states.items() if state != "visible"] == HIDDEN


def test_download_shows_sheets_the_upload_shows(monkeypatch):
    output = _upload_generate_download(monkeypatch, _template_bytes([]))
    assert {ws.sheet_state for ws in output.worksheets} == {"visible"}


def test_scenario_runner_headers_only_template_hides_the_rulebooks_hidden_sheets():
    sys.path.insert(0, str(RULEBOOK.parents[1] / "scripts"))
    import mca_scenarios as runner

    _, content = runner._template_bytes(active_rulebook("MCA"), None)
    workbook = load_workbook(BytesIO(content))
    assert [ws.title for ws in workbook.worksheets if ws.sheet_state != "visible"] == HIDDEN
