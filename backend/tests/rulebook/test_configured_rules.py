"""A LOB rulebook can change business behavior without a Python edit."""
import json

import pytest

from app.rulebook.configured import RulebookError, apply_rulebook, load_rulebook, validate_template


def _book(tmp_path, rules):
    path = tmp_path / "mca.json"
    path.write_text(json.dumps({
        "lob": "MCA",
        "version": "1",
        "fields": [
            {"id": "policy.transaction", "sheet": "Policy", "header": "Transaction Type"},
            {"id": "policy.change", "sheet": "Policy", "header": "Policy Change"},
            {"id": "vehicle.coverage", "sheet": "Vehicle", "header": "Collision"},
            {"id": "vehicle.note", "sheet": "Vehicle", "header": "Rule Note"},
        ],
        "rules": rules,
    }))
    return path


def _data():
    return {
        "Policy": {"data": [
            {"Test Case No": "TS-01-01", "Transaction Type": "New Business", "Policy Change": "No"},
            {"Test Case No": "TS-01-02", "Transaction Type": "Endorsement", "Policy Change": "No"},
        ]},
        "Vehicle": {"data": [
            {"Test Case": "TS-01-01-01", "Collision": "500", "Rule Note": ""},
            {"Test Case": "TS-01-02-01", "Collision": "500", "Rule Note": ""},
        ]},
    }


def test_condition_uses_counts_and_policy_transaction_and_keeps_other_rows(tmp_path):
    path = _book(tmp_path, [{
        "id": "four_drivers_two_vehicles", "target": "vehicle.coverage",
        "when": {"all": [
            {"ref": "context.driver_count", "op": "eq", "value": 4},
            {"ref": "context.vehicle_count", "op": "eq", "value": 2},
            {"ref": "policy.transaction", "op": "eq", "value": "New Business"},
        ]},
        "value": {"literal": ""},
    }])
    book = load_rulebook(path)
    result = apply_rulebook(book, _data(), driver_count=4, vehicle_count=2)
    assert [r["Collision"] for r in result["Vehicle"]["data"]] == ["", "500"]
    assert _data()["Vehicle"]["data"][0]["Collision"] == "500"
    other = apply_rulebook(book, _data(), driver_count=3, vehicle_count=2)
    assert other["Vehicle"]["data"][0]["Collision"] == "500"


def test_rulebook_update_changes_result_without_backend_edit(tmp_path):
    rule = {"id": "change_value", "target": "policy.change", "value": {"literal": "Yes"}}
    path = _book(tmp_path, [rule])
    first = load_rulebook(path)
    rule["value"]["literal"] = "Maybe"
    path = _book(tmp_path, [rule])
    second = load_rulebook(path)
    assert apply_rulebook(first, _data(), 1, 1)["Policy"]["data"][0]["Policy Change"] == "Yes"
    assert apply_rulebook(second, _data(), 1, 1)["Policy"]["data"][0]["Policy Change"] == "Maybe"
    assert first.digest != second.digest


def test_invalid_reference_and_dependency_cycle_rejected_before_generation(tmp_path):
    with pytest.raises(RulebookError, match="unknown field"):
        load_rulebook(_book(tmp_path, [{"id": "bad", "target": "policy.change", "value": {"ref": "unknown"}}]))
    cycle = [
        {"id": "a", "target": "vehicle.coverage", "value": {"ref": "vehicle.note"}},
        {"id": "b", "target": "vehicle.note", "value": {"ref": "vehicle.coverage"}},
    ]
    with pytest.raises(RulebookError, match="cycle"):
        load_rulebook(_book(tmp_path, cycle))


def test_missing_policy_link_is_reported_for_cross_sheet_rule(tmp_path):
    book = load_rulebook(_book(tmp_path, [{
        "id": "copy_transaction", "target": "vehicle.note", "value": {"ref": "policy.transaction"},
    }]))
    data = _data()
    data["Vehicle"]["data"][0]["Test Case"] = "TS-99-01-01"
    with pytest.raises(RulebookError, match="policy row"):
        apply_rulebook(book, data, 1, 1)


def test_official_template_header_change_requires_mapping_review():
    from pathlib import Path

    book = load_rulebook(Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json")
    headers = {sheet: list(names) for sheet, names in book.template_sheets}
    validate_template(book, "MCA-input 1.0 4.xlsx", headers)
    headers["Policy"].append("New Field")
    with pytest.raises(RulebookError, match="Policy"):
        validate_template(book, "MCA-input 1.0 4.xlsx", headers)


def test_mca_policy_agent_is_fixed_text_in_rulebook_and_export():
    from io import BytesIO
    from pathlib import Path

    from fastapi.testclient import TestClient
    from openpyxl import load_workbook

    from app import main

    book = load_rulebook(Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json")
    data = {"Policy": {"data": [
        {"Test Case No": f"TS-01-0{step}", "Transactions": transaction, "Agent": "model-output"}
        for step, transaction in enumerate(("New Business", "Endorsement"), start=1)
    ]}}
    result = apply_rulebook(book, data, driver_count=1, vehicle_count=1)
    assert [row["Agent"] for row in result["Policy"]["data"]] == ["00130", "00130"]

    session_id = "mca-agent-text-test"
    main.sessions[session_id] = {"generated_data_by_sheet": {
        "Policy": {
            "original_headers": ["Agent"],
            "unique_headers": ["Agent"],
            "data": result["Policy"]["data"],
        },
    }}
    try:
        response = TestClient(main.app).get(f"/api/download/{session_id}")
        assert response.status_code == 200
        sheet = load_workbook(BytesIO(response.content))["Policy"]
        assert [(sheet[f"A{row}"].value, sheet[f"A{row}"].data_type) for row in (2, 3)] == [
            ("00130", "s"), ("00130", "s"),
        ]
    finally:
        main.sessions.pop(session_id, None)


def test_mca_policy_city_state_zip_are_linked_by_scenario_and_export_as_text():
    from io import BytesIO
    from pathlib import Path

    from fastapi.testclient import TestClient
    from openpyxl import load_workbook

    from app import main

    book = load_rulebook(Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json")
    rows = [
        {
            "Test Case No": f"TS-{scenario:02d}-{transaction:02d}",
            "Transactions": transaction_type,
            "Policy Change": "bad",
            "Driver Change": "bad",
            "Vehicle Change": "bad",
            "City": "Wrong City",
            "State": "NY",
            "Zip code": "99999",
        }
        for scenario in range(1, 6)
        for transaction, transaction_type in enumerate(
            ("New Business", "Endorsement", "Cancellation", "Reinstatement"), start=1
        )
    ]
    data = {"Policy": {"data": rows}}
    result = apply_rulebook(book, data, driver_count=1, vehicle_count=1)
    policy = result["Policy"]["data"]
    approved = {
        "Cambridge": "02139",
        "Worcester": "01608",
        "Springfield": "01103",
        "Lowell": "01852",
    }
    assert [row["City"] for row in policy] == [
        city for city in ("Cambridge", "Worcester", "Springfield", "Lowell", "Cambridge")
        for _ in range(4)
    ]
    assert all(row["State"] == "MA" and row["Zip code"] == approved[row["City"]] for row in policy)
    for flag in ("Policy Change", "Driver Change", "Vehicle Change"):
        assert [row[flag] for row in policy] == ["Yes", "No", "No", "No"] * 5
    assert [row["City"] for row in rows] == ["Wrong City"] * 20

    session_id = "mca-location-text-test"
    main.sessions[session_id] = {"generated_data_by_sheet": {"Policy": {
        "original_headers": ["City", "State", "Zip code"],
        "unique_headers": ["City", "State", "Zip code"],
        "data": policy,
    }}}
    try:
        response = TestClient(main.app).get(f"/api/download/{session_id}")
        assert response.status_code == 200
        sheet = load_workbook(BytesIO(response.content))["Policy"]
        assert [(sheet[f"C{row}"].value, sheet[f"C{row}"].data_type) for row in (2, 6, 18)] == [
            ("02139", "s"), ("01608", "s"), ("02139", "s"),
        ]
    finally:
        main.sessions.pop(session_id, None)


def test_cycle_rule_rejects_empty_or_nonscalar_choices(tmp_path):
    for choices in ([], [{"unsafe": "value"}]):
        with pytest.raises(RulebookError, match="cycle"):
            load_rulebook(_book(tmp_path, [{
                "id": "choose_city", "target": "policy.change", "value": {"cycle": choices},
            }]))


def test_cycle_rule_without_transaction_structure_advances_each_row(tmp_path):
    book = load_rulebook(_book(tmp_path, [{
        "id": "alternate", "target": "policy.change", "value": {"cycle": ["A", "B"]},
    }]))
    output = apply_rulebook(book, _data(), driver_count=1, vehicle_count=1)
    assert [row["Policy Change"] for row in output["Policy"]["data"]] == ["A", "B"]


def test_live_generation_uses_selected_lob_rulebook_and_records_version(tmp_path, monkeypatch):
    from fastapi.testclient import TestClient
    from app import main

    path = tmp_path / "mca.json"
    path.write_text(json.dumps({
        "lob": "MCA", "version": "example-2", "ui": {"label": "Commercial Auto Package"}, "structure": {
            "transaction_paths": [["New Business", "Endorsement", "Cancellation", "Reinstatement"]],
            "transaction_sheets": ["Policy"], "scenario_sheets": ["Application"],
            "detail_sheets": ["Driver", "Vehicle"],
        }, "fields": [
            {"id": "policy.change", "sheet": "Policy", "header": "Policy Change"},
        ], "rules": [{"id": "override", "target": "policy.change", "value": {"literal": "Configured"}}],
    }))
    monkeypatch.setenv("DATA_RULEBOOK_DIR", str(tmp_path))
    monkeypatch.setattr(main, "generate_test_data", lambda **kw: [
        dict.fromkeys(kw["headers"], "from-model") for _ in range(kw["row_count_override"])
    ])
    main.sessions["configured-test"] = {
        "policy_type": "MCA", "filename": "MCA_example.xlsx",
        "headers_by_sheet": {"Policy": ["Test Case No", "Transaction Type", "Policy Change"]},
        "unique_headers_by_sheet": {"Policy": ["Test Case No", "Transaction Type", "Policy Change"]},
    }
    try:
        response = TestClient(main.app).post("/api/generate", json={
            "session_id": "configured-test", "row_count": 1,
            "lob_selection": ["Commercial Auto Package"],
        })
        assert response.status_code == 200, response.text
        values = main.sessions["configured-test"]["generated_data_by_sheet"]["Policy"]["data"]
        assert [row["Policy Change"] for row in values] == ["Configured"] * 4
        assert main.sessions["configured-test"]["rulebook_version"] == "example-2"
        assert len(main.sessions["configured-test"]["rulebook_digest"]) == 64
        assert "rulebook_version" not in response.json()
    finally:
        main.sessions.pop("configured-test", None)


def test_transaction_path_changes_from_configuration(tmp_path):
    from pathlib import Path
    from app.policies.mca import handler_from_rulebook

    original = json.loads((Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json").read_text())
    original["structure"]["transaction_paths"] = [["New Business", "Endorsement", "Cancellation", "Rewrite"]]
    path = tmp_path / "mca.json"
    path.write_text(json.dumps(original))
    handler = handler_from_rulebook(load_rulebook(path))
    count, _ = handler.build_sheet_context("Policy", None, None, 1)
    assert count == 4
    rows = handler.post_process([{"Test Case No": "bad", "Transaction Type": "bad"} for _ in range(4)], "Policy", "")
    assert [row["Transaction Type"] for row in rows] == ["New Business", "Endorsement", "Cancellation", "Rewrite"]


def test_new_lob_is_discovered_and_uses_shared_transaction_planner(tmp_path, monkeypatch):
    from io import BytesIO
    from fastapi.testclient import TestClient
    from openpyxl import Workbook
    from app import main

    (tmp_path / "umb.json").write_text(json.dumps({
        "lob": "UMB", "version": "1", "ui": {"label": "Umbrella", "group": "Monoline", "detail_counts": True},
        "template": {"filename_prefixes": ["UMB-input 1.0"], "sheets": {
            "Policy": ["Test Case No", "Transaction Type", "Policy Change"],
            "Driver": ["Test Case #", "Transaction Type", "Driver Name"],
            "Application": ["Test Case No", "Question"],
        }},
        "fields": [
            {"id": "policy.case", "sheet": "Policy", "header": "Test Case No"},
            {"id": "policy.transaction", "sheet": "Policy", "header": "Transaction Type"},
            {"id": "policy.change", "sheet": "Policy", "header": "Policy Change"},
            {"id": "driver.case", "sheet": "Driver", "header": "Test Case #"},
            {"id": "driver.transaction", "sheet": "Driver", "header": "Transaction Type"},
            {"id": "driver.name", "sheet": "Driver", "header": "Driver Name"},
            {"id": "application.case", "sheet": "Application", "header": "Test Case No"},
            {"id": "application.question", "sheet": "Application", "header": "Question"},
        ],
        "structure": {
            "transaction_paths": [["New Business", "Endorsement"]],
            "transaction_sheets": ["Policy"], "detail_sheets": ["Driver"],
            "scenario_sheets": ["Application"],
        },
        "rules": [{"id": "flag", "target": "policy.change", "value": {"literal": "Configured"}}],
    }))
    monkeypatch.setenv("DATA_RULEBOOK_DIR", str(tmp_path))
    monkeypatch.setattr(main, "generate_test_data", lambda **kw: [
        dict.fromkeys(kw["headers"], "model") for _ in range(kw["row_count_override"])
    ])
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, headers in (("Policy", ["Test Case No", "Transaction Type", "Policy Change"]),
                          ("Driver", ["Test Case #", "Transaction Type", "Driver Name"]),
                          ("Application", ["Test Case No", "Question"])):
        workbook.create_sheet(name).append(headers)
    buffer = BytesIO()
    workbook.save(buffer)
    client = TestClient(main.app)
    listing = client.get("/api/lobs")
    assert listing.status_code == 200
    assert listing.json() == [{"name": "Umbrella", "group": "Monoline", "detail_counts": True}]
    uploaded = client.post("/api/upload", files={"file": ("UMB-input 1.0.xlsx", buffer.getvalue())})
    assert uploaded.status_code == 200, uploaded.text
    assert uploaded.json()["lob_name"] == "Umbrella"
    session_id = uploaded.json()["session_id"]
    try:
        generated = client.post("/api/generate", json={
            "session_id": session_id, "row_count": 1, "driver_count": 2,
            "lob_selection": ["Umbrella"],
        })
        assert generated.status_code == 200, generated.text
        sheets = main.sessions[session_id]["generated_data_by_sheet"]
        assert [row["Test Case No"] for row in sheets["Policy"]["data"]] == ["TS-01-01", "TS-01-02"]
        assert [row["Test Case #"] for row in sheets["Driver"]["data"]] == [
            "TS-01-01-01", "TS-01-01-02", "TS-01-02-01", "TS-01-02-02",
        ]
        assert len(sheets["Application"]["data"]) == 1
        assert all(row["Policy Change"] == "Configured" for row in sheets["Policy"]["data"])
    finally:
        main.sessions.pop(session_id, None)


@pytest.mark.parametrize("op,expected,counts,should_apply", [
    ("eq", 4, (4, 2), True), ("ne", 4, (3, 2), True),
    ("in", [3, 4], (4, 2), True), ("not_in", [3, 4], (2, 2), True),
    ("gt", 3, (4, 2), True), ("gte", 4, (4, 2), True),
    ("lt", 4, (3, 2), True), ("lte", 4, (4, 2), True),
    ("gt", 4, (4, 2), False),
])
def test_count_conditions_apply_only_when_true(tmp_path, op, expected, counts, should_apply):
    book = load_rulebook(_book(tmp_path, [{
        "id": "count_condition", "target": "vehicle.coverage",
        "when": {"ref": "context.driver_count", "op": op, "value": expected},
        "value": {"literal": "configured"},
    }]))
    result = apply_rulebook(book, _data(), *counts)
    assert (result["Vehicle"]["data"][0]["Collision"] == "configured") is should_apply


def test_nested_condition_and_linked_policy_value(tmp_path):
    book = load_rulebook(_book(tmp_path, [{
        "id": "policy_copy", "target": "vehicle.note",
        "when": {"all": [
            {"any": [
                {"ref": "policy.transaction", "op": "eq", "value": "New Business"},
                {"ref": "policy.transaction", "op": "eq", "value": "Endorsement"},
            ]},
            {"not": {"ref": "context.driver_count", "op": "is_blank", "value": True}},
        ]},
        "value": {"ref": "policy.transaction"},
    }]))
    result = apply_rulebook(book, _data(), 2, 1)
    assert [row["Rule Note"] for row in result["Vehicle"]["data"]] == ["New Business", "Endorsement"]


def test_conflicting_assignment_and_missing_generated_field_fail(tmp_path):
    book = load_rulebook(_book(tmp_path, [
        {"id": "a", "target": "policy.change", "value": {"literal": "A"}},
        {"id": "b", "target": "policy.change", "value": {"literal": "B"}},
    ]))
    with pytest.raises(RulebookError, match="conflicting rules"):
        apply_rulebook(book, _data(), 1, 1)
    missing = _data()
    missing["Policy"]["unique_headers"] = ["Test Case No", "Transaction Type", "Policy Change"]
    missing["Policy"]["data"][0].pop("Policy Change")
    with pytest.raises(RulebookError, match="missing generated field"):
        apply_rulebook(book, missing, 1, 1)


def test_registry_rejects_duplicate_labels_and_ambiguous_filenames(tmp_path, monkeypatch):
    from app.rulebook.configured import available_rulebooks, rulebook_for_filename

    one = json.loads(_book(tmp_path, []).read_text())
    one["template"] = {"filename_prefixes": ["input"], "sheets": {}}
    one["ui"] = {"label": "Same"}
    (tmp_path / "mca.json").write_text(json.dumps(one))
    two = {**one, "lob": "OTHER"}
    (tmp_path / "other.json").write_text(json.dumps(two))
    monkeypatch.setenv("DATA_RULEBOOK_DIR", str(tmp_path))
    with pytest.raises(RulebookError, match="display labels"):
        available_rulebooks()
    two["ui"] = {"label": "Other"}
    (tmp_path / "other.json").write_text(json.dumps(two))
    with pytest.raises(RulebookError, match="multiple LOBs"):
        rulebook_for_filename("input.xlsx")


def test_rulebook_loader_rejects_malformed_values_and_template_mapping(tmp_path):
    path = _book(tmp_path, [])
    path.write_text("{")
    with pytest.raises(RulebookError, match="valid JSON"):
        load_rulebook(path)
    data = json.loads(_book(tmp_path, []).read_text())
    data["template"] = {"sheets": {"Policy": ["Test Case No"]}}
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match="field catalog"):
        load_rulebook(path)
    data.pop("template")
    data["rules"] = [{"id": "bad", "target": "policy.change", "value": {"literal": {"unsafe": 1}}}]
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match="scalar"):
        load_rulebook(path)


def test_configured_planner_rejects_details_without_policy_rows(tmp_path):
    from app.policies.configured_lob import ConfiguredLobHandler

    data = json.loads(_book(tmp_path, []).read_text())
    data["structure"] = {
        "transaction_paths": [["New Business", "Endorsement"]],
        "transaction_sheets": ["Policy"], "scenario_sheets": ["Application"],
        "detail_sheets": ["Vehicle"],
    }
    path = tmp_path / "mca.json"
    path.write_text(json.dumps(data))
    handler = ConfiguredLobHandler(load_rulebook(path))
    assert handler.detect_sheet_type("Unknown") == "unknown"
    assert handler.build_sheet_context("Vehicle", None, None, 3)[0] == 3
    source = [{"Other": "value"}]
    assert handler.post_process(source, "Unknown", "") == source
    assert handler.post_process(source, "Unknown", "")[0] is not source[0]
    with pytest.raises(RulebookError, match="needs Policy"):
        handler.post_process([{"Test Case": "bad"}], "Vehicle", "", {})


def test_detail_count_from_sizes_extra_detail_sheet_from_its_source_count(tmp_path):
    from app.policies.configured_lob import ConfiguredLobHandler

    data = json.loads(_book(tmp_path, []).read_text())
    data["structure"] = {
        "transaction_paths": [["New Business", "Endorsement"]],
        "transaction_sheets": ["Policy"], "scenario_sheets": ["Application"],
        "detail_sheets": ["Vehicle", "Premium screen"],
        "detail_count_from": {"Premium screen": "Vehicle"},
    }
    path = tmp_path / "mca.json"
    path.write_text(json.dumps(data))
    handler = ConfiguredLobHandler(load_rulebook(path), driver_count=1, vehicle_count=3)
    policy = handler.post_process([{"Test Case No": "x"} for _ in range(2)], "Policy", "")
    assert handler.detect_sheet_type("Premium screen") == "detail"
    assert handler.build_sheet_context("Premium screen", policy, None, 1)[0] == 6
    for invalid in ({"Premium screen": "Application"}, {"Vehicle": "Vehicle"}, {"Unlisted": "Vehicle"}):
        data["structure"]["detail_count_from"] = invalid
        path.write_text(json.dumps(data))
        with pytest.raises(RulebookError, match="detail_count_from"):
            load_rulebook(path)


def test_field_dropdown_format_and_conditional_required_checks(tmp_path):
    path = _book(tmp_path, [])
    data = json.loads(path.read_text())
    vehicle = next(field for field in data["fields"] if field["id"] == "vehicle.coverage")
    vehicle.update({
        "allowed_values": ["500", "1000"], "pattern": r"\d{3,4}",
        "required_when": {"all": [
            {"ref": "context.driver_count", "op": "eq", "value": 4},
            {"ref": "policy.transaction", "op": "eq", "value": "New Business"},
        ]},
    })
    path.write_text(json.dumps(data))
    book = load_rulebook(path)
    assert apply_rulebook(book, _data(), 4, 2)["Vehicle"]["data"][0]["Collision"] == "500"
    bad = _data()
    bad["Vehicle"]["data"][0]["Collision"] = "200"
    with pytest.raises(RulebookError, match="allowed options"):
        apply_rulebook(book, bad, 4, 2)
    bad["Vehicle"]["data"][0]["Collision"] = ""
    with pytest.raises(RulebookError, match="required field"):
        apply_rulebook(book, bad, 4, 2)
    assert apply_rulebook(book, bad, 3, 2)["Vehicle"]["data"][0]["Collision"] == ""
    bad["Vehicle"]["data"][0]["Collision"] = "50000"
    with pytest.raises(RulebookError, match="allowed options"):
        apply_rulebook(book, bad, 4, 2)
    vehicle["allowed_values"] = ["500", "50000"]
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match="invalid format"):
        apply_rulebook(load_rulebook(path), bad, 4, 2)


def test_lookup_table_derives_value_and_fails_on_unmapped_input(tmp_path):
    path = _book(tmp_path, [{
        "id": "transaction_flag", "target": "policy.change",
        "value": {"ref": "policy.transaction", "lookup": "transaction_flags"},
    }])
    data = json.loads(path.read_text())
    data["lookups"] = {"transaction_flags": {"New Business": "Yes", "Endorsement": "No"}}
    path.write_text(json.dumps(data))
    book = load_rulebook(path)
    assert [row["Policy Change"] for row in apply_rulebook(book, _data(), 1, 1)["Policy"]["data"]] == ["Yes", "No"]
    data["lookups"]["transaction_flags"].pop("Endorsement")
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match="no lookup value"):
        apply_rulebook(load_rulebook(path), _data(), 1, 1)


def test_snap_to_allowed_keeps_every_dropdown_cell_on_the_approved_list(tmp_path):
    from app.rulebook.configured import prompt_constraints, snap_to_allowed
    path = _book(tmp_path, [])
    data = json.loads(path.read_text())
    options = ["No Coverage", "200", "1,000", "$30/30 days"]
    vehicle = next(field for field in data["fields"] if field["id"] == "vehicle.coverage")
    vehicle.update({"allowed_values": options, "snap_to_allowed": True})
    path.write_text(json.dumps(data))
    book = load_rulebook(path)
    generated = _data()
    for row, value in zip(generated["Vehicle"]["data"], ("1000", "$9,999 deductible")):
        row["Collision"] = value
    result = apply_rulebook(book, generated, 1, 1)["Vehicle"]["data"]
    assert result[0]["Collision"] == "1,000"          # format variant -> canonical option
    assert result[1]["Collision"] in options          # unknown -> deterministic in-list pick
    assert apply_rulebook(book, generated, 1, 1)["Vehicle"]["data"][1]["Collision"] == result[1]["Collision"]
    assert snap_to_allowed("$30/30 DAYS", tuple(options), 0, "Collision") == "$30/30 days"
    assert snap_to_allowed("", tuple(options), 0, "Collision") == ""
    assert all(snap_to_allowed(snap_to_allowed(v, tuple(options), 3, "C"), tuple(options), 3, "C")
               == snap_to_allowed(v, tuple(options), 3, "C") for v in ("1000", "junk", "200"))
    assert snap_to_allowed("Y", ("Yes", "No"), 0, "Waiver") == "Yes"
    assert snap_to_allowed("false", ("Yes", "No"), 0, "Waiver") == "No"
    prompt = prompt_constraints(book, "Vehicle")
    assert '"Collision" must be exactly one of: No Coverage | 200 | 1,000 | $30/30 days' in prompt
    assert prompt_constraints(book, "Policy") == ""


def test_snap_to_allowed_requires_a_list(tmp_path):
    path = _book(tmp_path, [])
    data = json.loads(path.read_text())
    data["fields"][2]["snap_to_allowed"] = True
    path.write_text(json.dumps(data))
    with pytest.raises(RulebookError, match="snap_to_allowed"):
        load_rulebook(path)
