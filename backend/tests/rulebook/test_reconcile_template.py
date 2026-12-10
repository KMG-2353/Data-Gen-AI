"""reconcile_template: a new header revision updates the snapshot and keeps field IDs."""
import copy
import sys
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "scripts"))
from reconcile_template import read_headers, read_hidden_sheets, reconcile  # noqa: E402

BOOK = {
    "lob": "T", "version": "3",
    "template": {"filename_prefixes": ["T"], "sheets": {
        "Policy": ["Test Case No", "Agent", "Old Field"],
        "Cover": ["Test Case No", "Delete Coverage ", "Limit"],
        "Gone": ["Test Case No"],
    }},
    "fields": [
        {"id": "policy.test_case_no", "sheet": "Policy", "header": "Test Case No"},
        {"id": "policy.agent", "sheet": "Policy", "header": "Agent", "allowed_values": ["00130"]},
        {"id": "policy.old_field", "sheet": "Policy", "header": "Old Field"},
        {"id": "cover.test_case", "sheet": "Cover", "header": "Test Case No"},
        {"id": "cover.delete_coverage", "sheet": "Cover", "header": "Delete Coverage "},
        {"id": "cover.limit", "sheet": "Cover", "header": "Limit"},
        {"id": "gone.test_case_no", "sheet": "Gone", "header": "Test Case No"},
    ],
    "structure": {"transaction_paths": [["New Business"]], "transaction_sheets": ["Policy", "Cover"],
                  "scenario_sheets": ["Gone"], "detail_sheets": ["Gone2"],
                  "detail_count_from": {"Gone": "Vehicle"}},
    "rules": [
        {"id": "agent", "target": "policy.agent", "value": {"literal": "00130"}},
        {"id": "old", "target": "policy.old_field", "value": {"literal": "x"}},
    ],
    "carry_forward": [], "links": [],
}
NEW = {
    "Policy": ["Test Case No", "Agent", "Anticipated Eff Date(mmddyyyy)"],
    "Cover": ["Test Case No", "Delete Coverage"],
    "IRPM": ["Test Case No", "Credit"],
}


def test_new_revision_keeps_ids_drops_removed_fields_and_places_new_sheets():
    updated, report = reconcile(copy.deepcopy(BOOK), NEW, {}, {"IRPM": "transaction_sheets"})
    assert not report["blocking"]
    assert updated["version"] == "4"
    assert updated["template"]["sheets"] == NEW
    by_id = {f["id"]: f for f in updated["fields"]}
    assert by_id["policy.agent"]["allowed_values"] == ["00130"]                 # constraints survive
    assert by_id["cover.delete_coverage"]["header"] == "Delete Coverage"        # spacing-only rename keeps ID
    assert {"policy.anticipated_eff_date_mmddyyyy", "irpm.test_case_no", "irpm.credit"} <= set(by_id)
    assert not {"policy.old_field", "cover.limit", "gone.test_case_no"} & set(by_id)
    assert [r["id"] for r in updated["rules"]] == ["agent"]                     # rule on a dropped field goes
    assert "IRPM" in updated["structure"]["transaction_sheets"]
    assert "Gone" not in updated["structure"]["scenario_sheets"]
    assert updated["structure"]["detail_count_from"] == {}


def test_rule_reading_a_removed_field_and_unplaced_new_sheet_block_the_write():
    book = copy.deepcopy(BOOK)
    book["rules"].append({"id": "reads", "target": "policy.agent",
                          "when": {"ref": "cover.limit", "op": "is_blank", "value": True},
                          "value": {"literal": ""}})
    updated, report = reconcile(book, NEW, {}, {})
    assert any("rule reads" in item for item in report["blocking"])
    assert any("IRPM" in item for item in report["blocking"])
    assert updated["version"] == "3"


def test_declared_rename_keeps_the_field_id():
    new = {**NEW, "Cover": ["Test Case No", "Delete Coverage", "Coverage Limit"]}
    updated, report = reconcile(copy.deepcopy(BOOK), new, {("Cover", "Limit"): "Coverage Limit"},
                                {"IRPM": "none"})
    assert {"sheet": "Cover", "from": "Limit", "to": "Coverage Limit", "id": "cover.limit"} in report["renamed"]
    assert any(f["id"] == "cover.limit" and f["header"] == "Coverage Limit" for f in updated["fields"])


def test_read_headers_keeps_exact_header_text(tmp_path):
    workbook = Workbook()
    workbook.active.title = "Policy"
    workbook.active.append(["Test Case No", "Residential ", None, "Agent"])
    workbook.active.append(["sample", "data", "ignored", "x"])
    workbook.create_sheet("Lists")                                              # no row-1 headers
    path = tmp_path / "t.xlsx"
    workbook.save(path)
    assert read_headers(path) == {"Policy": ["Test Case No", "Residential ", "Agent"]}


def test_sheet_group_moves_an_existing_sheet_and_count_from_sizes_it():
    book = copy.deepcopy(BOOK)
    book["structure"]["detail_sheets"] = ["Driver", "Vehicle"]
    new = {**NEW, "Driver": ["Test Case No"], "Vehicle": ["Test Case No"]}
    updated, report = reconcile(book, new, {}, {"Cover": "detail_sheets", "IRPM": "detail_sheets"},
                                {"IRPM": "Vehicle"})
    structure = updated["structure"]
    assert "Cover" in structure["detail_sheets"] and "Cover" not in structure["transaction_sheets"]
    assert structure["detail_count_from"] == {"IRPM": "Vehicle"}
    assert "Cover: transaction_sheets -> detail_sheets" in report["regrouped"]


def test_hidden_sheets_follow_the_workbook_and_drop_with_their_sheet(tmp_path):
    book = copy.deepcopy(BOOK)
    book["template"]["hidden_sheets"] = ["Gone", "Cover"]
    updated, report = reconcile(book, NEW, {}, {"IRPM": "transaction_sheets"}, None, ["IRPM", "Cover"])
    assert updated["template"]["hidden_sheets"] == ["Cover", "IRPM"]           # template order; Gone removed
    assert report["visibility_changed"] == []                                   # IRPM is new, Cover unchanged
    shown, report = reconcile(copy.deepcopy(updated), NEW, {}, {}, None, [])
    assert "hidden_sheets" not in shown["template"]
    assert sorted(report["visibility_changed"]) == ["Cover: hidden -> visible", "IRPM: hidden -> visible"]
    kept, _ = reconcile(copy.deepcopy(updated), NEW, {}, {})                    # no workbook state: keep
    assert kept["template"]["hidden_sheets"] == ["Cover", "IRPM"]

    workbook = Workbook()
    workbook.active.title = "Shown"
    workbook.create_sheet("Secret").sheet_state = "hidden"
    path = tmp_path / "t.xlsx"
    workbook.save(path)
    assert read_hidden_sheets(path) == ["Secret"]


def test_allocation_or_at_most_on_a_removed_field_blocks_the_write():
    # v25 (2026-12-08): allocations and at_most caps name fields too.
    book = copy.deepcopy(BOOK)
    book["fields"][1]["at_most"] = "policy.old_field"
    book["allocations"] = [{"id": "split", "total": "cover.delete_coverage", "range": [-10, 0],
                            "negative": [{"field": "cover.limit", "max": 10}]}]
    _, report = reconcile(book, NEW, {}, {"IRPM": "transaction_sheets"})
    assert any("at_most names removed field policy.old_field" in item for item in report["blocking"])
    assert any(item.startswith("allocation ") and "cover.limit" in item for item in report["blocking"])


def test_a_change_marker_or_count_label_on_a_removed_field_blocks_the_write():
    # v27 (2026-12-09): change_markers watch fields and detail_count_label names its label fields.
    book = copy.deepcopy(BOOK)
    book["change_markers"] = [{"field": "cover.delete_coverage", "watch": ["cover.limit"],
                               "first": "Add", "changed": "Edit"}]
    book.setdefault("structure", {})["detail_count_label"] = {"fields": ["policy.old_field"],
                                                              "parts": [["Driver", "Driver"]]}
    _, report = reconcile(book, NEW, {}, {"IRPM": "transaction_sheets"})
    assert any(item.startswith("change_marker ") and "cover.limit" in item for item in report["blocking"])
    assert any("detail_count_label uses removed ['policy.old_field']" in item for item in report["blocking"])
