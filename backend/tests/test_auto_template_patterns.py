"""Sample rows guide Auto Policy structure without copying personal data."""

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl import load_workbook
from io import BytesIO

from app.policies.auto_template import apply_row_patterns, extract_row_patterns


def test_example_shapes_cycle_by_scenario_and_do_not_copy_personal_data():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Policy"
    headers = ["Test Case No", "Transaction Type", "Insured Name", "Hired Vehicle Coverage?"]
    sheet.append(headers)
    sheet.append(["TS-01-01", "New Business", "PRIVATE PERSON", "Yes"])
    sheet.append(["TS-01-02", "Endorsement", "PRIVATE PERSON", None])
    sheet.append(["TS-02-01", "New Business", "OTHER PRIVATE PERSON", None])
    sheet.append(["TS-02-02", "Endorsement", "OTHER PRIVATE PERSON", "No"])
    patterns = extract_row_patterns(workbook, {"Policy": headers})

    assert "PRIVATE PERSON" not in str(patterns)
    rows = [
        {"Test Case No": f"TS-{i // 2 + 1:02d}-{i % 2 + 1:02d}",
         "Transaction Type": "generated", "Insured Name": f"Fresh {i}",
         "Hired Vehicle Coverage?": "generated"}
        for i in range(6)
    ]
    result = apply_row_patterns(rows, "Policy", patterns, scenario_count=3, transaction_count=2)

    assert [row["Insured Name"] for row in result] == [f"Fresh {i}" for i in range(6)]
    assert [row["Hired Vehicle Coverage?"] for row in result] == ["Yes", "", "", "No", "Yes", ""]


def test_blank_styled_rows_are_ignored_and_detail_expansion_is_not_misaligned():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Driver"
    sheet.append(["Test Case #", "Transaction", "Name"])
    sheet.append(["TS-01-01-01", "Add", "PRIVATE PERSON"])
    sheet.cell(50, 3).font = Font(bold=True)
    patterns = extract_row_patterns(workbook, {"Driver": ["Test Case #", "Transaction", "Name"]})
    assert len(patterns["Driver"]) == 1
    rows = [{"Test Case #": "generated", "Transaction": "generated", "Name": "Fresh"} for _ in range(8)]
    assert apply_row_patterns(rows, "Driver", patterns, scenario_count=1, transaction_count=4) == rows


def test_read_only_sheet_without_recorded_dimensions_is_supported():
    workbook = Workbook()
    workbook.active.title = "Policy"
    workbook.active.append(["Test Case No", "Transaction Type"])
    content = BytesIO()
    workbook.save(content)
    content.seek(0)
    read_only = load_workbook(content, read_only=True)
    read_only.active.reset_dimensions()
    assert read_only.active.max_row is None
    assert extract_row_patterns(read_only, {"Policy": ["Test Case No", "Transaction Type"]}) == {}
    read_only.close()
