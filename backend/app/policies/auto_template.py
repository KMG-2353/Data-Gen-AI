"""Preserve formula columns when an Auto Policy workbook is used as a template."""

from __future__ import annotations

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter


_STRUCTURAL_VALUES = frozenset({"yes", "no", "no coverage", "add", "edit", "delete"})


def extract_row_patterns(workbook, headers_by_sheet: dict[str, list[str]]) -> dict[str, list[dict[str, object]]]:
    """Capture populated example row shapes without retaining personal data."""
    patterns: dict[str, list[dict[str, object]]] = {}
    for sheet in workbook.worksheets:
        headers = headers_by_sheet.get(sheet.title)
        if not headers:
            continue
        examples: list[dict[str, object]] = []
        for cells in sheet.iter_rows(min_row=2, max_row=51):
            # Styled blank rows are common in rater workbooks.
            if not cells or not cells[0].value:
                continue
            present: list[str] = []
            structural: dict[str, str] = {}
            for header, cell in zip(headers, cells):
                value = cell.value
                if value is None or value == "":
                    continue
                present.append(header)
                if isinstance(value, str) and value.strip().casefold() in _STRUCTURAL_VALUES:
                    structural[header] = value.strip()
            examples.append({"present": present, "structural": structural})
        if examples:
            patterns[sheet.title] = examples
    return patterns


def apply_row_patterns(
    rows: list[dict[str, object]],
    sheet_name: str,
    patterns_by_sheet: dict[str, list[dict[str, object]]],
    scenario_count: int,
    transaction_count: int,
) -> list[dict[str, object]]:
    """Repeat example scenario shapes while keeping generated data values fresh."""
    patterns = patterns_by_sheet.get(sheet_name)
    if not patterns or scenario_count < 1 or transaction_count < 1:
        return rows
    rows_per_scenario = len(rows) // scenario_count
    if rows_per_scenario not in {1, transaction_count} or len(rows) % scenario_count:
        return rows
    example_scenarios = min(len(patterns) // rows_per_scenario, scenario_count)
    if example_scenarios < 1:
        return rows
    aligned: list[dict[str, object]] = []
    for index, row in enumerate(rows):
        scenario = index // rows_per_scenario
        step = index % rows_per_scenario
        pattern = patterns[(scenario % example_scenarios) * rows_per_scenario + step]
        present = set(pattern["present"])
        structural = pattern["structural"]
        aligned.append({
            key: structural.get(key, value) if key in present else ""
            for key, value in row.items()
        })
    return aligned


def extract_formula_templates(workbook, scan_rows: int = 50) -> dict[str, dict[int, dict[str, str]]]:
    """Keep the first formula per column without retaining uploaded row values."""
    formulas_by_sheet: dict[str, dict[int, dict[str, str]]] = {}
    for sheet in workbook.worksheets:
        formulas: dict[int, dict[str, str]] = {}
        for row in sheet.iter_rows(min_row=2, max_row=scan_rows + 1):
            for cell in row:
                if cell.data_type == "f" and cell.value and cell.column not in formulas:
                    formulas[cell.column] = {
                        "origin": cell.coordinate,
                        "formula": str(cell.value),
                    }
        if formulas:
            formulas_by_sheet[sheet.title] = formulas
    return formulas_by_sheet


def apply_formula_templates(workbook, formulas_by_sheet: dict) -> None:
    """Translate source formulas to every generated row in matching sheets."""
    for sheet_name, templates in formulas_by_sheet.items():
        if sheet_name not in workbook:
            continue
        sheet = workbook[sheet_name]
        for column, template in templates.items():
            for row_number in range(2, sheet.max_row + 1):
                destination = f"{get_column_letter(int(column))}{row_number}"
                sheet[destination] = Translator(
                    template["formula"], origin=template["origin"]
                ).translate_formula(destination)
