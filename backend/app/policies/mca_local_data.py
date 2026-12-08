"""Apply private MCA records at the export boundary, after all model calls."""
from __future__ import annotations

from pathlib import Path
from datetime import date, datetime
import re
from typing import Any

from openpyxl import load_workbook

from .auto_policy import normalize


SOURCE_FILE = Path("MCA") / "MCA LIC, VIN NUM 1.xlsx"
REPOSITORY_ROOT = Path(__file__).resolve().parents[3]
_SOURCE_HEADERS = {
    "Policy": ("Name", "Address", "City", "State", "Zip Code"),
    "Driver": ("DRVNAM", "FSTNAM", "MIDNAM", "LSTNAM", "DTEBTH", "DRVAGE", "DRVSEX", "LICNUM", "LICSTE", "LICSUS"),
    "Veh": ("VEHID", "MODLYR", "PLATEN", "PLATET", "Make/Model", "Style", "LOCCTY", "LOCZIP", "BODTYP"),
}
_FIELD_MAP = {
    "Policy": {"Insured Name": "Name", "Street": "Address", "City": "City", "State": "State", "Zip code": "Zip Code"},
    "Driver": {
        "Full Name": "DRVNAM", "Driver First Name": "FSTNAM", "Driver Middle Name": "MIDNAM",
        "Driver Last Name": "LSTNAM", "Date of Birth (mmddyyyy)": "DTEBTH", "Age": "DRVAGE",
        "Gender": "DRVSEX", "License Number": "LICNUM", "License State": "LICSTE",
        "License Status": "LICSUS",
    },
    "Vehicle": {
        "VIN": "VEHID", "Plate #": "PLATEN", "Plate Type": "PLATET", "Year": "MODLYR",
        "Make/Model": "Make/Model", "Style": "Style", "Type": "BODTYP",
        "Town or State": "LOCCTY",
    },
}
# Output sheet -> private source sheet.
_SOURCE_SHEET = {"Policy": "Policy", "Driver": "Driver", "Vehicle": "Veh"}
_REQUIRED_SHEETS = ("Policy", "Driver", "Vehicle")
# The portal's RMV lookup accepts S-series licenses without errors (2026-11-10
# review), so those records are used first; a suspended license (LICSUS=Y) last.
_PREFERRED_LICENSE_PREFIX = "S"
_CASE_ID = re.compile(r"TS-(\d+)-\d+(?:-(\d+))?\Z")


class LocalAutoDataError(Exception):
    """A private source cannot safely fulfill the requested MCA export."""


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _source_text(field: str, value: Any) -> str:
    if value is None:
        return ""
    if field == "DTEBTH" and isinstance(value, (date, datetime)):
        return value.strftime("%m%d%Y")
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # Excel stores whole numbers (years, ZIPs, plates) as floats
    if field in {"Zip Code", "LOCZIP"} and isinstance(value, int) and not isinstance(value, bool):
        return f"{value:05d}"
    return _text(value)


def _complete(sheet: str, record: dict[str, str]) -> bool:
    required = {
        "Policy": ("Name", "Address", "City", "State", "Zip Code"),
        "Driver": ("DRVNAM", "FSTNAM", "LSTNAM", "DTEBTH", "DRVAGE", "DRVSEX", "LICNUM", "LICSTE", "LICSUS"),
        "Veh": ("VEHID", "MODLYR", "PLATEN", "PLATET", "Make/Model", "Style", "LOCCTY", "LOCZIP", "BODTYP"),
    }[sheet]
    if not all(record[key] for key in required):
        return False
    return sheet != "Veh" or (len(record["VEHID"]) == 17 and record["VEHID"].isalnum())


def _driver_preference(record: dict[str, str]) -> tuple[bool, bool]:
    return (not record["LICNUM"].upper().startswith(_PREFERRED_LICENSE_PREFIX), record["LICSUS"].upper() == "Y")


def _read_sources(root: Path) -> dict[str, tuple[dict[str, str], ...]]:
    if not root.is_absolute() or not root.is_dir():
        raise LocalAutoDataError("LOCAL_AUTO_DATA_DIR must be an existing absolute local directory")
    if root.resolve().is_relative_to(REPOSITORY_ROOT):
        raise LocalAutoDataError("LOCAL_AUTO_DATA_DIR must be outside the repository")
    source = root / SOURCE_FILE
    if not source.is_file() or not source.resolve().is_relative_to(root.resolve()):
        raise LocalAutoDataError("MCA local source workbook is unavailable")
    try:
        workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
        try:
            result = {}
            for sheet_name, required_headers in _SOURCE_HEADERS.items():
                if sheet_name not in workbook:
                    raise LocalAutoDataError(f"MCA source is missing the {sheet_name} sheet")
                rows = workbook[sheet_name].iter_rows(values_only=True)
                headers = tuple(_text(value) for value in next(rows, ()))
                if not set(required_headers).issubset(headers):
                    raise LocalAutoDataError(f"MCA source has invalid {sheet_name} headers")
                columns = {name: headers.index(name) for name in required_headers}
                records = (
                    {name: _source_text(name, row[index]) if index < len(row) else "" for name, index in columns.items()}
                    for row in rows
                )
                complete = [record for record in records if _complete(sheet_name, record)]
                if sheet_name == "Driver":
                    complete.sort(key=_driver_preference)  # stable: source order within each tier
                result[sheet_name] = tuple(complete)
            return result
        finally:
            workbook.close()
    except LocalAutoDataError:
        raise
    except Exception as exc:
        raise LocalAutoDataError("MCA local source workbook could not be read") from exc


def _position(row: dict[str, Any], sheet: str) -> tuple[int, int]:
    case_id = next((value for key, value in row.items() if normalize(key) in {"test case", "test case no"}), None)
    match = _CASE_ID.fullmatch(_text(case_id))
    if not match:
        raise LocalAutoDataError(f"MCA {sheet} row has no valid test case identifier")
    return int(match.group(1)), int(match.group(2) or 1)


def _record(records: tuple[dict[str, str], ...], index: int, sheet: str) -> dict[str, str]:
    if index < 0 or index >= len(records):
        raise LocalAutoDataError(f"MCA {sheet} source has too few complete records")
    return records[index]


def _rotated(records: tuple[dict[str, str], ...], index: int, start: int, needed: int, sheet: str) -> int:
    """``index`` moved ``start`` records on, wrapping, when the export fits in the source."""
    if needed > len(records):
        raise LocalAutoDataError(f"MCA {sheet} source has too few complete records")
    return (start + index) % len(records)


def apply_mca_local_data(
    generated: dict[str, dict[str, Any]], root: Path, vehicle_start: int = 0,
) -> tuple[dict[str, dict[str, Any]], dict[str, frozenset[str]]]:
    """Return copied export rows and the keys sourced from private Excel cells.

    No private value is placed in the generation session or passed to an LLM.
    The same source record is reused across a scenario's transactions. Vehicle
    records start at ``vehicle_start`` (wrapping round the source), so each
    export gets its own VINs (2026-12-08 call); one export never repeats a record.
    """
    for sheet in _REQUIRED_SHEETS:
        if sheet not in generated:
            raise LocalAutoDataError(f"MCA output is missing the {sheet} sheet")
    source = _read_sources(root)
    # Detail stride per source sheet, taken from its primary output sheet.
    strides = {
        _SOURCE_SHEET[sheet]: max((_position(row, sheet)[1] for row in generated[sheet]["data"]), default=1)
        for sheet in _REQUIRED_SHEETS
    }
    # Records one export uses per source sheet (highest test case x detail stride).
    needed = {
        _SOURCE_SHEET[sheet]: max((_position(row, sheet)[0] for row in generated[sheet]["data"]), default=0)
        * strides[_SOURCE_SHEET[sheet]]
        for sheet in _REQUIRED_SHEETS
    }
    result: dict[str, dict[str, Any]] = {}
    sourced: dict[str, frozenset[str]] = {}
    for sheet, entry in generated.items():
        if sheet not in _SOURCE_SHEET:
            result[sheet] = {**entry, "data": [dict(row) for row in entry["data"]]}
            continue
        source_sheet = _SOURCE_SHEET[sheet]
        details = strides[source_sheet]
        updated_rows = []
        changed_keys: set[str] = set()
        output_headers = set(entry["unique_headers"])
        for row in entry["data"]:
            scenario, detail = _position(row, sheet)
            index = scenario - 1 if source_sheet == "Policy" else (scenario - 1) * details + detail - 1
            if source_sheet == "Veh":
                index = _rotated(source[source_sheet], index, vehicle_start, needed[source_sheet], sheet)
            values = _record(source[source_sheet], index, sheet)
            updated = dict(row)
            for target, source_key in _FIELD_MAP[sheet].items():
                if target in output_headers:
                    updated[target] = values[source_key]
                    changed_keys.add(target)
            if sheet == "Vehicle":
                first_zip = next((entry["unique_headers"][i] for i, header in enumerate(entry["original_headers"]) if header == "Zip"), None)
                if first_zip in output_headers:
                    updated[first_zip] = values["LOCZIP"]
                    changed_keys.add(first_zip)
            updated_rows.append(updated)
        result[sheet] = {**entry, "data": updated_rows}
        sourced[sheet] = frozenset(changed_keys)
    return result, sourced
