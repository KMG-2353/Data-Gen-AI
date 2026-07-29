"""Monoline Personal Auto (MPA) rules for the flat sample-header workbook.

VINs do not encode a registration state.  The frontend state selection controls
the policyholder state fields; vehicle identity is kept internally consistent by
selecting a cleanly decoded VIN record and writing its matching make/model/year.
An explicit VIN in the special instructions takes precedence.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any
from urllib.parse import quote

import requests
from app.rulebook.primitives import US_STATES_DC, find_col


@dataclass(frozen=True)
class VehicleRecord:
    vin: str
    make_model: str
    model_year: int


# Clean VINs verified against NHTSA vPIC.  Keeping a local base catalog makes
# normal generation deterministic and avoids a network dependency per row.
_VEHICLES: tuple[VehicleRecord, ...] = (
    VehicleRecord("2T1BU40E09C096800", "TOYOTA COROLLA", 2009),
    VehicleRecord("1FAHP3FN2AW144804", "FORD FOCUS", 2010),
    VehicleRecord("5YJ3E1EB9NF256001", "TESLA MODEL 3", 2022),
    VehicleRecord("JF2SKAAC6MH498991", "SUBARU FORESTER", 2021),
    VehicleRecord("1C4GJXAG2LW143520", "JEEP WRANGLER", 2020),
)
_VEHICLES_BY_VIN = {record.vin: record for record in _VEHICLES}
_VIN_RE = re.compile(
    r"\bVIN(?:\s+(?:number|no\.?))?\s*(?:=|:|-|is|should\s+be)?\s*"
    r"([A-HJ-NPR-Z0-9]{17})\b",
    re.IGNORECASE,
)
_STATES_RE = re.compile(
    r"\bstates?\s*:\s*([A-Z]{2}(?:\s*,\s*[A-Z]{2})*)",
    re.IGNORECASE,
)


def _selected_states(special_instruction: str) -> list[str]:
    matches = _STATES_RE.findall(special_instruction or "")
    if not matches:
        return []
    states = [state.strip().upper() for state in matches[-1].split(",")]
    allowed = set(US_STATES_DC)
    return [state for state in states if state in allowed]


def _special_vins(special_instruction: str) -> list[str]:
    return [match.upper() for match in _VIN_RE.findall(special_instruction or "")]


def _vehicle_for_vin(vin: str) -> VehicleRecord:
    vehicle = _VEHICLES_BY_VIN.get(vin)
    if vehicle:
        return vehicle

    url = (
        "https://vpic.nhtsa.dot.gov/api/vehicles/DecodeVinValues/"
        f"{quote(vin)}?format=json"
    )
    response = requests.get(url, timeout=8)
    response.raise_for_status()
    payload = response.json()

    results = payload.get("Results") or []
    decoded = results[0] if results else {}
    if str(decoded.get("ErrorCode", "")).strip() != "0":
        detail = decoded.get("ErrorText") or "VIN did not decode cleanly"
        raise ValueError(f"Invalid VIN '{vin}': {detail}")

    make = str(decoded.get("Make") or "").strip()
    model = str(decoded.get("Model") or "").strip()
    year = str(decoded.get("ModelYear") or "").strip()
    if not make or not model or not year.isdigit():
        raise ValueError(f"VIN '{vin}' did not return make, model, and model year")

    return VehicleRecord(vin, f"{make} {model}".upper(), int(year))


def enforce_personal_auto_vehicle_fields(
    rows: list[dict[str, Any]],
    special_instruction: str,
) -> list[dict[str, Any]]:
    """Link VIN, make/model, and model year for any personal-auto upload."""
    if not rows:
        return rows

    states = _selected_states(special_instruction)
    explicit_vins = _special_vins(special_instruction)
    explicit_records = [_vehicle_for_vin(vin) for vin in explicit_vins]

    for index, row in enumerate(rows):
        vin_key = find_col(row, "vin")
        if not vin_key:
            continue

        state_key = find_col(row, "ph1 state")
        if states:
            state = states[index % len(states)]
            dl_state_key = find_col(row, "ph1 dl state")
            if state_key:
                row[state_key] = state
            if dl_state_key:
                row[dl_state_key] = state
        else:
            state = str(row.get(state_key, "") if state_key else "").strip().upper()

        if explicit_records:
            vehicle = explicit_records[index % len(explicit_records)]
        else:
            state_seed = sum(ord(character) for character in state)
            vehicle = _VEHICLES[(state_seed + index) % len(_VEHICLES)]

        make_model_key = find_col(row, "make", "model")
        model_year_key = find_col(row, "model", "year")
        row[vin_key] = vehicle.vin
        if make_model_key:
            row[make_model_key] = vehicle.make_model
        if model_year_key:
            row[model_year_key] = vehicle.model_year

    return rows


class MpaHandler:
    policy_type = "MPA"

    def detect_sheet_type(self, sheet_name: str) -> str:
        return "policy"

    def build_sheet_context(
        self,
        sheet_name: str,
        policy_data: list[dict[str, Any]] | None,
        driver_data: list[dict[str, Any]] | None,
        original_row_count: int,
        special_instruction: str = "",
    ) -> tuple[int, str]:
        return original_row_count, (
            "MPA VEHICLE RULES: VIN, Make Model, and Model Year are one linked "
            "vehicle record. An explicit VIN in USER SPECIAL INSTRUCTIONS wins. "
            "The backend will validate and normalize these fields."
        )

    def pre_generate(
        self,
        sheet_name: str,
        unique_headers: list[str],
        policy_data: list[dict[str, Any]] | None,
        driver_data: list[dict[str, Any]] | None,
        vehicle_data: list[dict[str, Any]] | None,
        previous_sheets_data: dict[str, list[dict[str, Any]]] | None = None,
    ) -> list[dict[str, Any]] | None:
        return None

    def post_process(
        self,
        rows: list[dict[str, Any]],
        sheet_name: str,
        special_instruction: str,
        previous_sheets_data: dict[str, list[dict[str, Any]]] | None = None,
    ) -> list[dict[str, Any]]:
        return enforce_personal_auto_vehicle_fields(rows, special_instruction)
