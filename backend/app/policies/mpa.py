"""Monoline Personal Auto (MPA) rules for the flat sample-header workbook.

VINs do not encode a registration state.  The frontend state selection controls
the policyholder state fields; vehicle identity is kept internally consistent by
selecting a cleanly decoded VIN record and writing its matching make/model/year.
An explicit VIN in the special instructions takes precedence.
"""
from __future__ import annotations

import re
import secrets
from dataclasses import dataclass
from typing import Any
from urllib.parse import quote

import requests
from app.rulebook.primitives import US_STATES_DC, find_col


@dataclass(frozen=True)
class VehicleRecord:
    vin: str
    make: str
    model: str
    model_year: int

    @property
    def make_model(self) -> str:
        return f"{self.make} {self.model}"


@dataclass(frozen=True)
class AddressRecord:
    house_number: str
    street: str
    apartment: str
    city: str
    state: str
    zip_code: str


# Clean VINs verified against NHTSA vPIC. Keeping a local catalog makes normal
# generation deterministic and avoids a network dependency per row. Every entry
# was decoded with vPIC's DecodeVinValues endpoint (ErrorCode 0) on 2026-07-31.
_VEHICLES: tuple[VehicleRecord, ...] = (
    VehicleRecord("2T1BU40E09C096800", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40EX9C700000", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E19C700001", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E39C700002", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E59C700003", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E79C700004", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E99C700005", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E09C700006", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E29C700007", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("2T1BU40E49C700008", "TOYOTA", "COROLLA", 2009),
    VehicleRecord("1FAHP3FN2AW144804", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FNXAW710000", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN1AW710001", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN3AW710002", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN5AW710003", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN7AW710004", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN9AW710005", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN0AW710006", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN2AW710007", "FORD", "FOCUS", 2010),
    VehicleRecord("1FAHP3FN4AW710008", "FORD", "FOCUS", 2010),
    VehicleRecord("5YJ3E1EB9NF256001", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB5NF720000", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB7NF720001", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB9NF720002", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB0NF720003", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB2NF720004", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB4NF720005", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB6NF720006", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EB8NF720007", "TESLA", "MODEL 3", 2022),
    VehicleRecord("5YJ3E1EBXNF720008", "TESLA", "MODEL 3", 2022),
    VehicleRecord("JF2SKAAC6MH498991", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC7MH730000", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC9MH730001", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC0MH730002", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC2MH730003", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC4MH730004", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC6MH730005", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC8MH730006", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAACXMH730007", "SUBARU", "FORESTER", 2021),
    VehicleRecord("JF2SKAAC1MH730008", "SUBARU", "FORESTER", 2021),
    VehicleRecord("1C4GJXAG2LW143520", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG3LW740000", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG5LW740001", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG7LW740002", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG9LW740003", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG0LW740004", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG2LW740005", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG4LW740006", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG6LW740007", "JEEP", "WRANGLER", 2020),
    VehicleRecord("1C4GJXAG8LW740008", "JEEP", "WRANGLER", 2020),
)
_VEHICLES_BY_VIN = {record.vin: record for record in _VEHICLES}

# Public civic addresses matched exactly by the US Census Geocoder's current
# public address-range benchmark on 2026-08-03. Apartments remain blank because
# inventing unit numbers would make otherwise verified addresses inaccurate.
_NH_ADDRESSES: tuple[AddressRecord, ...] = (
    AddressRecord("107", "N Main St", "", "Concord", "NH", "03301"),
    AddressRecord("229", "Main St", "", "Nashua", "NH", "03060"),
    AddressRecord("1", "Junkins Ave", "", "Portsmouth", "NH", "03801"),
    AddressRecord("288", "Central Ave", "", "Dover", "NH", "03820"),
    AddressRecord("3", "Washington St", "", "Keene", "NH", "03431"),
    AddressRecord("45", "Beacon St E", "", "Laconia", "NH", "03246"),
    AddressRecord("51", "N Park St", "", "Lebanon", "NH", "03766"),
    AddressRecord("31", "Wakefield St", "", "Rochester", "NH", "03867"),
    AddressRecord("12", "School St", "", "Hanover", "NH", "03755"),
    AddressRecord("10", "Front St", "", "Exeter", "NH", "03833"),
)
_MA_ADDRESSES: tuple[AddressRecord, ...] = (
    AddressRecord("795", "Massachusetts Ave", "", "Cambridge", "MA", "02139"),
    AddressRecord("93", "Highland Ave", "", "Somerville", "MA", "02143"),
    AddressRecord("455", "Main St", "", "Worcester", "MA", "01608"),
    AddressRecord("375", "Merrimack St", "", "Lowell", "MA", "01852"),
    AddressRecord("36", "Court St", "", "Springfield", "MA", "01103"),
    AddressRecord("1305", "Hancock St", "", "Quincy", "MA", "02169"),
    AddressRecord("70", "Allen St", "", "Pittsfield", "MA", "01201"),
    AddressRecord("4", "Summer St", "", "Haverhill", "MA", "01830"),
    AddressRecord("59", "Court St", "", "Westfield", "MA", "01085"),
    AddressRecord("191", "Cabot St", "", "Beverly", "MA", "01915"),
)
_VERIFIED_ADDRESSES_BY_STATE = {
    "NH": _NH_ADDRESSES,
    "MA": _MA_ADDRESSES,
}

# The catalog is deliberately grouped by vehicle identity so each model has
# multiple valid VINs available.  Generation walks *across* those groups before
# using another VIN for the same model; otherwise a short export is a run of
# indistinguishable Corollas/Foci/etc. simply because of catalog ordering.
_VEHICLE_GROUPS: tuple[tuple[VehicleRecord, ...], ...] = tuple(
    tuple(record for record in _VEHICLES if (
        record.make,
        record.model,
        record.model_year,
    ) == identity)
    for identity in dict.fromkeys(
        (record.make, record.model, record.model_year) for record in _VEHICLES
    )
)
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

    return VehicleRecord(vin, make.upper(), model.upper(), int(year))


def _standalone_model_col(row: dict[str, Any]) -> str | None:
    """Return a Model-only column, never the related Model Year column."""
    for key in row:
        normalized = re.sub(r"[^a-z0-9]+", " ", key.lower()).strip()
        if normalized in {"model", "vehicle model"}:
            return key
    return None


def _normalise_header(header: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", header.lower())


def _column_with_header(row: dict[str, Any], *headers: str) -> str | None:
    wanted = {_normalise_header(header) for header in headers}
    return next((key for key in row if _normalise_header(key) in wanted), None)


def _generated_vehicle(index: int) -> VehicleRecord:
    """Return a distinct model first, then the next VIN for that model."""
    group_count = len(_VEHICLE_GROUPS)
    group = _VEHICLE_GROUPS[index % group_count]
    return group[(index // group_count) % len(group)]


def _nh_license_number(index: int) -> str:
    """Return a synthetic New Hampshire license number in the rater format."""
    serial = index + 1
    letters = ""
    value = serial - 1
    for _ in range(3):
        letters = chr(ord("A") + (value % 26)) + letters
        value //= 26
    return f"{serial % 100:02d}{letters}{10000 + (serial % 90000):05d}"


def _enforce_personal_auto_state_fields(row: dict[str, Any], index: int) -> None:
    state_key = _column_with_header(
        row,
        "Ph1 DL State",
        "Drivers License State",
        "Driver License State",
        "Drivers Licence State",
        "Driver Licence State",
    )
    policy_state_key = _column_with_header(row, "Ph1 State", "State")
    driver_state = str(row.get(state_key, "")).strip().upper() if state_key else ""
    policy_state = (
        str(row.get(policy_state_key, "")).strip().upper()
        if policy_state_key
        else ""
    )
    if "NH" in {driver_state, policy_state}:
        license_key = _column_with_header(
            row,
            "Ph1 DL Number",
            "Drivers License Number",
            "Driver License Number",
            "Drivers Licence Number",
            "Driver Licence Number",
        )
        zip4_key = _column_with_header(row, "Ph1 Zip4", "Zip4", "Zip + 4")
        if license_key:
            row[license_key] = _nh_license_number(index)
        if zip4_key:
            row[zip4_key] = f"{secrets.randbelow(10000):04d}"

    address_state = policy_state or driver_state
    address_pool = _VERIFIED_ADDRESSES_BY_STATE.get(address_state)
    if not address_pool:
        return

    address = address_pool[index % len(address_pool)]
    address_fields = (
        (
            _column_with_header(row, "Ph1 House Number", "House Number"),
            address.house_number,
        ),
        (
            _column_with_header(row, "Ph1 Street Address", "Street Address"),
            address.street,
        ),
        (
            _column_with_header(row, "Ph1 Apartment", "Apartment"),
            address.apartment,
        ),
        (_column_with_header(row, "Ph1 City", "City"), address.city),
        (_column_with_header(row, "Ph1 State", "State"), address.state),
        (_column_with_header(row, "Ph1 Zip", "Zip"), address.zip_code),
    )
    for key, value in address_fields:
        if key:
            row[key] = value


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

        # MPA's original headers use ``Ph1 State``; customer flat files often
        # use simply ``State``.  Exact normalized matches prevent the driver's
        # license-state column from being mistaken for the policy state.
        state_key = _column_with_header(row, "Ph1 State", "State")
        if states:
            state = states[index % len(states)]
            dl_state_key = _column_with_header(
                row,
                "Ph1 DL State",
                "Drivers License State",
                "Driver License State",
                "Drivers Licence State",
                "Driver Licence State",
            )
            if state_key:
                row[state_key] = state
            if dl_state_key:
                row[dl_state_key] = state
        _enforce_personal_auto_state_fields(row, index)
        if explicit_records:
            vehicle = explicit_records[index % len(explicit_records)]
        else:
            vehicle = _generated_vehicle(index)

        make_model_key = find_col(row, "make", "model")
        model_key = _standalone_model_col(row)
        model_year_key = find_col(row, "model", "year")
        row[vin_key] = vehicle.vin
        if make_model_key:
            row[make_model_key] = vehicle.make_model
        if model_key:
            row[model_key] = vehicle.model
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
