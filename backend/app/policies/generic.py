"""Generic fallback handler — preserves baseline main-branch behavior.

Used when the uploaded filename does not match any known policy type
(not IMS*, not PAP*). Applies only the universal effective/expiration
date policy that already exists in production main.
"""
from __future__ import annotations

import re
from typing import Any


def _normalise_header(header: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(header).lower())


def _column(row: dict[str, Any], *names: str) -> str | None:
    """Find a column by its normalised header, accommodating template wording."""
    wanted = {_normalise_header(name) for name in names}
    return next((key for key in row if _normalise_header(key) in wanted), None)


def _nh_license_number(index: int) -> str:
    """Return a clearly synthetic, NH-style 2-digit/3-letter/5-digit identifier.

    The value intentionally excludes an ``NH`` prefix: the state is already held
    in the separate licence-state field.  It is a test-data identifier, not a
    real DMV number.
    """
    serial = index + 1
    letters = ""
    value = serial - 1
    for _ in range(3):
        letters = chr(ord("A") + (value % 26)) + letters
        value //= 26
    return f"{serial % 100:02d}{letters}{10000 + (serial % 90000):05d}"


def enforce_nh_driver_fields(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Apply deterministic rules for flat NH personal-auto driver templates.

    LLMs supply the surrounding person and vehicle data, but these calculation
    and identifier fields are backend-owned to avoid drift between records.
    """
    for index, row in enumerate(rows):
        age_key = _column(row, "driver age", "drivers age")
        years_key = _column(row, "years license", "years licence")
        licence_state_key = _column(
            row, "drivers license state", "driver license state",
            "drivers licence state", "driver licence state",
        )
        licence_number_key = _column(
            row, "drivers license number", "driver license number",
            "drivers licence number", "driver licence number",
        )

        # The business rule is age-based rather than derived from the LLM's
        # Licence Date: a driver starts accumulating licence years at age 16.
        if age_key and years_key:
            try:
                age = int(float(str(row.get(age_key, "")).strip()))
            except (TypeError, ValueError):
                age = None
            if age is not None:
                row[years_key] = str(max(age - 16, 0))

        state = str(row.get(licence_state_key, "")).strip().upper() if licence_state_key else ""
        if state == "NH" and licence_number_key:
            row[licence_number_key] = _nh_license_number(index)

    return rows


class GenericHandler:
    policy_type = "GENERIC"

    def detect_sheet_type(self, sheet_name: str) -> str:
        return "unknown"

    def build_sheet_context(
        self,
        sheet_name: str,
        policy_data: list[dict[str, Any]] | None,
        driver_data: list[dict[str, Any]] | None,
        original_row_count: int,
        special_instruction: str = "",
    ) -> tuple[int, str]:
        return original_row_count, ""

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
        # Date enforcement already runs inside generate_test_data.  Flat NH
        # personal-auto templates additionally have deterministic driver fields.
        return enforce_nh_driver_fields(rows)
