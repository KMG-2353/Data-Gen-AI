"""Coverage for the SPG CPGL (Commercial Package — Property + GL) handler.

CPGL is a 10-sheet commercial workbook. These tests pin the deterministic
guarantees the handler makes on top of the LLM's open-field output:

  * detection routes the blank template + filename to CPGL;
  * Policy Info fans Type of Entity / toggles / TRIA / Same-as-Insured across
    their dropdowns, restricts Binding State to the eligible footprint, caps the
    UW credits / commission, and stamps sequential Test IDs;
  * child schedules are guaranteed multi-row per insured from the Policy roster;
  * per-policy question sheets collapse to exactly one row per insured;
  * loss history gates no-loss rows and keeps Loss Year in the past 3 years;
  * Vacant / Builder's Risk buildings get the minimum $2,500 deductible;
  * the SPG variety pass keeps every risk/address state inside the footprint.
"""
import os
import random
from collections import Counter

import openpyxl
import pytest

from app.llm_service import detect_policy_type_from_headers, detect_policy_type
from app.policies import get_handler
from app.policies.spg_cpgl import (
    CpglHandler, _CPGL_ENTITY_TYPES, CPGL_BINDING_STATES, _TRIA_TYPES,
)
from app.rulebook.variety import enforce_variety_fields
from app.rulebook.primitives import is_us_state, parse_date as _parse_date


@pytest.fixture(autouse=True)
def _seed():
    random.seed(20260707)


_BLANK_DIR = os.path.join(
    os.path.dirname(__file__), "..", "..", "Rater Files", "Blank Templates"
)


def _headers_by_sheet(filename: str) -> dict:
    wb = openpyxl.load_workbook(os.path.join(_BLANK_DIR, filename), read_only=True)
    out = {}
    for sn in wb.sheetnames:
        ws = wb[sn]
        for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
            cells = [str(c).strip() for c in row if c not in (None, "")]
            if len(cells) >= 2:
                out[sn] = cells
                break
    wb.close()
    return out


# ---------------------------------------------------------------------------
# Detection + registration
# ---------------------------------------------------------------------------

def test_cpgl_detected_from_headers():
    assert detect_policy_type_from_headers(
        _headers_by_sheet("SPG_CPGL_Sample_Headers.xlsx")) == "CPGL"


def test_cpgl_detected_from_filename():
    assert detect_policy_type("SPG_CPGL_Rater_v1_2_.xlsx") == "CPGL"


def test_cpgl_handler_registered():
    assert get_handler("CPGL").policy_type == "CPGL"


def test_cpgl_sheet_types():
    h = CpglHandler()
    m = {sn: h.detect_sheet_type(sn)
         for sn in _headers_by_sheet("SPG_CPGL_Sample_Headers.xlsx")}
    assert m["01_Policy_Info"] == "policy"
    assert m["02_CP_Locations"] == "locations"
    assert m["03_CP_Buildings"] == "buildings"
    assert m["04_GL_ClassCodes"] == "gl_classcodes"
    assert m["05_GL_VacantQ"] == "gl_vacantq"
    assert m["06_GL_AddlInsureds"] == "addl_insureds"
    assert m["07_LossHistory"] == "loss_history"
    assert m["08_CP_OptCoverages"] == "opt_coverages"
    assert m["09_CP_OccupancyQ"] == "occupancy_q"
    assert m["10_CP_LossPayees"] == "loss_payees"


# ---------------------------------------------------------------------------
# Policy Info: dropdown variety + caps + Test IDs
# ---------------------------------------------------------------------------

def test_cpgl_policy_variety_and_ids():
    h = CpglHandler()
    rows = [{"Test ID": "x", "Type of Entity": "Corporation", "Binding State": "VA",
             "GL Package Toggle": "Yes", "CEB Toggle (Equipment Breakdown)": "Yes",
             "TRIA Type": "garbage", "Same as Insured?": "Yes",
             "Effective Date": "", "Quote Date": ""} for _ in range(8)]
    out = h.post_process(rows, "01_Policy_Info", "")

    assert {r["Type of Entity"] for r in out} <= set(_CPGL_ENTITY_TYPES)
    assert len({r["Type of Entity"] for r in out}) >= 5
    assert {r["Binding State"] for r in out} <= set(CPGL_BINDING_STATES)
    assert {r["GL Package Toggle"] for r in out} == {"Yes", "No"}
    assert {r["CEB Toggle (Equipment Breakdown)"] for r in out} == {"Yes", "No"}
    assert {r["Same as Insured?"] for r in out} == {"Yes", "No"}
    assert all(r["TRIA Type"] in _TRIA_TYPES for r in out)  # invalid snapped out
    assert [r["Test ID"] for r in out] == [f"TS-{i:03d}" for i in range(1, 9)]


@pytest.mark.parametrize("frag,inp,expected", [
    ("UW Credit % (CP)", "40%", "25%"),
    ("UW Credit % (GL)", "35%", "20%"),
    ("Agent Commission %", "5%", "10%"),
    ("Agent Commission %", "30%", "20%"),
])
def test_cpgl_percent_caps(frag, inp, expected):
    h = CpglHandler()
    out = h.post_process(
        [{"Test ID": "x", frag: inp, "Effective Date": "", "Quote Date": ""}],
        "01_Policy_Info", "")
    assert out[0][frag] == expected


def test_cpgl_percent_in_range_untouched():
    h = CpglHandler()
    out = h.post_process(
        [{"Test ID": "x", "UW Credit % (CP)": "15%", "Agent Commission %": "15%",
          "Effective Date": "", "Quote Date": ""}], "01_Policy_Info", "")
    assert out[0]["UW Credit % (CP)"] == "15%"
    assert out[0]["Agent Commission %"] == "15%"


def test_cpgl_dates_pinned():
    import datetime as dt
    from app.rulebook.primitives import format_date_slash
    h = CpglHandler()
    out = h.post_process(
        [{"Test ID": "x", "Effective Date": "01/01/2020", "Expiration Date": "",
          "Quote Date": "01/01/2020"}], "01_Policy_Info", "")
    today = dt.date.today()
    assert _parse_date(out[0]["Quote Date"]) == today
    assert _parse_date(out[0]["Effective Date"]) == today          # clamped up
    assert _parse_date(out[0]["Expiration Date"]) == today.replace(year=today.year + 1)


# ---------------------------------------------------------------------------
# Child schedules: roster-anchored multiplicity
# ---------------------------------------------------------------------------

def _roster(n):
    return {"01_Policy_Info": [{"Test ID": f"TS-{i:03d}", "Effective Date": "05/27/2026"}
                               for i in range(1, n + 1)]}


@pytest.mark.parametrize("sheet", [
    "02_CP_Locations", "03_CP_Buildings", "04_GL_ClassCodes", "06_GL_AddlInsureds",
])
def test_cpgl_child_schedules_cover_every_insured(sheet):
    # LLM emits a single row for the first Test ID only; every roster insured must
    # still receive a schedule.
    h = CpglHandler()
    rows = [{"Test ID": "TS-001", "State": "VA", "City": "Richmond", "ZIP": "23219"}]
    out = h.post_process(rows, sheet, "", _roster(5))
    assert set(r["Test ID"] for r in out) == {f"TS-{i:03d}" for i in range(1, 6)}
    counts = Counter(r["Test ID"] for r in out)
    assert all(c >= 1 for c in counts.values())


def test_cpgl_classcodes_capped_at_8():
    h = CpglHandler()
    rows = [{"Test ID": "TS-001", "Class Code": str(i)} for i in range(30)]
    out = h.post_process(rows, "04_GL_ClassCodes", "", _roster(1))
    assert len(out) <= 8


@pytest.mark.parametrize("sheet", ["05_GL_VacantQ", "08_CP_OptCoverages", "09_CP_OccupancyQ"])
def test_cpgl_per_policy_sheets_one_row_each(sheet):
    h = CpglHandler()
    rows = [{"Test ID": "TS-001", "BI Limit ($)": "100000"}]
    out = h.post_process(rows, sheet, "", _roster(4))
    counts = Counter(r["Test ID"] for r in out)
    assert set(counts.values()) == {1}                       # exactly one per insured
    assert set(counts) == {f"TS-{i:03d}" for i in range(1, 5)}


# ---------------------------------------------------------------------------
# Loss history gating + Loss Year window
# ---------------------------------------------------------------------------

def test_cpgl_loss_history_gating_and_year():
    h = CpglHandler()
    prev = {"01_Policy_Info": [{"Test ID": "TS-001", "Effective Date": "05/27/2026"},
                               {"Test ID": "TS-002", "Effective Date": "05/27/2026"}]}
    rows = [
        {"Test ID": "TS-001", "Any Losses in the Past 3 Years?": "Yes",
         "Loss Year": "2010", "Type of Loss": "Fire", "Amount Paid ($)": "5000"},
        {"Test ID": "TS-002", "Any Losses in the Past 3 Years?": "No",
         "Loss Year": "2024", "Type of Loss": "Fire", "Amount Paid ($)": "5000"},
    ]
    out = h.post_process(rows, "07_LossHistory", "", prev)
    counts = Counter(r["Test ID"] for r in out)
    assert counts["TS-001"] >= 2                             # Yes -> multi-row
    assert counts["TS-002"] == 1                             # No  -> single row
    no_row = next(r for r in out if r["Test ID"] == "TS-002")
    assert no_row["Loss Year"] == "" and no_row["Amount Paid ($)"] == ""
    # Yes rows: Loss Year pulled into 2023..2025 (eff 2026, past 3 years).
    for r in out:
        if r["Test ID"] == "TS-001":
            assert 2023 <= int(r["Loss Year"]) <= 2025


# ---------------------------------------------------------------------------
# Buildings: Vacant / Builder's Risk minimum deductible
# ---------------------------------------------------------------------------

def test_cpgl_vacant_min_deductible():
    h = CpglHandler()
    rows = [
        {"Test ID": "TS-001", "Occupancy": "Vacant Commercial", "Deductible": "1000"},
        {"Test ID": "TS-001", "Occupancy": "Builder's Risk", "Deductible": ""},
        {"Test ID": "TS-001", "Occupancy": "Apartment", "Deductible": "500"},
    ]
    out = h.post_process(rows, "03_CP_Buildings", "", _roster(1))
    by_occ = {r["Occupancy"]: r["Deductible"] for r in out if r["Test ID"] == "TS-001"}
    assert int(by_occ["Vacant Commercial"]) >= 2500
    assert int(by_occ["Builder's Risk"]) >= 2500
    assert str(by_occ["Apartment"]) == "500"                 # non-vacant untouched


# ---------------------------------------------------------------------------
# Variety pass: risk/address states stay inside the eligible footprint
# ---------------------------------------------------------------------------

def test_cpgl_states_restricted_to_footprint():
    rows = [{"Test ID": f"TS-{i:03d}", "Binding State": "VA",
             "State": "VA", "City": "Richmond", "ZIP": "23219"} for i in range(1, 9)]
    enforce_variety_fields(rows, state_selection=list(CPGL_BINDING_STATES))
    assert all(is_us_state(r["State"]) for r in rows)
    assert {r["State"] for r in rows} <= set(CPGL_BINDING_STATES)
    assert len({r["State"] for r in rows}) >= 2               # varied, not collapsed
