"""SPG Commercial Package (CPGL) Excel Rater handler.

CPGL is a large 10-sheet commercial workbook — Commercial Property (CP) + General
Liability (GL) — every sheet joining on ``Test ID``:

  01_Policy_Info     — flat policy header (binding state, toggles, dates, UW mods,
                       agency + insured contact/address).
  02_CP_Locations    — insured location schedule (risk state, protection class …).
  03_CP_Buildings    — building schedule keyed to a location (construction,
                       occupancy, value, deductible …).
  04_GL_ClassCodes   — GL classification schedule (limit, territory, class code,
                       exposure).
  05_GL_VacantQ      — per-policy vacant-building / warehouse GL questions.
  06_GL_AddlInsureds — additional-insured schedule.
  07_LossHistory     — loss schedule (gated on "Any Losses in the Past 3 Years?").
  08_CP_OptCoverages — per-policy optional CP coverages (BI/BPP/LOR/Spoilage).
  09_CP_OccupancyQ   — per-policy occupancy-specific questions (150+ columns).
  10_CP_LossPayees   — loss-payee / mortgagee schedule.

Following the determinism boundary (CLAUDE.md §2), the deterministic fields the
LLM keeps collapsing/mis-formatting are *produced or snapped* here, not left to
the prompt:

  * Test IDs (TS-001 …) — the cross-sheet key, sequential on Policy Info and
    propagated to every child schedule from the roster.
  * Binding State — restricted to the CPGL eligible footprint (VA, MD, DC, PA, NC,
    WV, DE) and varied across records (ruleset: binding state must be eligible).
  * Type of Entity / GL Package Toggle / CEB Toggle / TRIA Type / Same as Insured —
    fanned across their dropdowns so QA sees every combination, not one value.
  * UW Credit % (CP) capped at 25%, UW Credit % (GL) capped at 20%, Agent
    Commission % clamped to 10–20% (ruleset caps).
  * Quote/Effective/Expiration dates pinned (Quote = today, Effective ≥ today,
    Expiration = Effective + 1 year).
  * Child-schedule multiplicity — locations, buildings, class codes, additional
    insureds, loss history, loss payees — guaranteed per insured from the Policy
    roster (never the single row the LLM emits on a large request), and the
    per-policy question sheets (VacantQ, OccupancyQ, OptCoverages) aligned to
    exactly one row per insured.

Phone/fax formatting and address-state variety (restricted to the eligible
footprint via the ``state_selection`` main.py passes for CPGL) are handled
uniformly for the whole SPG family by ``app/rulebook/variety.py``.
"""
from __future__ import annotations

from typing import Any

from app.rulebook.primitives import (
    coerce_to_allowed as _coerce,
    column_seed as _col_seed,
    default_test_id as _default_tid,
    find_col as _find_col,
    is_no as _is_no,
    normalize_sheet_name as _norm_sheet,
    parse_date as _parse_date,
    pin_quote_effective_expiration as _pin_policy_dates,
    spread_pick as _spread_pick,
    tid_value as _tid,
    to_number as _to_number,
)
from app.rulebook.variety import ensure_child_row_multiplicity

# ---------------------------------------------------------------------------
# Canonical CPGL dropdowns / footprint (single source; ruleset-derived).
# ---------------------------------------------------------------------------

# Eligible Commercial Property / binding footprint. Locations outside this list
# are ineligible (ruleset — Binding State + Location State). Includes DC.
CPGL_BINDING_STATES = ("VA", "MD", "DC", "PA", "NC", "WV", "DE")

# Type of Entity dropdown — verbatim from the Policy Info ruleset.
_CPGL_ENTITY_TYPES = (
    "Individual", "Corporation", "LLC", "Partnership", "Trust", "Estate",
)

# Yes/No toggles fanned across both values so QA sees each.
_YES_NO = ("Yes", "No")
# TRIA Type dropdown.
_TRIA_TYPES = ("New Business", "Renewal")

# UW-credit / commission caps (ruleset).
_UW_CREDIT_CP_MAX = 25.0
_UW_CREDIT_GL_MAX = 20.0
_COMMISSION_MIN = 10.0
_COMMISSION_MAX = 20.0

# Vacant / Builder's Risk occupancies require a minimum deductible (ruleset).
_MIN_VACANT_DEDUCTIBLE = 2500

# ---------------------------------------------------------------------------
# Child-schedule multiplicity. Ruleset upper bounds: units/locations up to 20,
# GL class codes up to 8, loss payees / loss history 1–10. Per-insured minimums
# guarantee a multi-row sample rather than the single row the LLM emits.
# ---------------------------------------------------------------------------
_LOCATIONS_PER_INSURED = 2
_BUILDINGS_PER_INSURED = 2
_CLASSCODES_PER_INSURED = 2
_ADDL_INSUREDS_PER_INSURED = 1
_LOSS_HISTORY_PER_INSURED = 2
_LOSS_PAYEES_PER_INSURED = 1

_UNIT_MAX = 20
_CLASSCODE_MAX = 8
_MAX_LOSS_PAYEES = 10
_MAX_LOSS_HISTORY = 10


def _policy_rows(previous: dict | None) -> list[dict]:
    if not previous:
        return []
    for name, rows in previous.items():
        if "policy info" in _norm_sheet(name):
            return rows or []
    return []


def _cap_percent(row: dict[str, Any], frag: str, max_pct: float,
                 min_pct: float | None = None) -> None:
    """Clamp a percentage cell (e.g. "30%" or 30) into [min_pct, max_pct].

    Blank cells are left blank. The stored form mirrors the input style: a value
    that came in with a ``%`` keeps the ``%``. Deterministic per the ruleset caps.
    """
    key = _find_col(row, frag)
    if not key:
        return
    raw = row.get(key)
    if raw is None or str(raw).strip() == "":
        return
    # Strip a trailing "%" / whitespace so "40%" parses as 40 (to_number keeps
    # only clean numerics and returns None for "40%").
    num = _to_number(str(raw).replace("%", "").strip())
    if num is None:
        return
    capped = num
    if min_pct is not None and capped < min_pct:
        capped = min_pct
    if capped > max_pct:
        capped = max_pct
    if capped == num:
        return
    had_pct = "%" in str(raw)
    # keep whole numbers clean (25 not 25.0)
    disp = int(capped) if float(capped).is_integer() else capped
    row[key] = f"{disp}%" if had_pct else disp


class CpglHandler:
    """SPG Commercial Package (Property + GL) handler."""

    policy_type = "CPGL"

    # ------------------------------------------------------------------
    # Sheet type detection (normalised: robust to the numbered names)
    # ------------------------------------------------------------------

    def detect_sheet_type(self, sheet_name: str) -> str:
        sn = _norm_sheet(sheet_name)
        if "policy info" in sn or "policy information" in sn:
            return "policy"
        if "occupancyq" in sn or "occupancy q" in sn:
            return "occupancy_q"
        if "vacantq" in sn or "vacant q" in sn:
            return "gl_vacantq"
        if "optcoverage" in sn or "opt coverage" in sn or "optional coverage" in sn:
            return "opt_coverages"
        if "classcode" in sn or "class code" in sn:
            return "gl_classcodes"
        if "addlinsured" in sn or "addl insured" in sn or "additional insured" in sn:
            return "addl_insureds"
        if "losshistory" in sn or "loss history" in sn:
            return "loss_history"
        if "losspayee" in sn or "loss payee" in sn:
            return "loss_payees"
        if "buildings" in sn or "building" in sn:
            return "buildings"
        if "locations" in sn or "location" in sn:
            return "locations"
        return "unknown"

    # ------------------------------------------------------------------
    # Sheet context: row count + per-sheet hard-constraint prompt
    # ------------------------------------------------------------------

    # Per-insured child-row minimums. The single-per-policy question sheets are
    # pinned to exactly one row per insured (min == max == 1).
    _CHILD_TARGETS = {
        "locations": _LOCATIONS_PER_INSURED,
        "buildings": _BUILDINGS_PER_INSURED,
        "gl_classcodes": _CLASSCODES_PER_INSURED,
        "addl_insureds": _ADDL_INSUREDS_PER_INSURED,
        "loss_history": _LOSS_HISTORY_PER_INSURED,
        "loss_payees": _LOSS_PAYEES_PER_INSURED,
        "gl_vacantq": 1,
        "opt_coverages": 1,
        "occupancy_q": 1,
    }

    def build_sheet_context(
        self,
        sheet_name: str,
        policy_data: list[dict[str, Any]] | None,
        driver_data: list[dict[str, Any]] | None,
        original_row_count: int,
        special_instruction: str = "",
    ) -> tuple[int, str]:
        st = self.detect_sheet_type(sheet_name)
        if st == "policy":
            return original_row_count, self._policy_rules()
        per = self._CHILD_TARGETS.get(st)
        if per:
            extra = self._child_rules(st)
            return self._child_count(original_row_count, policy_data, per), extra
        return original_row_count, ""

    @staticmethod
    def _child_count(original: int, policy_data: list[dict] | None, per_insured: int) -> int:
        n = len(policy_data) if policy_data else 0
        return max(original, n * per_insured) if n else original

    def _policy_rules(self) -> str:
        return f"""
SPG CPGL — POLICY INFORMATION RULES (HARD CONSTRAINTS):
- Test ID: sequential TS-001, TS-002, TS-003 … (zero-padded). Reuse the SAME id across every sheet for the same scenario.
- Binding State: ONLY one of {', '.join(CPGL_BINDING_STATES)} (eligible CPGL footprint). VARY across records.
- Insured Mailing State / Agency Address State / every physical-address state: keep consistent with its own City/ZIP.
- Type of Entity: VARY across records so all of {', '.join(_CPGL_ENTITY_TYPES)} appear — not just Corporation/LLC.
- GL Package Toggle / CEB Toggle (Equipment Breakdown) / Same as Insured?: VARY Yes and No across records.
- TRIA Type: one of {', '.join(_TRIA_TYPES)}.
- UW Credit % (CP): max 25%. UW Credit % (GL): max 20%. Agent Commission %: 10%–20%.
- Effective / Quote Date: MM/DD/YYYY; Quote Date MUST be on or before the Effective Date; Expiration = Effective + 1 year.
- Agent Phone / Agent Fax / Phone Number: valid U.S. format, e.g. (123) 456-7890.
"""

    def _child_rules(self, st: str) -> str:
        if st == "locations":
            return (
                "\nSPG CPGL — CP LOCATIONS: Test ID must reuse the Policy Info TS-### ids. "
                f"State ONLY one of {', '.join(CPGL_BINDING_STATES)} (eligible footprint), "
                "consistent with City/ZIP. Protection Class 1–10.\n"
            )
        if st == "gl_classcodes":
            return (
                "\nSPG CPGL — GL CLASS CODES: Test ID reuses Policy Info ids. Class Code, "
                "Exposure (numeric > 0) and Exposure Type must correspond.\n"
            )
        if st == "loss_history":
            return (
                "\nSPG CPGL — LOSS HISTORY: gated on 'Any Losses in the Past 3 Years?'. "
                "If No, leave all loss detail blank. If Yes, Loss Year within the past 3 years.\n"
            )
        return ""

    # ------------------------------------------------------------------
    # Deterministic pre-generation — none (all sheets are LLM-open then snapped).
    # ------------------------------------------------------------------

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

    # ------------------------------------------------------------------
    # Post-processing
    # ------------------------------------------------------------------

    def post_process(
        self,
        rows: list[dict[str, Any]],
        sheet_name: str,
        special_instruction: str,
        previous_sheets_data: dict[str, list[dict[str, Any]]] | None = None,
    ) -> list[dict[str, Any]]:
        st = self.detect_sheet_type(sheet_name)
        if st == "policy":
            self._fix_policy(rows)
            return rows

        roster = [_tid(r) for r in _policy_rows(previous_sheets_data) if _tid(r)]

        if st == "loss_history":
            return self._fix_loss_history(rows, roster, previous_sheets_data)
        if st == "buildings":
            self._fix_buildings(rows)
        # Single-row-per-policy question sheets: exactly one row per insured.
        if st in ("gl_vacantq", "opt_coverages", "occupancy_q"):
            return ensure_child_row_multiplicity(
                rows, min_per_tid=1, max_per_tid=1,
                all_test_ids=roster or None,
            )
        # Multi-row child schedules anchored to the Policy roster.
        per = self._CHILD_TARGETS.get(st)
        if per:
            max_per = {"gl_classcodes": _CLASSCODE_MAX,
                       "addl_insureds": _MAX_LOSS_PAYEES,
                       "loss_payees": _MAX_LOSS_PAYEES}.get(st, _UNIT_MAX)
            return ensure_child_row_multiplicity(
                rows, min_per_tid=per, max_per_tid=max_per,
                vary_key=f"CPGL:{st}", all_test_ids=roster or None,
            )
        return rows

    # ------------------------------------------------------------------
    # Policy Info fixer
    # ------------------------------------------------------------------

    def _fix_policy(self, rows: list[dict[str, Any]]) -> None:
        if not rows:
            return
        entity_cols = [k for k in rows[0] if "type of entity" in k.lower()]
        binding_key = _find_col(rows[0], "binding state")
        gl_toggle_key = _find_col(rows[0], "gl package toggle") or _find_col(rows[0], "gl package")
        ceb_key = _find_col(rows[0], "ceb toggle") or _find_col(rows[0], "equipment breakdown")
        tria_key = _find_col(rows[0], "tria type") or _find_col(rows[0], "tria")
        same_key = _find_col(rows[0], "same as insured")

        ent_seeds = {k: _col_seed(k) for k in entity_cols}
        b_seed = _col_seed(binding_key or "binding")

        for idx, row in enumerate(rows):
            tid_key = next((k for k in row if k.lower().strip() == "test id"), None)
            if tid_key is not None:
                row[tid_key] = _default_tid(idx + 1)

            for k in entity_cols:
                row[k] = _spread_pick(idx, _CPGL_ENTITY_TYPES, seed=ent_seeds[k])

            if binding_key:
                row[binding_key] = _spread_pick(idx, CPGL_BINDING_STATES, seed=b_seed)
            if gl_toggle_key:
                row[gl_toggle_key] = _spread_pick(idx, _YES_NO, seed=_col_seed(gl_toggle_key))
            if ceb_key:
                row[ceb_key] = _spread_pick(idx, _YES_NO, seed=_col_seed(ceb_key))
            if tria_key:
                row[tria_key] = _coerce(
                    row.get(tria_key), _TRIA_TYPES,
                    _spread_pick(idx, _TRIA_TYPES, seed=_col_seed(tria_key)),
                    fill_blank=True,
                )
            if same_key:
                row[same_key] = _spread_pick(idx, _YES_NO, seed=_col_seed(same_key))

            # Ruleset caps.
            _cap_percent(row, "uw credit % (cp)", _UW_CREDIT_CP_MAX)
            _cap_percent(row, "uw credit % (gl)", _UW_CREDIT_GL_MAX)
            _cap_percent(row, "agent commission", _COMMISSION_MAX, min_pct=_COMMISSION_MIN)

            # Quote pinned to today, Effective >= today, Expiration = Effective + 1yr.
            _pin_policy_dates(row)

    # ------------------------------------------------------------------
    # Buildings fixer — Vacant / Builder's Risk minimum deductible.
    # ------------------------------------------------------------------

    def _fix_buildings(self, rows: list[dict[str, Any]]) -> None:
        if not rows:
            return
        for row in rows:
            occ_key = _find_col(row, "occupancy")
            ded_key = _find_col(row, "deductible")
            if not (occ_key and ded_key):
                continue
            occ = str(row.get(occ_key) or "").lower()
            if "vacant" in occ or "builder" in occ:
                cur = _to_number(row.get(ded_key))
                if cur is None or cur < _MIN_VACANT_DEDUCTIBLE:
                    row[ded_key] = _MIN_VACANT_DEDUCTIBLE

    # ------------------------------------------------------------------
    # Loss History fixer — gate no-loss rows, Loss Year in the past 3 years.
    # ------------------------------------------------------------------

    def _fix_loss_history(self, rows: list[dict[str, Any]],
                          roster: list[str] | None = None,
                          previous_sheets_data: dict | None = None) -> list[dict[str, Any]]:
        eff_year_by_tid: dict[str, int] = {}
        for pi in _policy_rows(previous_sheets_data):
            eff = _parse_date(pi.get(_find_col(pi, "effective date") or ""))
            if eff:
                eff_year_by_tid[_tid(pi)] = eff.year

        for row in rows:
            flag_key = (_find_col(row, "losses in the past")
                        or _find_col(row, "any losses"))
            if flag_key and _is_no(row.get(flag_key)):
                for frag in ("loss year", "bldg", "type of loss", "description",
                             "amount paid", "amount outstanding"):
                    k = _find_col(row, frag)
                    if k:
                        row[k] = ""
                continue

            ly_key = _find_col(row, "loss year")
            ey = eff_year_by_tid.get(_tid(row))
            if ly_key and ey:
                try:
                    y = int(str(row.get(ly_key)).strip())
                except (TypeError, ValueError):
                    y = None
                if y is None or not (ey - 3 <= y <= ey - 1):
                    row[ly_key] = str(ey - 1 - (_col_seed(_tid(row)) % 3))

        return ensure_child_row_multiplicity(
            rows, min_per_tid=_LOSS_HISTORY_PER_INSURED, max_per_tid=_MAX_LOSS_HISTORY,
            skip_predicate=self._no_losses, vary_key="CPGL:loss_history",
            all_test_ids=roster or None,
        )

    @staticmethod
    def _no_losses(row: dict[str, Any]) -> bool:
        k = _find_col(row, "losses in the past") or _find_col(row, "any losses")
        return bool(k) and _is_no(row.get(k))
