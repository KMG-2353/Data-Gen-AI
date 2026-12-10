"""Quincy MCA profile on the shared Auto Policy transaction planner."""
from __future__ import annotations

from datetime import datetime, timedelta
import re
from typing import Any

from .auto_policy import (
    AutoPolicyProfile, align_rows, normalize, plan_transactions, scenario_count_for_rows, sheet_key,
)
from app.rulebook.configured import Rulebook, RulebookError
from app.rulebook.primitives import format_date_compact, parse_date


MCA_PROFILE = AutoPolicyProfile(
    name="MCA",
    transaction_paths=(
        ("Issue From Quote", "New Business", "Endorsement", "Cancellation", "Reinstatement"),
        ("Issue From Quote", "New Business", "Endorsement", "Cancellation", "Add From Cancel"),
        ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Retroactive"),
        ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Endorsement"),
        ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Endorsement", "Retroactive"),
        ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Retroactive", "Endorsement"),
    ),
    transaction_sheets=frozenset({
        "Policy", "Summary", "Drive Other Car", "Hired Vehicle Coverage",
        "Non Owned Vehicle", "NONOWN-PRTNR", "Underwriter Questionaire",
        "Company Information", "IRPM Worksheet",
    }),
    scenario_sheets=frozenset({"Hired Vehicle", "Non-Owned Vehicle", "Application"}),
    detail_sheets=frozenset({"Driver", "Vehicle"}),
    # 2026-12-02 call: of 10 test cases 4 cancel (at least 3), 3 are Retroactive (at most 3:
    # one with three endorsements before it, one with an endorsement after it) and 3 only endorse.
    path_cycle=(0, 2, 3, 1, 4, 3, 0, 5, 3, 1),
)

_COVERAGE_FLAGS = {
    "drive other car": "drive other car coverage",
    "hired vehicle coverage": "hired vehicle coverage",
    "non owned vehicle": "non owned vehicle coverage",
    "nonown prtnr": "nonown prtnr",
}
_DATE_FORMATS = ("%m%d%Y", "%m/%d/%Y", "%m-%d-%Y", "%Y-%m-%d")


def _flag(row: dict[str, Any], flag_name: str) -> bool | None:
    for key, value in row.items():
        if normalize(key) == flag_name:
            answer = normalize(value)
            if answer in {"yes", "y", "true", "1"}:
                return True
            if answer in {"no", "n", "false", "0"}:
                return False
    return None


def _selected_count(instruction: str, sheet_type: str) -> int | None:
    match = re.search(rf"\b(?:AUTO POLICY|MCA) {sheet_type.upper()} COUNT:\s*(\d+)\b", instruction, re.I)
    return int(match.group(1)) if match else None


def _compact_date(value: Any) -> Any:
    if value is None or value == "":
        return value
    if isinstance(value, datetime):
        return value.strftime("%m%d%Y")
    raw = str(value).strip()
    for pattern in _DATE_FORMATS:
        try:
            return datetime.strptime(raw, pattern).strftime("%m%d%Y")
        except ValueError:
            pass
    return value


def _policy_rows(previous: dict[str, list[dict[str, Any]]] | None) -> list[dict[str, Any]] | None:
    if previous:
        return next((rows for sheet, rows in previous.items() if normalize(sheet) == "policy"), None)
    return None


_VEHICLE_LOSS_PAYEE_HINT = (
    " Loss Payee Name, Address, City, State and Zip are set automatically from the "
    "rulebook; every loss payee field is cleared where Auto Loan/Lease is No."
)
_POLICY_ENDORSEMENT_HINT = (
    " Endorsement Comments describe a policy-level change; driver and vehicle Add/Edit/Delete "
    "actions are set by the rulebook, so never mention them. Endorsement Comments are "
    "cleared on every transaction except Endorsement and Retroactive."
)
# 2026-12-08 call: the rulebook `allocations` pick each IRPM Adjustment (-40..0, or -40..+25 with
# Fleet Vehicles? Yes) and split it into credits or debits with the portal's justifications.
_IRPM_HINT = (
    " IRPM Worksheet: the IRPM Adjustment and IRPM Screen markers, the two IRPM Adjustments, every Credit, Debit and "
    "Justification, and \"I judge this risk to be\" are set automatically; leave them blank."
)
# 2026-12-08 call: Prior Coverage is No on every test case, so the prior-carrier fields stay blank.
_UNDERWRITER_HINT = (
    " Prior Coverage is set automatically (No): leave Carrier, Policy Number, Expiration Date and "
    "Expiring Premium blank. Agent Remarks are one or two words."
)
_FULL_NAME, _FIRST, _MIDDLE, _LAST = "full name", "driver first name", "driver middle name", "driver last name"


def _rmv_full_name(row: dict[str, Any]) -> str | None:
    """RMV display name: FIRST M LAST (middle initial only), as the portal shows it.

    The portal matches a driver by this name, so it is derived, never generated.
    """
    first, middle, last = (str(row.get(_date_key(row, part)) or "").strip() for part in (_FIRST, _MIDDLE, _LAST))
    if not (first and last):
        return None
    return " ".join(part for part in (first, middle[:1], last) if part)
_ENDORSEMENT_DATE, _CANCEL_DATE, _REINSTATE_DATE, _RETRO_DATE = (
    "endorsement date mmddyyyy", "cancel date mmddyyyy", "reinstate date mmddyyyy",
    "retro endorsement date mmddyyyy")
_TRANSACTION_GAP = timedelta(days=30)
# Issuance transactions (2026-11-13 QA call, relabelled in template rev 7):
# New Business duplicates Issue From Quote, so both are transacted on the Effective Date.
_ISSUED_ON_EFFECTIVE_DATE = frozenset({"Issue From Quote", "New Business"})
_POLICY_TERM_END = timedelta(days=364)


def _date_key(row: dict[str, Any], wanted: str) -> str | None:
    return next((key for key in row if normalize(key) == wanted), None)


def _align_policy_dates(plan: tuple, rows: list[dict[str, Any]]) -> None:
    """Policy-date code hook (Quincy MCA rules, 2026-11-03 review), in place.

    * Endorsement Date is never before the Effective Date and never moves
      backwards through a test case; it stays inside the one-year term.
    * Issue From Quote and New Business (the issuance) are transacted on the Effective Date.
    * A path containing Add From Cancel is a flat cancel: every transaction,
      and the Cancel Date, use the Effective Date.
    * Cancel Date is the Cancellation transaction's date.
    * Reinstatement is transacted on the Cancel Date, and Reinstate Date equals
      it (2026-11-10 review: the portal rejects any other reinstatement date).
    * A Retroactive endorsement (2026-12-02 call) is back-dated to the
      Endorsement Date of the transaction before its immediate predecessor
      (retro as step 5 takes step 3, as step 6 takes step 4), and its Retro
      Endorsement Date is that same date. The transactions after it continue
      from the latest non-retroactive date.
    A valid model date inside those bounds is kept; otherwise a date is derived.
    """
    by_scenario: dict[int, list[tuple[Any, dict[str, Any]]]] = {}
    for item, row in zip(plan, rows):
        by_scenario.setdefault(item.scenario, []).append((item, row))
    for items in by_scenario.values():
        first = items[0][1]
        effective_key = _date_key(first, "effective date mmddyyyy")
        effective = parse_date(first.get(effective_key)) if effective_key else None
        if effective is None:
            continue
        flat_cancel = any(item.transaction == "Add From Cancel" for item, _ in items)
        term_end = effective + _POLICY_TERM_END
        previous = effective
        cancel_date = None
        dates: list[Any] = []                     # Endorsement Date per step, in path order
        for item, row in items:
            endorsement_key = _date_key(row, _ENDORSEMENT_DATE)
            retro = item.transaction == "Retroactive" and len(dates) >= 2 and not flat_cancel
            if item.step == 1 or item.transaction in _ISSUED_ON_EFFECTIVE_DATE or flat_cancel:
                current = effective
            elif retro:
                current = dates[-2]               # skip the immediately preceding transaction
            elif item.transaction == "Reinstatement" and cancel_date is not None:
                current = cancel_date
            else:
                proposed = parse_date(row.get(endorsement_key)) if endorsement_key else None
                current = proposed if proposed and previous < proposed <= term_end else min(
                    previous + _TRANSACTION_GAP, term_end)
            if endorsement_key:
                row[endorsement_key] = format_date_compact(current)
            dates.append(current)
            if not retro:
                previous = current
            retro_key = _date_key(row, _RETRO_DATE)
            if retro and retro_key:
                row[retro_key] = format_date_compact(current)
            if item.transaction == "Cancellation":
                cancel_date = current
                cancel_key = _date_key(row, _CANCEL_DATE)
                if cancel_key:
                    row[cancel_key] = format_date_compact(current)
            elif item.transaction == "Reinstatement" and cancel_date is not None:
                reinstate_key = _date_key(row, _REINSTATE_DATE)
                if reinstate_key:
                    row[reinstate_key] = format_date_compact(cancel_date)


def _plan_for_policy_rows(rows: list[dict[str, Any]], profile: AutoPolicyProfile = MCA_PROFILE) -> tuple:
    return plan_transactions(scenario_count_for_rows(len(rows or ()), profile), profile)


class McaHandler:
    policy_type = "MCA"

    def __init__(self, profile: AutoPolicyProfile = MCA_PROFILE):
        self.auto_policy_profile = profile

    def detect_sheet_type(self, sheet_name: str) -> str:
        name = sheet_key(sheet_name)
        if name in {"policy", "driver", "vehicle", "summary"}:
            return name
        if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.detail_sheets}:
            return "detail"
        if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.scenario_sheets}:
            return "scenario"
        if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.transaction_sheets}:
            return "transaction"
        return "unknown"

    def build_sheet_context(
        self,
        sheet_name: str,
        policy_data: list[dict[str, Any]] | None,
        driver_data: list[dict[str, Any]] | None,
        original_row_count: int,
        special_instruction: str = "",
    ) -> tuple[int, str]:
        name = sheet_key(sheet_name)
        if name == "policy":
            plan = plan_transactions(original_row_count, self.auto_policy_profile)
            cancellation_rows = [index for index, item in enumerate(plan, 1) if item.transaction == "Cancellation"]
            retro_rows = [index for index, item in enumerate(plan, 1) if item.transaction == "Retroactive"]
            return len(plan), (
                "MCA Auto Policy: the requested count is scenarios. For each scenario, "
                "generate the configured linked transactions in order. Test Case IDs "
                "and transaction types will be enforced after generation."
                + (" Rows " + ", ".join(map(str, cancellation_rows)) + " are Cancellation transactions: "
                   "on those rows always fill Cancel Reason, Cancel Comments, New Carrier, "
                   "Was this policy retained by the agency? (Yes/No) and Cancel Method. "
                   "Cancel fields are cleared on every other row." if cancellation_rows else "")
                + (" Rows " + ", ".join(map(str, retro_rows)) + " are Retroactive endorsements: their "
                   "Endorsement Comments describe the back-dated policy change; Retro active, Retro Option "
                   "and the dates are set automatically." if retro_rows else "")
                + _POLICY_ENDORSEMENT_HINT
            )
        if policy_data:
            plan = _plan_for_policy_rows(policy_data, self.auto_policy_profile)
            if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.detail_sheets}:
                per_transaction = (_selected_count(special_instruction, self.auto_policy_profile.count_source(name)) or 1
                                   ) + self.auto_policy_profile.detail_slots
                return len(plan) * per_transaction, (
                    f"Generate {per_transaction} {sheet_name} record(s) per Policy transaction. "
                    "Identifiers and transaction types will be aligned with Policy."
                    + (_VEHICLE_LOSS_PAYEE_HINT if name == "vehicle" else "")
                )
            if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.scenario_sheets}:
                return max(item.scenario for item in plan), (
                    "Generate one sparse scenario record per Policy scenario. "
                    "Do not invent fields for placeholder rows."
                )
            if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.transaction_sheets}:
                return len(plan), (
                    "Generate one row per Policy transaction, including No coverage rows. "
                    "Identifiers and transaction types will be aligned with Policy."
                    + (_IRPM_HINT if name == "irpm worksheet" else "")
                    + (_UNDERWRITER_HINT if name == "underwriter questionaire" else "")
                )
        return original_row_count, "MCA Auto Policy: keep records aligned with Policy transactions."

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
        name = sheet_key(sheet_name)
        if self.detect_sheet_type(sheet_name) == "unknown":
            return [dict(row) for row in rows]
        if name == "policy":
            plan = _plan_for_policy_rows(rows, self.auto_policy_profile)
        else:
            policy = _policy_rows(previous_sheets_data)
            if not policy:
                return [dict(row) for row in rows]
            plan = _plan_for_policy_rows(policy, self.auto_policy_profile)
        detail_sheet = name in {sheet_key(sheet) for sheet in self.auto_policy_profile.detail_sheets}
        detail_count = (_selected_count(special_instruction, self.auto_policy_profile.count_source(name)) or 1) + (
            self.auto_policy_profile.detail_slots if detail_sheet else 0)
        aligned = align_rows(rows, plan, sheet_name, self.auto_policy_profile, detail_count)
        result = []
        for index, row in enumerate(aligned):
            item = plan[index // detail_count] if detail_sheet else (
                next(item for item in plan if item.step == 1 and item.scenario == index + 1)
                if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.scenario_sheets}
                else plan[index]
            )
            updated = dict(row)
            if name == "policy":
                for key in row:
                    if normalize(key) in {"policy change", "driver change", "vehicle change"}:
                        updated[key] = "Yes" if item.step == 1 else "No"
                    elif normalize(key) == "test case details":
                        drivers = _selected_count(special_instruction, "driver") or 1
                        vehicles = _selected_count(special_instruction, "vehicle") or 1
                        updated[key] = f"{drivers} Driver & {vehicles} Vehicle"
            if name == "driver":
                full_name_key = _date_key(updated, _FULL_NAME)
                full_name = _rmv_full_name(updated)
                if full_name_key and full_name:
                    updated[full_name_key] = full_name
            if name == "summary":
                for key in row:
                    if normalize(key) == "test case details":
                        drivers = _selected_count(special_instruction, "driver") or 1
                        vehicles = _selected_count(special_instruction, "vehicle") or 1
                        updated[key] = f"{drivers} Driver & {vehicles} Vehicle"
            if name not in {sheet_key(sheet) for sheet in self.auto_policy_profile.scenario_sheets} and (normalize(name) in _COVERAGE_FLAGS or name == "company information"):
                coverage_name = normalize(name)
                flag = _flag(_policy_rows(previous_sheets_data)[index], _COVERAGE_FLAGS[coverage_name]) if coverage_name in _COVERAGE_FLAGS else True
                if coverage_name == "nonown prtnr":
                    # Derived from Non Owned Vehicle by the rulebook (links + rules), which
                    # blank it unless the Policy NONOWN-PRTNR flag is Yes.
                    flag = True
                enabled = item.step == 1
                for key in row:
                    if normalize(key) == "transaction":
                        # 2026-11-30 call: Add / Edit / Delete like Driver and Vehicle, blank
                        # when nothing happens; the rulebook re-checks the final Policy flag.
                        updated[key] = "Add" if enabled and flag is True else ""
                    elif coverage_name == "drive other car" and normalize(key) in {"collision", "comprehensive"}:
                        updated[key] = row[key]
                    elif (not enabled or flag is not True) and normalize(key) not in {"test case", "test case no", "transaction type", "transactions", "transaction"}:
                        updated[key] = ""
            if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.scenario_sheets}:
                if name == "hired vehicle" or item.scenario > 1:
                    updated = {key: value if normalize(key) in {"test case", "test case no"} else "" for key, value in updated.items()}
                elif name == "non-owned vehicle":
                    allowed = {
                        "test case", "test case no", "auto loan lease", "loss payee type",
                        "loss payee name", "address", "city", "state", "zip", "zip code",
                    }
                    updated = {key: value if normalize(key) in allowed else "" for key, value in updated.items()}
            for key, value in updated.items():
                if "mmddyyyy" in normalize(key):
                    updated[key] = _compact_date(value)
            result.append(updated)
        if name == "policy":
            by_scenario = {}
            for item, row in zip(plan, result):
                if item.step == 1:
                    by_scenario[item.scenario] = next((value for key, value in row.items() if normalize(key) == "effective date mmddyyyy"), None)
            result = [
                {key: (by_scenario[item.scenario] if normalize(key) == "effective date mmddyyyy" and by_scenario[item.scenario] else value)
                 for key, value in row.items()}
                for item, row in zip(plan, result)
            ]
            _align_policy_dates(plan, result)
        return result


def handler_from_rulebook(book: Rulebook) -> McaHandler:
    """Bind one validated rulebook snapshot to one generation request."""
    if not book.transaction_paths or not all((book.transaction_sheets, book.scenario_sheets, book.detail_sheets)):
        raise RulebookError("MCA rulebook needs transaction paths and sheet groups")
    profile = AutoPolicyProfile(
        name=book.lob, transaction_paths=book.transaction_paths,
        transaction_sheets=book.transaction_sheets,
        scenario_sheets=book.scenario_sheets,
        detail_sheets=book.detail_sheets,
        detail_count_from=book.detail_count_from,
        detail_slots=1 if book.detail_changes else 0,
        path_cycle=book.path_cycle,
    )
    return McaHandler(profile)
