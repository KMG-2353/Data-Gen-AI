"""Quincy MCA profile on the shared Auto Policy transaction planner."""
from __future__ import annotations

from datetime import datetime
import re
from typing import Any

from .auto_policy import AutoPolicyProfile, align_rows, normalize, plan_transactions, sheet_key
from app.rulebook.configured import Rulebook, RulebookError


MCA_PROFILE = AutoPolicyProfile(
    name="MCA",
    transaction_paths=(
        ("New Business", "Endorsement", "Cancellation", "Reinstatement"),
        ("New Business", "Endorsement", "Cancellation", "Add From Cancel"),
    ),
    transaction_sheets=frozenset({
        "Policy", "Summary", "Drive Other Car", "Hired Vehicle Coverage",
        "Non Owned Vehicle", "NONOWN-PRTNR", "Underwriter Questionaire",
        "Company Information",
    }),
    scenario_sheets=frozenset({"Hired Vehicle", "Non-Owned Vehicle", "Application"}),
    detail_sheets=frozenset({"Driver", "Vehicle", "Premium screen"}),
    detail_count_from=(("Premium screen", "Vehicle"),),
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


def _plan_for_policy_rows(rows: list[dict[str, Any]], profile: AutoPolicyProfile = MCA_PROFILE) -> tuple:
    path_size = len(profile.transaction_paths[0])
    if not rows or len(rows) % path_size:
        raise ValueError(f"MCA Policy requires a multiple of {path_size} transaction rows")
    return plan_transactions(len(rows) // path_size, profile)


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
            count = len(plan_transactions(original_row_count, self.auto_policy_profile))
            return count, (
                "MCA Auto Policy: the requested count is scenarios. For each scenario, "
                "generate the configured linked transactions in order. Test Case IDs "
                "and transaction types will be enforced after generation."
            )
        if policy_data:
            plan = _plan_for_policy_rows(policy_data, self.auto_policy_profile)
            if name in {sheet_key(sheet) for sheet in self.auto_policy_profile.detail_sheets}:
                per_transaction = _selected_count(special_instruction, self.auto_policy_profile.count_source(name)) or 1
                return len(plan) * per_transaction, (
                    f"Generate {per_transaction} {sheet_name} record(s) per Policy transaction. "
                    "Identifiers and transaction types will be aligned with Policy."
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
        detail_count = _selected_count(special_instruction, self.auto_policy_profile.count_source(name)) or 1
        aligned = align_rows(rows, plan, sheet_name, self.auto_policy_profile, detail_count)
        detail_sheet = name in {sheet_key(sheet) for sheet in self.auto_policy_profile.detail_sheets}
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
                    flag = True
                enabled = item.step == 1
                for key in row:
                    if normalize(key) == "transaction":
                        updated[key] = "Yes" if enabled else "No"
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
    )
    return McaHandler(profile)
