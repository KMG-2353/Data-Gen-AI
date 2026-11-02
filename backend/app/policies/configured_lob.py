"""Common transaction and row planning for newly configured LOBs."""
from __future__ import annotations

from typing import Any

from app.rulebook.configured import Rulebook, RulebookError
from .auto_policy import AutoPolicyProfile, align_rows, plan_transactions, sheet_key


class ConfiguredLobHandler:
    def __init__(self, book: Rulebook, driver_count: int = 1, vehicle_count: int = 1):
        if not book.transaction_paths:
            raise RulebookError("configured transaction handler needs transaction paths")
        self.policy_type = book.lob
        self.auto_policy_profile = AutoPolicyProfile(
            name=book.lob, transaction_paths=book.transaction_paths,
            transaction_sheets=book.transaction_sheets,
            scenario_sheets=book.scenario_sheets,
            detail_sheets=book.detail_sheets,
            detail_count_from=book.detail_count_from,
        )
        self.detail_counts = {"driver": driver_count, "vehicle": vehicle_count}

    def detect_sheet_type(self, sheet_name: str) -> str:
        key = sheet_key(sheet_name)
        if key == "policy":
            return "policy"
        if key in {sheet_key(name) for name in self.auto_policy_profile.detail_sheets}:
            return key if key in {"driver", "vehicle"} else "detail"
        if key in {sheet_key(name) for name in self.auto_policy_profile.scenario_sheets}:
            return "scenario"
        if key in {sheet_key(name) for name in self.auto_policy_profile.transaction_sheets}:
            return "transaction"
        return "unknown"

    def _plan(self, policy_rows: list[dict[str, Any]]):
        size = len(self.auto_policy_profile.transaction_paths[0])
        if not policy_rows or len(policy_rows) % size:
            raise RulebookError(f"Policy rows must be a multiple of {size}")
        return plan_transactions(len(policy_rows) // size, self.auto_policy_profile)

    def build_sheet_context(self, sheet_name: str, policy_data: list[dict[str, Any]] | None,
                            driver_data: list[dict[str, Any]] | None, original_row_count: int,
                            special_instruction: str = "") -> tuple[int, str]:
        kind = self.detect_sheet_type(sheet_name)
        if kind == "policy":
            return len(plan_transactions(original_row_count, self.auto_policy_profile)), "Generate linked policy transactions in the configured order."
        if not policy_data:
            return original_row_count, ""
        plan = self._plan(policy_data)
        if sheet_key(sheet_name) in {sheet_key(name) for name in self.auto_policy_profile.detail_sheets}:
            return len(plan) * self.detail_counts.get(self.auto_policy_profile.count_source(sheet_name), 1), "Keep each detail record linked to its policy transaction."
        if kind == "scenario":
            return len(policy_data) // len(self.auto_policy_profile.transaction_paths[0]), "Keep one record per scenario."
        if kind == "transaction":
            return len(plan), "Keep one record per policy transaction."
        return original_row_count, ""

    def pre_generate(self, sheet_name: str, unique_headers: list[str],
                     policy_data: list[dict[str, Any]] | None,
                     driver_data: list[dict[str, Any]] | None,
                     vehicle_data: list[dict[str, Any]] | None,
                     previous_sheets_data: dict[str, list[dict[str, Any]]] | None = None) -> None:
        return None

    def post_process(self, rows: list[dict[str, Any]], sheet_name: str,
                     special_instruction: str,
                     previous_sheets_data: dict[str, list[dict[str, Any]]] | None = None) -> list[dict[str, Any]]:
        kind = self.detect_sheet_type(sheet_name)
        if kind == "unknown":
            return [dict(row) for row in rows]
        if kind == "policy":
            plan = self._plan(rows)
        else:
            policy = (previous_sheets_data or {}).get("Policy")
            if not policy:
                raise RulebookError(f"{sheet_name} needs Policy rows first")
            plan = self._plan(policy)
        count = self.detail_counts.get(self.auto_policy_profile.count_source(sheet_name), 1)
        return align_rows(rows, plan, sheet_name, self.auto_policy_profile, count)
