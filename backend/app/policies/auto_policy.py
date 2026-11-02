"""Reusable transaction and row-alignment rules for Auto Policy LOB profiles."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any
import re


def normalize(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(value).casefold()).strip()


def sheet_key(value: object) -> str:
    """Case and whitespace insensitive while retaining meaningful punctuation."""
    return re.sub(r"\s+", " ", str(value).casefold()).strip()


AUTO_POLICY_TYPES = frozenset({"PAP", "MPA", "MCA"})


def is_auto_policy_type(policy_type: str) -> bool:
    return policy_type.upper() in AUTO_POLICY_TYPES


@dataclass(frozen=True)
class AutoPolicyProfile:
    name: str
    transaction_paths: tuple[tuple[str, ...], ...]
    transaction_sheets: frozenset[str]
    scenario_sheets: frozenset[str]
    detail_sheets: frozenset[str]
    case_prefix: str = "TS"
    detail_count_from: tuple[tuple[str, str], ...] = ()

    def __post_init__(self) -> None:
        if not self.transaction_paths or any(not path for path in self.transaction_paths):
            raise ValueError("Auto Policy transaction paths must not be empty")

    def count_source(self, sheet_name: str) -> str:
        """Detail sheet whose selected count sizes this sheet (itself by default)."""
        sources = {sheet_key(sheet): sheet_key(source) for sheet, source in self.detail_count_from}
        return sources.get(sheet_key(sheet_name), sheet_key(sheet_name))


@dataclass(frozen=True)
class Transaction:
    scenario: int
    step: int
    transaction: str
    case_id: str


def plan_transactions(scenario_count: int, profile: AutoPolicyProfile) -> tuple[Transaction, ...]:
    if scenario_count < 1:
        raise ValueError("Auto Policy scenario count must be positive")
    return tuple(
        Transaction(scenario, step, transaction,
                    f"{profile.case_prefix}-{scenario:02d}-{step:02d}")
        for scenario in range(1, scenario_count + 1)
        for step, transaction in enumerate(
            profile.transaction_paths[(scenario - 1) % len(profile.transaction_paths)], 1
        )
    )


def scenario_count_from_plan(plan: tuple[Transaction, ...]) -> int:
    return max((transaction.scenario for transaction in plan), default=0)


def align_rows(
    rows: list[dict[str, Any]],
    plan: tuple[Transaction, ...],
    sheet_name: str,
    profile: AutoPolicyProfile,
    detail_count: int = 1,
) -> list[dict[str, Any]]:
    """Return copies aligned to a sheet's transaction/scenario cardinality."""
    if detail_count < 1:
        raise ValueError("Auto Policy detail count must be positive")
    kind = sheet_key(sheet_name)
    scenarios = scenario_count_from_plan(plan)
    if kind in {sheet_key(name) for name in profile.scenario_sheets}:
        targets = [(item, 0) for item in plan if item.step == 1]
    elif kind in {sheet_key(name) for name in profile.detail_sheets}:
        targets = [(item, detail) for item in plan for detail in range(1, detail_count + 1)]
    elif kind in {sheet_key(name) for name in profile.transaction_sheets}:
        targets = [(item, 0) for item in plan]
    else:
        raise ValueError(f"Unknown Auto Policy sheet: {sheet_name}")
    if len(rows) != len(targets):
        raise ValueError(f"{profile.name} {sheet_name} requires {len(targets)} rows, got {len(rows)}")
    aligned = []
    for row, (item, detail) in zip(rows, targets):
        case_id = f"{item.case_id}-{detail:02d}" if detail else item.case_id
        aligned.append({
            key: (case_id if normalize(key) in {"test case", "test case no"}
                  else item.transaction if normalize(key) in {"transaction type", "transactions"}
                  else value)
            for key, value in row.items()
        })
    return aligned
