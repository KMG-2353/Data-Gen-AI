"""Scenario overrides: per-scenario field values requested by the user, as data.

A plain-English scenario ("vehicle 2 is a trailer", "no hired vehicle coverage",
"pay by EFT pick-a-day") is translated - outside the runtime path - into
``Override`` records. Each pins one configured field for one scenario, and can
be narrowed to transaction names and detail positions (driver/vehicle number).

Contract (design §2 determinism boundary, slice S4 "instructions override rules"):

* An override is validated against the field contract **before generation**:
  the field must exist and not be structural (Test Case No / Transactions), a
  dropdown value is snapped to its canonical option, a pattern must match.
  Anything the rulebook could never emit is rejected, never "fixed later".
* A pinned cell beats rules, randomized picks, carry-forward and links. Rules
  and links that *read* the pinned cell still run, so dependents stay coherent
  (pin Type = trailer -> Use is blanked by its rule; pin a driver action ->
  Policy "Driver Change" is re-derived).
* Overrides apply in order; a later override wins for a cell both match.

This module is pure data logic: it imports only from the rulebook package.
"""
from __future__ import annotations

from dataclasses import dataclass
from difflib import get_close_matches
import re
from typing import Any, Iterable

from .configured import (
    Field, Rulebook, RulebookError, _case_parts, _is_case_header, _option_key,
)
from .primitives import is_no, is_yes

_TRANSACTION_HEADERS = frozenset({"transactions", "transactiontype"})


@dataclass(frozen=True)
class Override:
    scenario: int
    field: str
    value: Any
    transactions: tuple[str, ...] = ()  # empty = every transaction
    details: tuple[int, ...] = ()       # empty = every detail position


def _squash(text: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text).casefold())


def _is_structural(field: Field) -> bool:
    return _is_case_header(field.header) or _squash(field.header) in _TRANSACTION_HEADERS


def _resolve_field(book: Rulebook, name: Any) -> Field | None:
    by_id = {field.id: field for field in book.fields}
    if not isinstance(name, str):
        return None
    if name in by_id:
        return by_id[name]
    if "!" in name:  # "Sheet!Header" (case/spacing-insensitive)
        sheet, header = (_squash(part) for part in name.split("!", 1))
        matches = [f for f in book.fields if _squash(f.sheet) == sheet and _squash(f.header) == header]
        return matches[0] if len(matches) == 1 else None
    return None


def _canonical_value(field: Field, value: Any) -> tuple[Any, str | None]:
    """Return (canonical value, error) for ``value`` under the field contract."""
    if value is None or value == "":
        if field.required:
            return value, f"{field.id} is required and cannot be blank"
        return "", None
    if field.allowed_values:
        options = {_option_key(option): option for option in field.allowed_values}
        if _option_key(value) in options:
            value = options[_option_key(value)]
        elif set(options) == {"yes", "no"} and (is_yes(value) or is_no(value)):
            value = options["yes" if is_yes(value) else "no"]
        else:
            listed = " | ".join(str(option) for option in field.allowed_values)
            return value, f"{value!r} is not an allowed option for {field.id} (options: {listed})"
    if field.pattern is not None and re.fullmatch(field.pattern, str(value)) is None:
        return value, f"{value!r} does not match the {field.id} format {field.pattern}"
    return value, None


def parse_overrides(book: Rulebook, raw: Iterable[dict[str, Any]],
                    scenario_count: int | None = None) -> tuple[tuple[Override, ...], list[str]]:
    """Validate raw override dicts against ``book``; return (overrides, warnings).

    Raw shape: ``{"scenario": 1, "field": "<field id | Sheet!Header>", "value": ...,
    "transactions": [names]?, "details": [positions]?}``. Every problem is
    collected and raised together as one ``RulebookError``.
    """
    transaction_names = {_squash(name): name for path in book.transaction_paths for name in path}
    errors: list[str] = []
    warnings: list[str] = []
    overrides: list[Override] = []
    for number, item in enumerate(raw, 1):
        where = f"override {number}"
        before = len(errors)
        if not isinstance(item, dict):
            errors.append(f"{where}: must be an object")
            continue
        scenario = item.get("scenario")
        if type(scenario) is not int or scenario < 1 or (scenario_count is not None and scenario > scenario_count):
            limit = f" 1..{scenario_count}" if scenario_count is not None else " a positive integer"
            errors.append(f"{where}: scenario must be{limit}, got {scenario!r}")
            continue
        field = _resolve_field(book, item.get("field"))
        if field is None:
            close = get_close_matches(str(item.get("field")), [f.id for f in book.fields], n=3, cutoff=0.6)
            hint = f" (did you mean {', '.join(close)}?)" if close else ""
            errors.append(f"{where}: unknown field {item.get('field')!r}{hint}")
            continue
        if _is_structural(field):
            errors.append(f"{where}: {field.id} is structural (Test Case / transaction plan) and cannot be overridden")
            continue
        if "value" not in item:
            errors.append(f"{where}: {field.id} needs a value (use \"\" to leave it blank)")
            continue
        value, problem = _canonical_value(field, item["value"])
        if problem:
            errors.append(f"{where}: {problem}")
            continue
        transactions: list[str] = []
        for name in item.get("transactions") or ():
            if _squash(name) not in transaction_names:
                errors.append(f"{where}: unknown transaction {name!r} (known: {', '.join(sorted(set(transaction_names.values())))})")
            else:
                transactions.append(transaction_names[_squash(name)])
        details = list(item.get("details") or ())
        if details and field.sheet not in book.detail_sheets:
            errors.append(f"{where}: {field.id} is not on a detail sheet, so it takes no detail positions")
        elif any(type(detail) is not int or detail < 1 for detail in details):
            errors.append(f"{where}: detail positions must be positive integers, got {details!r}")
        if len(errors) > before:
            continue
        overrides.append(Override(scenario, field.id, value, tuple(transactions), tuple(details)))
        # Only an unconditional rule is a certain conflict before generation;
        # conditional rules and links are reported by apply_rulebook(conflicts=...).
        owners = [rule.id for rule in book.rules if rule.target == field.id and rule.when is None
                  and rule.value.get("literal", object()) != value]
        if owners:
            warnings.append(f"scenario {scenario}: {field.id} = {value!r} replaces the fixed rulebook "
                            f"rule(s) {', '.join(owners)}")
    if errors:
        raise RulebookError("invalid scenario overrides:\n- " + "\n- ".join(errors))
    return tuple(overrides), warnings


def _scenario_number(case_scenario: str) -> int | None:
    match = re.search(r"(\d+)$", case_scenario)
    return int(match.group(1)) if match else None


def _transaction_of(row: dict[str, Any], parts: tuple[str, str, str],
                    policy_transactions: dict[tuple[str, str], str]) -> str | None:
    for header, value in row.items():
        if _squash(header) in _TRANSACTION_HEADERS and value not in (None, ""):
            return str(value)
    return policy_transactions.get((parts[0], parts[1]))


def _matching_cells(book: Rulebook, rows_by_sheet: dict[str, list[dict[str, Any]]],
                    overrides: Iterable[Override]) -> dict[tuple[str, int, str], tuple[Override, str]]:
    """Map each pinned (sheet, row index, header) to its winning override and case ID."""
    fields = {field.id: field for field in book.fields}
    policy_transactions: dict[tuple[str, str], str] = {}
    for row in rows_by_sheet.get("Policy", ()):
        parts = _case_parts(row)
        transaction = _transaction_of(row, parts, {}) if parts else None
        if parts and transaction:
            policy_transactions[(parts[0], parts[1])] = transaction
    cells: dict[tuple[str, int, str], tuple[Override, str]] = {}
    for override in overrides:
        field = fields[override.field]
        for index, row in enumerate(rows_by_sheet.get(field.sheet, ())):
            parts = _case_parts(row)
            if parts is None or _scenario_number(parts[0]) != override.scenario:
                continue
            if override.transactions and _transaction_of(row, parts, policy_transactions) not in override.transactions:
                continue
            if override.details and (not parts[2] or int(parts[2]) not in override.details):
                continue
            case_id = next(str(value) for header, value in row.items() if _is_case_header(header) and value)
            cells[(field.sheet, index, field.header)] = (override, case_id)
    return cells


def apply_overrides(book: Rulebook, rows_by_sheet: dict[str, list[dict[str, Any]]],
                    overrides: Iterable[Override]) -> set[tuple[str, int, str]]:
    """Write every override into ``rows_by_sheet`` in place; return the pinned cells.

    Idempotent. Only rows whose Test Case ID matches the override's scenario,
    transaction and detail scope are touched.
    """
    cells = _matching_cells(book, rows_by_sheet, overrides)
    for (sheet, index, header), (override, _) in cells.items():
        rows_by_sheet[sheet][index][header] = override.value
    return set(cells)


def verify_overrides(book: Rulebook, data: dict[str, dict[str, Any]],
                     overrides: Iterable[Override]) -> list[dict[str, Any]]:
    """Check final workbook data against each override.

    status: ``pass`` (every scoped cell holds the value), ``fail`` (some cell
    differs - see ``mismatches``) or ``no_rows`` (the scope matched nothing,
    e.g. a transaction not on that scenario's path or a detail beyond the count).
    """
    overrides = tuple(overrides)
    rows_by_sheet = {sheet: payload["data"] for sheet, payload in data.items()}
    fields = {field.id: field for field in book.fields}
    winners = _matching_cells(book, rows_by_sheet, overrides)
    results = []
    for override in overrides:
        field = fields[override.field]
        mine = {key: case for key, (winner, case) in winners.items()
                if winner is override}
        mismatches = [
            {"case": case, "actual": rows_by_sheet[sheet][index].get(header)}
            for (sheet, index, header), case in mine.items()
            if rows_by_sheet[sheet][index].get(header) != override.value
        ]
        status = "no_rows" if not mine else ("fail" if mismatches else "pass")
        results.append({
            "scenario": override.scenario, "field": override.field, "sheet": field.sheet,
            "header": field.header, "value": override.value,
            "transactions": list(override.transactions), "details": list(override.details),
            "cells": len(mine), "status": status, "mismatches": mismatches,
        })
    return results


def override_prompt(book: Rulebook, overrides: Iterable[Override]) -> str:
    """Prompt fragment (dual-emit) so open fields the model writes fit the pinned values."""
    fields = {field.id: field for field in book.fields}
    by_scenario: dict[int, list[str]] = {}
    for override in overrides:
        field = fields[override.field]
        scope = [part for part in (
            ", ".join(override.transactions),
            ("detail " + ", ".join(map(str, override.details))) if override.details else "",
        ) if part]
        suffix = f" ({'; '.join(scope)})" if scope else ""
        by_scenario.setdefault(override.scenario, []).append(
            f'{field.sheet} "{field.header}" = "{override.value}"{suffix}')
    if not by_scenario:
        return ""
    lines = ["SCENARIO REQUIREMENTS (these values are enforced after generation; make the "
             "other fields of the same scenario consistent with them):"]
    lines += [f"- Scenario {number}: " + "; ".join(items) for number, items in sorted(by_scenario.items())]
    return "\n".join(lines)
