"""Safe, versioned field rules shared by line-of-business configurations.

Rulebooks contain data, never Python expressions. A loaded snapshot is retained
for the whole generation request so editing a file cannot change a running job.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from hashlib import sha256
import json
from pathlib import Path
import os
import random
import re
from typing import Any, Iterable

from .primitives import (
    column_seed, format_date_compact, is_no, is_yes, parse_date, parse_limit, shuffled_pick, spread_pick, to_number,
)


class RulebookError(ValueError):
    """An invalid rulebook or a generated record violating its contract."""


_ID = re.compile(r"^[a-z][a-z0-9_.-]*$")
# context.detail: the row's detail position from its Test Case ID (driver/vehicle number, 0 elsewhere).
_CONTEXT = frozenset({"context.driver_count", "context.vehicle_count", "context.detail"})
_OPERATORS = frozenset({"eq", "ne", "in", "not_in", "is_blank", "gt", "gte", "lt", "lte"})
_FORMATS = frozenset({"plain_integer", "mmddyyyy"})
_MAX_DIGITS = 18
_LINK_DETAILS = frozenset({"first", "same_or_first"})
_CHANGE_KINDS = ("add", "edit", "delete")
_COVERAGE_KINDS = ("none", "edit", "delete")
_CASE_PARTS = re.compile(r"^(.+?-\d+)-(\d+)(?:-(\d+))?$")


def _scalar(value: Any) -> bool:
    return value is None or isinstance(value, (str, int, float, bool))


@dataclass(frozen=True)
class Field:
    id: str
    sheet: str
    header: str
    allowed_values: tuple[Any, ...] = ()
    pattern: str | None = None
    required: bool = False
    required_when: dict[str, Any] | None = None
    snap_to_allowed: bool = False
    randomize: bool = False
    weights: tuple[int, ...] = ()
    format: str | None = None
    # The first transaction's value holds on every later transaction of the same
    # test case and detail position (a portal field not editable after issuance).
    scenario_constant: bool = False
    # Free text the portal caps (e.g. IRPM justifications, 35 characters): longer
    # values are cut at a word boundary and the limit is named in the model prompt.
    max_length: int | None = None
    # A list cell (e.g. DOC Listed Drivers): the model writes the items, the engine
    # keeps a deterministic number of them (see ``ListCount``).
    list_count: "ListCount | None" = None
    # One value per test case across every detail position and transaction: the
    # portal stores it once for the policy (2026-12-02: Optional BI, UM, UIM and PD
    # update on every vehicle at once). The first row's value holds before rules run.
    policy_level: bool = False
    # Explanation of a Yes/No question of the same sheet (field id): filled only when
    # the question is Yes; a Yes question without an explanation becomes No.
    explains: str | None = None
    # Free text kept to its first words (2026-12-03: Agent Remarks blank or one or two
    # words); the limit is named in the model prompt.
    max_words: int | None = None
    # A coverage limit never above another field of the same row (field id), compared
    # per person and per accident (``parse_limit``). A value above it becomes the last
    # listed option that fits (2026-12-08: Uninsured <= Optional BI, Underinsured <= Uninsured).
    at_most: str | None = None


@dataclass(frozen=True)
class ListCount:
    """How many items a list cell keeps: a per-row pick in ``minimum``..``maximum``,
    never more than the number in ``max_from`` (a field of the same row)."""
    separator: str
    minimum: int
    maximum: int
    max_from: str | None = None


@dataclass(frozen=True)
class AllocationPart:
    """One category of an ``Allocation``: up to ``maximum`` of the total goes into
    ``header``; when it gets a share, its ``note`` header (if any) holds ``text``."""
    header: str
    maximum: int
    note: str | None = None
    text: str = ""


@dataclass(frozen=True)
class Allocation:
    """A signed total split over ordered categories (schedule rating, e.g. the MCA IRPM
    Worksheet). Per row of ``sheet``: the total is a deterministic pick in ``minimum``..
    ``maximum`` (the first ``ranges`` entry whose condition holds replaces that range; a
    pinned total is split as given). A negative total fills the ``negative`` parts in
    order, each up to its maximum; a positive one the ``positive`` parts; the other side
    and the notes of unfilled parts are blank. ``blank_when`` leaves the total and every
    part blank. Values are whole numbers followed by ``suffix``; ``signed`` writes a plus
    sign on a positive total (``+5%``). ``same_sign_as`` names an earlier allocation whose
    total on the same row sets this one's side: never positive when that one is negative,
    never negative when it is positive (MCA: a transaction never mixes credit and debit)."""
    id: str
    sheet: str
    total: str
    minimum: int
    maximum: int
    ranges: tuple[tuple[dict[str, Any], int, int], ...]
    negative: tuple[AllocationPart, ...]
    positive: tuple[AllocationPart, ...]
    blank_when: dict[str, Any] | None = None
    suffix: str = ""
    signed: bool = False
    same_sign_as: str | None = None

    def headers(self) -> frozenset[str]:
        parts = self.negative + self.positive
        return frozenset({self.total} | {part.header for part in parts} | {part.note for part in parts if part.note})


@dataclass(frozen=True)
class Rule:
    id: str
    target: str
    when: dict[str, Any] | None
    value: dict[str, Any]


@dataclass(frozen=True)
class CarryForward:
    """Rows matching ``when`` repeat the previous transaction of the same test
    case (and detail position), except the transaction-owned ``keep`` fields."""
    sheet: str
    when: dict[str, Any]
    keep: frozenset[str]


@dataclass(frozen=True)
class Link:
    """Test-ID join across sheets of one transaction.

    ``copy``: the target takes the source field from the linked row (``first``
    detail, or the ``same_or_first`` detail position). ``any_nonblank``: the
    target is ``values[0]`` when any linked source row has the field filled,
    else ``values[1]``.
    """
    id: str
    target: str
    source: str
    mode: str
    detail: str = "first"
    values: tuple[Any, Any] = ("Yes", "No")
    # ``copy`` only: copy where this condition holds on the target row (fields of
    # the target sheet or Policy); elsewhere the target is blank.
    when: dict[str, Any] | None = None


@dataclass(frozen=True)
class DetailChangeSheet:
    """How one detail sheet shows a driver/vehicle Add, Edit or Delete."""
    sheet: str
    action: str                                      # header of the Add/Edit/Delete column
    transaction_type: str                            # header naming the row's transaction
    labels: tuple[tuple[str, str], ...]              # change kind -> action cell text
    edits: tuple[tuple[str, tuple[Any, ...]], ...]   # header -> options an Edit moves between


@dataclass(frozen=True)
class DetailChanges:
    """Driver/vehicle changes on later transactions (``structure.detail_changes``).

    Each listed transaction of a test case performs one change kind, rotating
    through ``rotation`` by test case number (and by occurrence within the path).
    Issuance always has the requested count. An Add creates one extra detail
    position (count + 1) from its row on; a Delete removes that extra position
    when an Add created it, otherwise the last requested position (count). The
    deleted position keeps its row on the Delete transaction. Edit marks detail 1
    and moves each ``edits`` field to a different option.

    ``back_dated`` maps a transaction to how many steps back its date lies (MCA: a
    Retroactive takes the date of the transaction before its predecessor). Its rows
    are the records of that transaction, with the values they had then, and the
    transaction after it continues from the one before it.
    """
    transactions: frozenset[str]
    rotation: tuple[str, ...]
    sheets: tuple[DetailChangeSheet, ...]
    back_dated: tuple[tuple[str, int], ...] = ()

    def steps_back(self, transaction: str, step_index: int) -> int | None:
        """Steps back to the transaction whose records a back-dated row shows (None: not back-dated)."""
        back = dict(self.back_dated).get(transaction)
        return back if back is not None and step_index >= back else None


@dataclass(frozen=True)
class CountLabel:
    """``structure.detail_count_label``: each row of the label fields states the detail
    records its transaction has, e.g. ``3 Driver & 2 Vehicle`` (rows on the Driver and
    Vehicle sheets for that test case and transaction, after rows are dropped)."""
    fields: tuple[tuple[str, str], ...]              # (sheet, header) written per transaction
    parts: tuple[tuple[str, str], ...]               # (detail sheet, noun), joined by " & "


@dataclass(frozen=True)
class ChangeMarker:
    """``change_markers``: the field is ``first`` on a test case's first transaction,
    ``changed`` on a later one where any ``watch`` value differs from the previous
    transaction, blank otherwise (MCA: IRPM Adjustment and IRPM Screen Add / Edit)."""
    sheet: str
    header: str
    watch: tuple[str, ...]
    first: str
    changed: str


@dataclass(frozen=True)
class CoverageChangeSheet:
    """How one optional coverage tab shows an Edit or Delete (``structure.coverage_changes``)."""
    sheet: str
    flag: str                                        # Policy header of the coverage's Yes/No flag
    flag_off: Any                                    # the flag's No option
    action: str                                      # header of the tab's Add/Edit/Delete column
    labels: tuple[tuple[str, str], ...]              # edit/delete -> action cell text
    cycle: tuple[str, ...] = ()                      # none/edit/delete by test case number
    follows: str | None = None                       # repeat this tab's change instead of a cycle
    delete_marker: str | None = None                 # header set to "Yes" on the Delete row
    edits: tuple[tuple[str, tuple[Any, ...]], ...] = ()  # header -> options an Edit moves through


@dataclass(frozen=True)
class CoverageChanges:
    """Edit / Delete of optional coverage tabs (2026-12-03 call).

    On the first ``transaction`` after issuance, each tab whose Policy flag is Yes
    on issuance takes the kind its ``cycle`` names for the test case number; a
    ``follows`` tab repeats its parent's change when its own flag is Yes. An Edit
    moves each ``edits`` field to the next listed option on that row (and on later
    rows that held the old value). A Delete sets the Policy flag to No from that
    transaction on, so the tab is blank afterwards.
    """
    transaction: str
    transaction_type: str                            # Policy header naming the transaction
    sheets: tuple[CoverageChangeSheet, ...]          # parents before the tabs that follow them


@dataclass(frozen=True)
class DetailPart:
    """A removable part of a detail record (e.g. a vehicle's second loss payee)."""
    filled: str                                      # header showing the record has the part
    marker: str                                      # header set to "Yes" on the delete row
    clear: tuple[str, ...]                           # headers blank on later transactions
    set: tuple[tuple[str, Any], ...] = ()            # header -> value on later transactions


@dataclass(frozen=True)
class PartDelete:
    """``structure.part_deletes``: on test cases chosen by ``cycle``, one record that
    exists before and after the first ``transaction`` drops its first ``parts`` entry
    it has (records in position order): the marker is Yes on that row, the part is
    gone from later transactions."""
    sheet: str
    transaction: str
    transaction_type: str                            # header naming the row's transaction
    cycle: tuple[bool, ...]
    parts: tuple[DetailPart, ...]


@dataclass(frozen=True)
class Rulebook:
    lob: str
    version: str
    digest: str
    fields: tuple[Field, ...]
    rules: tuple[Rule, ...]
    template_names: tuple[str, ...] = ()
    template_sheets: tuple[tuple[str, tuple[str, ...]], ...] = ()
    transaction_paths: tuple[tuple[str, ...], ...] = ()
    transaction_sheets: frozenset[str] = frozenset()
    scenario_sheets: frozenset[str] = frozenset()
    detail_sheets: frozenset[str] = frozenset()
    label: str = ""
    group: str = "Monoline"
    detail_counts: bool = False
    lookups: tuple[tuple[str, tuple[tuple[str, Any], ...]], ...] = ()
    detail_count_from: tuple[tuple[str, str], ...] = ()
    carry_forward: tuple[CarryForward, ...] = ()
    links: tuple[Link, ...] = ()
    # Template sheets the header workbook keeps hidden; exports keep them hidden too.
    hidden_sheets: tuple[str, ...] = ()
    detail_changes: DetailChanges | None = None
    # Order in which test cases take the transaction paths (path indexes, cycled
    # by test case number). Empty: one path after another.
    path_cycle: tuple[int, ...] = ()
    coverage_changes: CoverageChanges | None = None
    part_deletes: tuple[PartDelete, ...] = ()
    allocations: tuple[Allocation, ...] = ()
    count_label: CountLabel | None = None
    change_markers: tuple[ChangeMarker, ...] = ()


def scenario_path_index(path_count: int, path_cycle: tuple[int, ...], scenario: int) -> int:
    """Index of the transaction path that test case ``scenario`` (1-based) takes."""
    if path_cycle:
        return path_cycle[(scenario - 1) % len(path_cycle)]
    return (scenario - 1) % path_count


def _references(condition: Any, depth: int = 0) -> set[str]:
    if depth > 8 or not isinstance(condition, dict):
        raise RulebookError("invalid or deeply nested condition")
    if set(condition) == {"all"} or set(condition) == {"any"}:
        children = next(iter(condition.values()))
        if not isinstance(children, list) or not children:
            raise RulebookError("condition group must contain rules")
        return set().union(*(_references(item, depth + 1) for item in children))
    if set(condition) == {"not"}:
        return _references(condition["not"], depth + 1)
    if set(condition) != {"ref", "op", "value"} or condition.get("op") not in _OPERATORS:
        raise RulebookError("invalid condition operator or keys")
    if condition["op"] in {"in", "not_in"} and not isinstance(condition["value"], list):
        raise RulebookError("membership condition requires a list")
    if isinstance(condition["value"], list):
        if not all(_scalar(value) for value in condition["value"]):
            raise RulebookError("condition values must be scalar")
    elif not _scalar(condition["value"]):
        raise RulebookError("condition value must be scalar")
    if condition["op"] == "is_blank" and type(condition["value"]) is not bool:
        raise RulebookError("is_blank condition requires true or false")
    if not isinstance(condition["ref"], str):
        raise RulebookError("condition ref must be a field id")
    return {condition["ref"]}


def _ordered_rules(rules: tuple[Rule, ...]) -> tuple[Rule, ...]:
    targets = {rule.target for rule in rules}
    pending = list(rules)
    ordered: list[Rule] = []
    ready_targets: set[str] = set()
    while pending:
        ready = [rule for rule in pending if not ((
            (_references(rule.when) if rule.when else set())
            | ({rule.value["ref"]} if "ref" in rule.value else set())
        ) & (targets - ready_targets))]
        if not ready:
            raise RulebookError("rule dependency cycle")
        ordered.extend(ready)
        ready_targets.update(rule.target for rule in ready)
        pending = [rule for rule in pending if rule not in ready]
    return tuple(ordered)


def _parse_fields(items: list[Any]) -> tuple[Field, ...]:
    fields: list[Field] = []
    for item in items:
        if not isinstance(item, dict) or not all(isinstance(item.get(k), str) and item[k] for k in ("id", "sheet", "header")):
            raise RulebookError("invalid field definition")
        if not _ID.fullmatch(item["id"]):
            raise RulebookError("invalid field id")
        allowed = item.get("allowed_values", [])
        pattern = item.get("pattern")
        required = item.get("required", False)
        required_when = item.get("required_when")
        snap = item.get("snap_to_allowed", False)
        if type(snap) is not bool or (snap and not allowed):
            raise RulebookError(f"field {item['id']} snap_to_allowed needs allowed values")
        randomize = item.get("randomize", False)
        if type(randomize) is not bool or (randomize and not snap):
            raise RulebookError(f"field {item['id']} randomize needs snap_to_allowed")
        if not isinstance(allowed, list) or not all(_scalar(value) for value in allowed):
            raise RulebookError(f"field {item['id']} has invalid allowed values")
        weights = item.get("weights", [])
        if weights and (not randomize or not isinstance(weights, list) or len(weights) != len(allowed)
                        or not all(type(weight) is int and weight >= 0 for weight in weights)
                        or not sum(weights)):
            raise RulebookError(f"field {item['id']} weights need randomize and one non-negative integer per option")
        scenario_constant = item.get("scenario_constant", False)
        if type(scenario_constant) is not bool:
            raise RulebookError(f"field {item['id']} scenario_constant must be true or false")
        policy_level = item.get("policy_level", False)
        if type(policy_level) is not bool:
            raise RulebookError(f"field {item['id']} policy_level must be true or false")
        explains = item.get("explains")
        if explains is not None and not isinstance(explains, str):
            raise RulebookError(f"field {item['id']} explains must name a question field")
        value_format = item.get("format")
        if value_format is not None and value_format not in _FORMATS:
            raise RulebookError(f"field {item['id']} has unknown format")
        max_length = item.get("max_length")
        if max_length is not None and (type(max_length) is not int or max_length < 1):
            raise RulebookError(f"field {item['id']} max_length must be a positive integer")
        max_words = item.get("max_words")
        if max_words is not None and (type(max_words) is not int or max_words < 1):
            raise RulebookError(f"field {item['id']} max_words must be a positive integer")
        at_most = item.get("at_most")
        if at_most is not None and (not isinstance(at_most, str) or not allowed):
            raise RulebookError(f"field {item['id']} at_most must name a field and needs allowed values")
        if pattern is not None:
            if not isinstance(pattern, str):
                raise RulebookError(f"field {item['id']} has invalid format pattern")
            try:
                re.compile(pattern)
            except re.error as exc:
                raise RulebookError(f"field {item['id']} has invalid format pattern") from exc
        if type(required) is not bool or (required_when is not None and required):
            raise RulebookError(f"field {item['id']} has invalid required condition")
        if required_when is not None:
            _references(required_when)
        fields.append(Field(item["id"], item["sheet"], item["header"],
                            tuple(allowed), pattern, required, required_when, snap, randomize,
                            tuple(weights), value_format, scenario_constant, max_length,
                            _parse_list_count(item), policy_level, explains, max_words, at_most))
    ids = [field.id for field in fields]
    locations = [(field.sheet, field.header) for field in fields]
    if len(ids) != len(set(ids)) or len(locations) != len(set(locations)):
        raise RulebookError("duplicate field id or sheet/header mapping")
    by_id = {field.id: field for field in fields}
    for field in fields:
        question = by_id.get(field.explains) if field.explains else None
        if field.explains and (question is None or question.sheet != field.sheet
                               or {_option_key(option) for option in question.allowed_values} != {"yes", "no"}):
            raise RulebookError(f"field {field.id} explains must name a Yes/No question of {field.sheet}")
        cap = field.list_count.max_from if field.list_count else None
        if cap is not None and (cap not in by_id or by_id[cap].sheet != field.sheet):
            raise RulebookError(f"field {field.id} list_count max_from must be a field of {field.sheet}")
        if field.at_most is not None and (field.at_most not in by_id or field.at_most == field.id
                                          or by_id[field.at_most].sheet != field.sheet):
            raise RulebookError(f"field {field.id} at_most must name another field of {field.sheet}")
        for ref in _references(field.required_when) if field.required_when else ():
            if ref not in by_id and ref not in _CONTEXT:
                raise RulebookError(f"field {field.id} has unknown field {ref}")
            if ref in by_id and by_id[ref].sheet not in {field.sheet, "Policy"}:
                raise RulebookError(f"field {field.id} cannot read unrelated sheet {by_id[ref].sheet}")
    _capped_order(fields)  # rejects an at_most cycle
    return tuple(fields)


def _capped_order(fields: Iterable[Field]) -> tuple[Field, ...]:
    """``at_most`` fields, each after the field that bounds it when that one is capped too."""
    capped = {field.id: field for field in fields if field.at_most}
    ordered: list[Field] = []
    while capped:
        ready = [field for field in capped.values() if field.at_most not in capped]
        if not ready:
            raise RulebookError("at_most cycle")
        ordered.extend(ready)
        for field in ready:
            del capped[field.id]
    return tuple(ordered)


def _parse_list_count(item: dict[str, Any]) -> ListCount | None:
    raw = item.get("list_count")
    if raw is None:
        return None
    if (not isinstance(raw, dict) or set(raw) - {"separator", "min", "max", "max_from"}
            or not isinstance(raw.get("separator"), str) or not raw["separator"].strip(" ")
            or type(raw.get("min")) is not int or type(raw.get("max")) is not int
            or not 1 <= raw["min"] <= raw["max"]
            or not isinstance(raw.get("max_from", ""), str)):
        raise RulebookError(f"field {item['id']} list_count needs a separator and 1 <= min <= max")
    return ListCount(raw["separator"], raw["min"], raw["max"], raw.get("max_from") or None)


def _parse_rules(items: list[Any], by_id: dict[str, Field], lookup_names: set[str]) -> tuple[Rule, ...]:
    rules: list[Rule] = []
    for item in items:
        if not isinstance(item, dict) or not isinstance(item.get("id"), str) or not isinstance(item.get("target"), str):
            raise RulebookError("invalid rule definition")
        if item["target"] not in by_id:
            raise RulebookError(f"rule {item['id']} has unknown field target")
        value = item.get("value")
        if not isinstance(value, dict) or set(value) not in ({"literal"}, {"ref"}, {"ref", "lookup"}, {"cycle"},
                                                             {"cycle", "per"}, {"digits"}):
            raise RulebookError(f"rule {item['id']} needs a literal, field ref, lookup, cycle or digits")
        if "per" in value and value["per"] != "test_case":
            raise RulebookError(f"rule {item['id']} cycle per must be test_case")
        if "digits" in value and (type(value["digits"]) is not int or not 1 <= value["digits"] <= _MAX_DIGITS):
            raise RulebookError(f"rule {item['id']} digits must be a whole number from 1 to {_MAX_DIGITS}")
        if "literal" in value and not _scalar(value["literal"]):
            raise RulebookError(f"rule {item['id']} literal must be scalar")
        # A blank choice leaves the cell blank for that test case (2026-12-03: FreeForm on
        # 3 of 10 test cases), but a cycle must assign something.
        if "cycle" in value and (not isinstance(value["cycle"], list) or not value["cycle"] or
                                 not all(_scalar(choice) and choice is not None for choice in value["cycle"])
                                 or all(choice == "" for choice in value["cycle"])):
            raise RulebookError(f"rule {item['id']} cycle needs scalar choices, not all blank")
        if "ref" in value and not isinstance(value["ref"], str):
            raise RulebookError(f"rule {item['id']} ref must be a field id")
        if "lookup" in value and (not isinstance(value["lookup"], str) or value["lookup"] not in lookup_names):
            raise RulebookError(f"rule {item['id']} has unknown lookup")
        refs = (_references(item["when"]) if "when" in item else set()) | ({value["ref"]} if "ref" in value else set())
        for ref in refs:
            if ref not in by_id and ref not in _CONTEXT:
                raise RulebookError(f"rule {item['id']} has unknown field {ref}")
            if ref in by_id and by_id[ref].sheet not in {by_id[item["target"]].sheet, "Policy"}:
                raise RulebookError(f"rule {item['id']} cannot read unrelated sheet {by_id[ref].sheet}")
        rules.append(Rule(item["id"], item["target"], item.get("when"), value))
    if len({rule.id for rule in rules}) != len(rules):
        raise RulebookError("duplicate rule id")
    return _ordered_rules(tuple(rules))


def _parse_template(template: Any, fields: tuple[Field, ...]) -> tuple[tuple[str, ...], tuple[tuple[str, tuple[str, ...]], ...]]:
    if not isinstance(template, dict):
        raise RulebookError("template definition must be an object")
    names, sheets = template.get("filename_prefixes", []), template.get("sheets", {})
    if not isinstance(names, list) or not all(isinstance(name, str) and name for name in names):
        raise RulebookError("invalid template filename prefixes")
    if not isinstance(sheets, dict) or not all(
        isinstance(name, str) and isinstance(headers, list) and all(isinstance(header, str) for header in headers)
        for name, headers in sheets.items()
    ):
        raise RulebookError("invalid template sheet headers")
    if sheets:
        mapped = {(field.sheet, field.header) for field in fields}
        expected_locations = set()
        for sheet, headers in sheets.items():
            for index, header in enumerate(headers, 1):
                unique = f"{header} (Col {index})" if headers.count(header) > 1 else header
                expected_locations.add((sheet, unique))
        if mapped != expected_locations:
            raise RulebookError("field catalog does not match template headers")
    return tuple(names), tuple((name, tuple(headers)) for name, headers in sheets.items())


def _parse_hidden_sheets(template: Any, sheets: tuple[tuple[str, tuple[str, ...]], ...]) -> tuple[str, ...]:
    hidden = template.get("hidden_sheets", []) if isinstance(template, dict) else []
    names = {name for name, _ in sheets}
    if not isinstance(hidden, list) or not all(isinstance(name, str) and name in names for name in hidden):
        raise RulebookError("hidden_sheets must name template sheets")
    if hidden and len(set(hidden)) >= len(names):
        raise RulebookError("hidden_sheets cannot hide every template sheet")
    return tuple(dict.fromkeys(hidden))


def _parse_structure(structure: Any) -> tuple[tuple[tuple[str, ...], ...], dict[str, frozenset[str]]]:
    if not isinstance(structure, dict):
        raise RulebookError("structure must be an object")
    paths = structure.get("transaction_paths", [])
    if not isinstance(paths, list) or any(
        not isinstance(path, list) or not path or not all(isinstance(step, str) and step for step in path)
        for path in paths
    ):
        raise RulebookError("invalid transaction paths")
    groups = {}
    for group in ("transaction_sheets", "scenario_sheets", "detail_sheets"):
        names_in_group = structure.get(group, [])
        if not isinstance(names_in_group, list) or not all(isinstance(name, str) and name for name in names_in_group):
            raise RulebookError(f"invalid {group}")
        groups[group] = frozenset(names_in_group)
    all_groups = [name for names_in_group in groups.values() for name in names_in_group]
    if len(all_groups) != len(set(all_groups)):
        raise RulebookError("sheet appears in multiple structure groups")
    if paths and ("Policy" not in groups["transaction_sheets"] or
                  not groups["scenario_sheets"] or not groups["detail_sheets"]):
        raise RulebookError("transaction structure needs Policy, scenario and detail sheets")
    count_from = structure.get("detail_count_from", {})
    if not isinstance(count_from, dict) or not all(
        sheet in groups["detail_sheets"] and source in groups["detail_sheets"] and sheet != source
        and source in {"Driver", "Vehicle"}
        for sheet, source in count_from.items()
    ):
        raise RulebookError("detail_count_from must map a detail sheet to Driver or Vehicle")
    groups["detail_count_from"] = tuple(sorted(count_from.items()))
    cycle = structure.get("path_cycle", [])
    if not isinstance(cycle, list) or (cycle and (
            not all(type(index) is int and 0 <= index < len(paths) for index in cycle)
            or set(cycle) != set(range(len(paths))))):
        raise RulebookError("path_cycle must list transaction path indexes, each path at least once")
    groups["path_cycle"] = tuple(cycle)
    return tuple(tuple(path) for path in paths), groups


def _parse_ui(ui: Any, lob: str) -> tuple[str, str, bool]:
    if not isinstance(ui, dict):
        raise RulebookError("ui metadata must be an object")
    label, group, detail_counts = ui.get("label", lob), ui.get("group", "Monoline"), ui.get("detail_counts", False)
    if not isinstance(label, str) or not label or group not in {"Monoline", "Multiline"} or type(detail_counts) is not bool:
        raise RulebookError("invalid LOB display metadata")
    return label, group, detail_counts


def _parse_lookups(raw: Any) -> tuple[tuple[str, tuple[tuple[str, Any], ...]], ...]:
    if not isinstance(raw, dict):
        raise RulebookError("lookups must be an object")
    result = []
    for name, mapping in raw.items():
        if not isinstance(name, str) or not _ID.fullmatch(name) or not isinstance(mapping, dict) or not mapping:
            raise RulebookError("invalid lookup table")
        if not all(isinstance(key, str) and _scalar(value) for key, value in mapping.items()):
            raise RulebookError(f"lookup {name} needs string keys and scalar values")
        result.append((name, tuple(mapping.items())))
    return tuple(result)


def _parse_carry_forward(raw: Any, by_id: dict[str, Field]) -> tuple[CarryForward, ...]:
    if not isinstance(raw, list):
        raise RulebookError("carry_forward must be a list")
    result = []
    for item in raw:
        if not isinstance(item, dict) or set(item) != {"sheet", "when", "keep"}:
            raise RulebookError("carry_forward entries need sheet, when and keep")
        sheet, keep = item["sheet"], item["keep"]
        if not isinstance(sheet, str) or not any(field.sheet == sheet for field in by_id.values()):
            raise RulebookError("carry_forward names an unknown sheet")
        for ref in _references(item["when"]):
            if ref not in by_id or by_id[ref].sheet not in {sheet, "Policy"}:
                raise RulebookError(f"carry_forward for {sheet} has unknown or unrelated field {ref}")
        if not isinstance(keep, list) or not all(isinstance(ref, str) and ref in by_id and by_id[ref].sheet == sheet
                                                 for ref in keep):
            raise RulebookError(f"carry_forward for {sheet} keeps an unknown field")
        result.append(CarryForward(sheet, item["when"], frozenset(by_id[ref].header for ref in keep)))
    if len({entry.sheet for entry in result}) != len(result):
        raise RulebookError("carry_forward lists a sheet twice")
    return tuple(result)


def _parse_links(raw: Any, by_id: dict[str, Field]) -> tuple[Link, ...]:
    if not isinstance(raw, list):
        raise RulebookError("links must be a list")
    result = []
    for item in raw:
        if not isinstance(item, dict) or not isinstance(item.get("id"), str) or item.get("target") not in by_id:
            raise RulebookError("invalid link definition")
        modes = [mode for mode in ("copy", "any_nonblank") if mode in item]
        if len(modes) != 1 or item[modes[0]] not in by_id:
            raise RulebookError(f"link {item['id']} needs one known copy or any_nonblank source")
        mode, source, target = modes[0], item[modes[0]], item["target"]
        if by_id[source].sheet == by_id[target].sheet:
            raise RulebookError(f"link {item['id']} must join two different sheets")
        detail = item.get("detail", "first")
        values = item.get("values", ["Yes", "No"])
        allowed_keys = {"id", "target", mode} | ({"detail", "when"} if mode == "copy" else {"values"})
        if set(item) - allowed_keys or detail not in _LINK_DETAILS or not (
                isinstance(values, list) and len(values) == 2 and all(_scalar(value) for value in values)):
            raise RulebookError(f"link {item['id']} has invalid options")
        when = item.get("when")
        if when is not None:
            for ref in _references(when):
                if ref not in by_id or by_id[ref].sheet not in {by_id[target].sheet, "Policy"}:
                    raise RulebookError(f"link {item['id']} condition reads an unknown or unrelated field {ref}")
        result.append(Link(item["id"], target, source, mode, detail, tuple(values), when))
    if len({link.id for link in result}) != len(result) or len({link.target for link in result}) != len(result):
        raise RulebookError("link ids and targets must be unique")
    return tuple(result)


def _condition_on(condition: Any, by_id: dict[str, Field], sheet: str, owner: str) -> dict[str, Any]:
    """Validate a condition that reads fields of ``sheet``, Policy or the context."""
    for ref in _references(condition):
        if ref not in _CONTEXT and (ref not in by_id or by_id[ref].sheet not in {sheet, "Policy"}):
            raise RulebookError(f"{owner} condition reads an unknown or unrelated field {ref}")
    return condition


def _span(raw: Any, owner: str) -> tuple[int, int]:
    if (not isinstance(raw, list) or len(raw) != 2 or not all(type(value) is int for value in raw)
            or raw[0] > raw[1]):
        raise RulebookError(f"{owner} range must be [minimum, maximum] whole numbers")
    return raw[0], raw[1]


def _parse_allocations(raw: Any, by_id: dict[str, Field]) -> tuple[Allocation, ...]:
    if not isinstance(raw, list):
        raise RulebookError("allocations must be a list")
    result: list[Allocation] = []
    for item in raw:
        if (not isinstance(item, dict) or not isinstance(item.get("id"), str) or item.get("total") not in by_id
                or set(item) - {"id", "total", "range", "ranges", "blank_when", "suffix", "negative", "positive",
                                "signed", "same_sign_as"}):
            raise RulebookError("invalid allocation definition")
        owner = f"allocation {item['id']}"
        sheet = by_id[item["total"]].sheet
        minimum, maximum = _span(item.get("range"), owner)
        ranges = []
        for entry in item.get("ranges", []):
            if not isinstance(entry, dict) or set(entry) != {"when", "range"}:
                raise RulebookError(f"{owner} ranges need when and range")
            ranges.append((_condition_on(entry["when"], by_id, sheet, owner), *_span(entry["range"], owner)))
        blank_when = item.get("blank_when")
        if blank_when is not None:
            _condition_on(blank_when, by_id, sheet, owner)
        suffix = item.get("suffix", "")
        if not isinstance(suffix, str):
            raise RulebookError(f"{owner} suffix must be text")
        signed = item.get("signed", False)
        if type(signed) is not bool:
            raise RulebookError(f"{owner} signed must be true or false")
        leader = item.get("same_sign_as")
        if leader is not None and not any(earlier.id == leader and earlier.sheet == sheet for earlier in result):
            raise RulebookError(f"{owner} same_sign_as must name an earlier allocation of {sheet}")
        sides = {}
        for side in ("negative", "positive"):
            parts = []
            for part in item.get(side, []):
                if (not isinstance(part, dict) or set(part) - {"field", "max", "note", "text"}
                        or part.get("field") not in by_id or type(part.get("max")) is not int or part["max"] < 1
                        or ("note" in part) != ("text" in part) or not isinstance(part.get("text", ""), str)
                        or ("note" in part and part["note"] not in by_id)):
                    raise RulebookError(f"{owner} {side} parts need a known field, a positive max and a note with text")
                if any(by_id[ref].sheet != sheet for ref in (part["field"], part.get("note", part["field"]))):
                    raise RulebookError(f"{owner} parts must be fields of {sheet}")
                parts.append(AllocationPart(by_id[part["field"]].header, part["max"],
                                            by_id[part["note"]].header if "note" in part else None,
                                            part.get("text", "")))
            sides[side] = tuple(parts)
        for low, high in [(minimum, maximum)] + [(low, high) for _, low, high in ranges]:
            if -low > sum(part.maximum for part in sides["negative"]) or high > sum(
                    part.maximum for part in sides["positive"]):
                raise RulebookError(f"{owner} parts cannot hold the range {low}..{high}")
        allocation = Allocation(item["id"], sheet, by_id[item["total"]].header, minimum, maximum, tuple(ranges),
                                sides["negative"], sides["positive"], blank_when, suffix, signed, leader)
        amounts = [part.header for part in allocation.negative + allocation.positive]
        notes = {part.note for part in allocation.negative + allocation.positive if part.note}
        if len(set(amounts)) != len(amounts) or allocation.total in set(amounts) | notes or notes & set(amounts):
            raise RulebookError(f"{owner} uses a field twice")
        result.append(allocation)
    if len({allocation.id for allocation in result}) != len(result):
        raise RulebookError("duplicate allocation id")
    owned = [(allocation.sheet, header) for allocation in result for header in allocation.headers()]
    if len(owned) != len(set(owned)):
        raise RulebookError("two allocations write the same field")
    return tuple(result)


def _parse_detail_changes(raw: Any, by_id: dict[str, Field], paths: tuple[tuple[str, ...], ...],
                          detail_sheets: frozenset[str]) -> DetailChanges | None:
    if raw is None:
        return None
    if not isinstance(raw, dict) or not {"transactions", "rotation", "sheets"} <= set(raw) or set(raw) - {
            "transactions", "rotation", "sheets", "back_dated"}:
        raise RulebookError("detail_changes needs transactions, rotation and sheets (and optional back_dated)")
    transactions, rotation, sheets = raw["transactions"], raw["rotation"], raw["sheets"]
    later_steps = {step for path in paths for step in path[1:]}
    if not isinstance(transactions, list) or not transactions or not all(
            isinstance(name, str) and name in later_steps for name in transactions):
        raise RulebookError("detail_changes transactions must be later steps of a transaction path")
    if not isinstance(rotation, list) or not rotation or not all(kind in _CHANGE_KINDS for kind in rotation):
        raise RulebookError(f"detail_changes rotation must list {', '.join(_CHANGE_KINDS)}")
    if not isinstance(sheets, dict) or not sheets:
        raise RulebookError("detail_changes needs at least one detail sheet")
    parsed = []
    for sheet, spec in sheets.items():
        if sheet not in detail_sheets or not isinstance(spec, dict) or set(spec) - {"action", "transaction_type", "edit"}:
            raise RulebookError(f"detail_changes sheet {sheet} is not a configured detail sheet")
        action, kind_field = by_id.get(spec.get("action")), by_id.get(spec.get("transaction_type"))
        if action is None or kind_field is None or action.sheet != sheet or kind_field.sheet != sheet:
            raise RulebookError(f"detail_changes for {sheet} needs action and transaction_type fields of that sheet")
        options = {str(option).casefold(): option for option in action.allowed_values}
        if not all(kind in options for kind in _CHANGE_KINDS):
            raise RulebookError(f"detail_changes action field {action.id} must offer Add, Edit and Delete")
        edits = []
        for ref, choices in (spec.get("edit") or {}).items():
            field = by_id.get(ref)
            if field is None or field.sheet != sheet or not isinstance(choices, list) or len(choices) < 2 or not all(
                    choice in field.allowed_values for choice in choices):
                raise RulebookError(f"detail_changes edit {ref} needs two or more options of a {sheet} dropdown")
            edits.append((field.header, tuple(choices)))
        parsed.append(DetailChangeSheet(sheet, action.header, kind_field.header,
                                        tuple((kind, options[kind]) for kind in _CHANGE_KINDS), tuple(edits)))
    back_dated = raw.get("back_dated") or {}
    if not isinstance(back_dated, dict) or not all(
            isinstance(name, str) and name in later_steps and name not in transactions
            and type(back) is int and back >= 2 for name, back in back_dated.items()):
        raise RulebookError("detail_changes back_dated maps a later transaction without a change to 2+ steps back")
    return DetailChanges(frozenset(transactions), tuple(rotation), tuple(parsed), tuple(back_dated.items()))


def detail_change_plan(changes: DetailChanges, path: tuple[str, ...], scenario: int,
                       has_extra: bool = True, count: int = 2
                       ) -> tuple[tuple[str | None, ...], tuple[bool, ...], tuple[bool, ...]]:
    """Per step of ``path``: the change kind (or None), whether the extra detail
    position (count + 1) has a row, and whether the last requested position
    (``count``) has a row on that transaction.

    The ``k``-th change transaction of test case ``scenario`` performs
    ``rotation[(scenario - 1 + k) % len(rotation)]``. Issuance has exactly
    ``count`` positions (2026-11-30 call). An Add creates the extra position; a
    Delete removes it when an Add created it, else position ``count``. An Add
    while the extra position exists or without one (``has_extra`` False), and a
    Delete that would leave no driver/vehicle (``count`` 1), become an Edit.
    A ``back_dated`` transaction has the positions that existed after the
    transaction whose date it takes and changes nothing for the steps after it.
    """
    kinds: list[str | None] = [None] * len(path)
    for occurrence, step in enumerate(i for i, name in enumerate(path) if i and name in changes.transactions):
        kinds[step] = changes.rotation[(scenario - 1 + occurrence) % len(changes.rotation)]
    extra, last = False, True
    extra_rows: list[bool] = []
    last_rows: list[bool] = []
    after: list[tuple[bool, bool]] = []          # (extra, last) once each step is done
    for step, kind in enumerate(kinds):
        back = changes.steps_back(path[step], step)
        if back is not None:
            extra_rows.append(after[step - back][0])
            last_rows.append(after[step - back][1])
            after.append((extra, last))
            continue
        if (kind == "add" and (extra or not has_extra)) or (
                kind == "delete" and not extra and not (last and count > 1)):
            kind = kinds[step] = "edit"
        extra = extra or kind == "add"
        extra_rows.append(extra)
        last_rows.append(last)
        if kind == "delete":
            if extra:
                extra = False
            else:
                last = False
        after.append((extra, last))
    return tuple(kinds), tuple(extra_rows), tuple(last_rows)


def detail_change_target(kind: str | None, extra_row: bool, count: int) -> int:
    """Detail position a change marks: Add (and a Delete of an added record) the
    extra position, any other Delete the last requested one, an Edit detail 1."""
    if kind == "add" or (kind == "delete" and extra_row):
        return count + 1
    return count if kind == "delete" else 1


def detail_slot_count(book: Rulebook, sheet: str, driver_count: int, vehicle_count: int) -> int:
    """Detail positions generated per transaction for ``sheet`` (count, + 1 for changes)."""
    source = dict(book.detail_count_from).get(sheet, sheet)
    count = driver_count if source == "Driver" else vehicle_count if source == "Vehicle" else 1
    changes = book.detail_changes
    return count + (1 if changes and any(item.sheet == sheet for item in changes.sheets) else 0)


def _change_choices(ref: str, choices: Any, field: Field | None, sheet: str, where: str) -> tuple[str, tuple[Any, ...]]:
    """Validate an edit's option list: two or more non-blank scalars, on the dropdown if the field has one."""
    if field is None or field.sheet != sheet or not isinstance(choices, list) or len(choices) < 2 or not all(
            _scalar(choice) and choice not in (None, "") for choice in choices) or (
            field.allowed_values and not all(choice in field.allowed_values for choice in choices)):
        raise RulebookError(f"{where} edit {ref} needs two or more options of a {sheet} field")
    return field.header, tuple(choices)


def _parse_coverage_changes(raw: Any, by_id: dict[str, Field], paths: tuple[tuple[str, ...], ...],
                            transaction_sheets: frozenset[str]) -> CoverageChanges | None:
    if raw is None:
        return None
    if not isinstance(raw, dict) or set(raw) != {"transaction", "transaction_type", "sheets"}:
        raise RulebookError("coverage_changes needs transaction, transaction_type and sheets")
    later_steps = {step for path in paths for step in path[1:]}
    kind_field, sheets = by_id.get(raw["transaction_type"]), raw["sheets"]
    if not isinstance(raw["transaction"], str) or raw["transaction"] not in later_steps:
        raise RulebookError("coverage_changes transaction must be a later step of a transaction path")
    if kind_field is None or kind_field.sheet != "Policy":
        raise RulebookError("coverage_changes transaction_type must be a Policy field")
    if not isinstance(sheets, dict) or not sheets:
        raise RulebookError("coverage_changes needs at least one coverage sheet")
    parsed = []
    for sheet, spec in sheets.items():
        if (sheet not in transaction_sheets or sheet == "Policy" or not isinstance(spec, dict)
                or set(spec) - {"flag", "action", "cycle", "follows", "edit", "delete_marker"}):
            raise RulebookError(f"coverage_changes sheet {sheet} is not a configured coverage transaction sheet")
        flag, action = by_id.get(spec.get("flag")), by_id.get(spec.get("action"))
        if flag is None or flag.sheet != "Policy" or action is None or action.sheet != sheet:
            raise RulebookError(f"coverage_changes for {sheet} needs a Policy flag and an action field of that sheet")
        options = {str(option).casefold(): option for option in action.allowed_values}
        if not {"edit", "delete"} <= set(options):
            raise RulebookError(f"coverage_changes action field {action.id} must offer Edit and Delete")
        flag_options = {_option_key(option): option for option in flag.allowed_values}
        if flag.allowed_values and "no" not in flag_options:
            raise RulebookError(f"coverage_changes flag {flag.id} must be a Yes/No field")
        cycle, follows = spec.get("cycle"), spec.get("follows")
        if (cycle is None) == (follows is None):
            raise RulebookError(f"coverage_changes for {sheet} needs either a cycle or follows")
        if cycle is not None and (not isinstance(cycle, list) or not cycle
                                  or not all(kind in _COVERAGE_KINDS for kind in cycle)):
            raise RulebookError(f"coverage_changes cycle for {sheet} must list {', '.join(_COVERAGE_KINDS)}")
        if follows is not None and (follows == sheet or not isinstance(sheets.get(follows), dict)
                                    or "follows" in sheets[follows]):
            raise RulebookError(f"coverage_changes for {sheet} must follow another coverage sheet with a cycle")
        marker = by_id.get(spec["delete_marker"]) if "delete_marker" in spec else None
        if "delete_marker" in spec and (marker is None or marker.sheet != sheet):
            raise RulebookError(f"coverage_changes delete_marker for {sheet} must be a field of that sheet")
        edits = spec.get("edit") or {}
        if not isinstance(edits, dict):
            raise RulebookError(f"coverage_changes edit for {sheet} must map fields to options")
        parsed.append(CoverageChangeSheet(
            sheet, flag.header, flag_options.get("no", "No"), action.header,
            tuple((kind, options[kind]) for kind in ("edit", "delete")), tuple(cycle or ()), follows,
            marker.header if marker else None,
            tuple(_change_choices(ref, choices, by_id.get(ref), sheet, "coverage_changes")
                  for ref, choices in edits.items())))
    parents = [spec for spec in parsed if spec.follows is None]
    return CoverageChanges(raw["transaction"], kind_field.header,
                           tuple(parents + [spec for spec in parsed if spec.follows is not None]))


def coverage_change_kinds(changes: CoverageChanges, scenario: int) -> dict[str, str]:
    """Change kind (none/edit/delete) per coverage sheet for test case ``scenario`` (1-based),
    before checking whether the test case has the coverage."""
    kinds: dict[str, str] = {}
    for spec in changes.sheets:
        kinds[spec.sheet] = kinds[spec.follows] if spec.follows else spec.cycle[(scenario - 1) % len(spec.cycle)]
    return kinds


def _parse_part_deletes(raw: Any, by_id: dict[str, Field], paths: tuple[tuple[str, ...], ...],
                        detail_sheets: frozenset[str]) -> tuple[PartDelete, ...]:
    if raw is None:
        return ()
    if not isinstance(raw, list):
        raise RulebookError("part_deletes must be a list")
    later_steps = {step for path in paths for step in path[1:]}
    result = []
    for item in raw:
        if not isinstance(item, dict) or set(item) != {"sheet", "transaction", "transaction_type", "cycle", "parts"}:
            raise RulebookError("part_deletes entries need sheet, transaction, transaction_type, cycle and parts")
        sheet, kind_field = item["sheet"], by_id.get(item["transaction_type"])
        if sheet not in detail_sheets:
            raise RulebookError(f"part_deletes sheet {sheet} is not a configured detail sheet")
        if not isinstance(item["transaction"], str) or item["transaction"] not in later_steps:
            raise RulebookError("part_deletes transaction must be a later step of a transaction path")
        if kind_field is None or kind_field.sheet != sheet:
            raise RulebookError(f"part_deletes transaction_type must be a {sheet} field")
        cycle = item["cycle"]
        if not isinstance(cycle, list) or not cycle or not all(type(flag) is bool for flag in cycle) or not any(cycle):
            raise RulebookError("part_deletes cycle must list true/false per test case, at least one true")
        parts = item["parts"]
        if not isinstance(parts, list) or not parts:
            raise RulebookError("part_deletes needs at least one part")
        parsed = []
        for part in parts:
            if not isinstance(part, dict) or set(part) - {"filled", "marker", "clear", "set"} or not {
                    "filled", "marker", "clear"} <= set(part):
                raise RulebookError("part_deletes parts need filled, marker and clear")
            refs = [part["filled"], part["marker"], *(part["clear"] if isinstance(part["clear"], list) else [None])]
            if not part["clear"] or not all(ref in by_id and by_id[ref].sheet == sheet for ref in refs):
                raise RulebookError(f"part_deletes part fields must be fields of {sheet}")
            assigned = part.get("set") or {}
            if not isinstance(assigned, dict):
                raise RulebookError("part_deletes set must map fields to values")
            values = []
            for ref, value in assigned.items():
                field = by_id.get(ref)
                if field is None or field.sheet != sheet or not _scalar(value) or (
                        field.allowed_values and value not in field.allowed_values):
                    raise RulebookError(f"part_deletes set {ref} needs a {sheet} field and one of its options")
                values.append((field.header, value))
            parsed.append(DetailPart(by_id[part["filled"]].header, by_id[part["marker"]].header,
                                     tuple(by_id[ref].header for ref in part["clear"]), tuple(values)))
        result.append(PartDelete(sheet, item["transaction"], kind_field.header, tuple(cycle), tuple(parsed)))
    return tuple(result)


def _parse_count_label(raw: Any, by_id: dict[str, Field], detail_sheets: frozenset[str]) -> CountLabel | None:
    if raw is None:
        return None
    if not isinstance(raw, dict) or set(raw) != {"fields", "parts"}:
        raise RulebookError("detail_count_label needs fields and parts")
    fields, parts = raw["fields"], raw["parts"]
    if not isinstance(fields, list) or not fields or not all(isinstance(ref, str) and ref in by_id for ref in fields):
        raise RulebookError("detail_count_label fields must be known field IDs")
    if not isinstance(parts, list) or not parts or not all(
            isinstance(part, list) and len(part) == 2 and part[0] in detail_sheets
            and isinstance(part[1], str) and part[1] for part in parts):
        raise RulebookError("detail_count_label parts must be [detail sheet, noun] pairs")
    return CountLabel(tuple((by_id[ref].sheet, by_id[ref].header) for ref in fields),
                      tuple((sheet, noun) for sheet, noun in parts))


def _parse_change_markers(raw: Any, by_id: dict[str, Field], transaction_sheets: frozenset[str]
                          ) -> tuple[ChangeMarker, ...]:
    if not isinstance(raw, list):
        raise RulebookError("change_markers must be a list")
    result = []
    for item in raw:
        if not isinstance(item, dict) or set(item) != {"field", "watch", "first", "changed"}:
            raise RulebookError("change_markers entries need field, watch, first and changed")
        field = by_id.get(item["field"])
        if field is None or field.sheet not in transaction_sheets:
            raise RulebookError("a change marker must be a field of a transaction sheet")
        watch = item["watch"]
        if not isinstance(watch, list) or not watch or not all(
                ref in by_id and by_id[ref].sheet == field.sheet and ref != item["field"] for ref in watch):
            raise RulebookError(f"change marker {field.id} must watch other fields of {field.sheet}")
        for key in ("first", "changed"):
            value = item[key]
            if not isinstance(value, str) or not value or (field.allowed_values and value not in field.allowed_values):
                raise RulebookError(f"change marker {field.id} {key} must be one of its options")
        result.append(ChangeMarker(field.sheet, field.header, tuple(by_id[ref].header for ref in watch),
                                   item["first"], item["changed"]))
    if len({(marker.sheet, marker.header) for marker in result}) != len(result):
        raise RulebookError("change_markers lists a field twice")
    return tuple(result)


def load_rulebook(path: Path) -> Rulebook:
    """Parse and validate a local rulebook file before generation begins."""
    raw = path.read_bytes()
    try:
        data = json.loads(raw)
    except (ValueError, UnicodeError) as exc:
        raise RulebookError("rulebook is not valid JSON") from exc
    if not isinstance(data, dict) or not isinstance(data.get("lob"), str) or not isinstance(data.get("version"), str) or not data["version"]:
        raise RulebookError("rulebook needs lob and version")
    if not re.fullmatch(r"[A-Z][A-Z0-9_]{1,19}", data["lob"]):
        raise RulebookError("invalid rulebook LOB")
    if not isinstance(data.get("fields"), list) or not isinstance(data.get("rules"), list):
        raise RulebookError("rulebook needs fields and rules lists")
    fields = _parse_fields(data["fields"])
    by_id = {field.id: field for field in fields}
    lookups = _parse_lookups(data.get("lookups", {}))
    rules = _parse_rules(data["rules"], by_id, {name for name, _ in lookups})
    names, sheets = _parse_template(data.get("template", {}), fields)
    hidden = _parse_hidden_sheets(data.get("template", {}), sheets)
    paths, groups = _parse_structure(data.get("structure", {}))
    label, group, detail_counts = _parse_ui(data.get("ui", {}), data["lob"])
    carry_forward = _parse_carry_forward(data.get("carry_forward", []), by_id)
    detail_changes = _parse_detail_changes(data.get("structure", {}).get("detail_changes"), by_id,
                                           paths, groups["detail_sheets"])
    coverage_changes = _parse_coverage_changes(data.get("structure", {}).get("coverage_changes"), by_id,
                                               paths, groups["transaction_sheets"])
    part_deletes = _parse_part_deletes(data.get("structure", {}).get("part_deletes"), by_id,
                                       paths, groups["detail_sheets"])
    links = _parse_links(data.get("links", []), by_id)
    if {link.target for link in links} & {rule.target for rule in rules}:
        raise RulebookError("a field cannot be both a rule target and a link target")
    allocations = _parse_allocations(data.get("allocations", []), by_id)
    allocated = {(allocation.sheet, header) for allocation in allocations for header in allocation.headers()}
    if any((by_id[target].sheet, by_id[target].header) in allocated
           for target in [rule.target for rule in rules] + [link.target for link in links]):
        raise RulebookError("a field an allocation writes cannot be a rule or link target")
    count_label = _parse_count_label(data.get("structure", {}).get("detail_count_label"), by_id,
                                     groups["detail_sheets"])
    change_markers = _parse_change_markers(data.get("change_markers", []), by_id, groups["transaction_sheets"])
    owned = {(by_id[target].sheet, by_id[target].header) for target in
             [rule.target for rule in rules] + [link.target for link in links]} | allocated
    written = list(count_label.fields if count_label else ()) + [(m.sheet, m.header) for m in change_markers]
    if any(cell in owned for cell in written) or len(set(written)) != len(written):
        raise RulebookError("a count label or change marker field cannot have another owner")
    return Rulebook(data["lob"], data["version"], sha256(raw).hexdigest(), fields,
                    rules, names, sheets, paths, groups["transaction_sheets"],
                    groups["scenario_sheets"], groups["detail_sheets"], label, group, detail_counts, lookups,
                    groups["detail_count_from"], carry_forward, links, hidden, detail_changes,
                    groups["path_cycle"], coverage_changes, part_deletes, allocations, count_label,
                    change_markers)


def _rulebook_root() -> Path:
    configured = os.environ.get("DATA_RULEBOOK_DIR", "").strip()
    return Path(configured) if configured else Path(__file__).resolve().parents[2] / "rulebooks"


def active_rulebook(lob: str) -> Rulebook | None:
    """Select a local approved configuration; user text never becomes a path."""
    if not isinstance(lob, str) or not re.fullmatch(r"[A-Z][A-Z0-9_]{1,19}", lob):
        raise RulebookError("invalid LOB")
    path = _rulebook_root() / f"{lob.lower()}.json"
    if not path.is_file():
        return None
    book = load_rulebook(path)
    if book.lob != lob:
        raise RulebookError("rulebook LOB does not match its registry filename")
    return book


def available_rulebooks() -> tuple[Rulebook, ...]:
    """Discover approved local LOB files; draft files use another directory."""
    root = _rulebook_root()
    if not root.is_dir():
        return ()
    books = tuple(book for path in sorted(root.glob("*.json"))
                  if re.fullmatch(r"[a-z][a-z0-9_]{1,19}", path.stem)
                  if (book := active_rulebook(path.stem.upper())) is not None)
    labels = [book.label.casefold() for book in books]
    if len(labels) != len(set(labels)):
        raise RulebookError("configured LOB display labels must be unique")
    return books


def rulebook_for_filename(filename: str) -> Rulebook | None:
    key = re.sub(r"[^a-z0-9]+", " ", Path(filename).stem.casefold()).strip()
    candidates = [(len(prefix), book) for book in available_rulebooks()
                  for name in book.template_names
                  if (prefix := re.sub(r"[^a-z0-9]+", " ", name.casefold()).strip()) and key.startswith(prefix)]
    if not candidates:
        return None
    longest = max(length for length, _ in candidates)
    matches = {book.lob: book for length, book in candidates if length == longest}
    if len(matches) != 1:
        raise RulebookError("template filename matches multiple LOBs")
    return next(iter(matches.values()))


def validate_template(book: Rulebook, filename: str, headers_by_sheet: dict[str, list[str]]) -> None:
    """Check official template revisions while preserving legacy ad hoc uploads."""
    def key(value: str) -> str:
        return re.sub(r"[^a-z0-9]+", " ", value.casefold()).strip()
    filename_key = key(Path(filename).stem)
    if not any(filename_key.startswith(key(prefix)) for prefix in book.template_names):
        return
    expected = dict(book.template_sheets)
    if set(headers_by_sheet) != set(expected):
        missing = sorted(set(expected) - set(headers_by_sheet))
        extra = sorted(set(headers_by_sheet) - set(expected))
        raise RulebookError(f"template sheet change requires review: missing={missing}, new={extra}")
    for sheet, headers in expected.items():
        if tuple(headers_by_sheet[sheet]) != headers:
            raise RulebookError(f"template headers changed in {sheet}; update field mapping before generation")


def _case_id(row: dict[str, Any]) -> str | None:
    for header, value in row.items():
        if re.sub(r"[^a-z0-9]", "", header.casefold()) in {"testcase", "testcaseno"} and value:
            parts = str(value).strip().split("-")
            return "-".join(parts[:3]) if len(parts) >= 3 else None
    return None


def _read(ref: str, fields: dict[str, Field], row: dict[str, Any], sheet: str,
          policy_row: dict[str, Any] | None, context: dict[str, int]) -> Any:
    if ref == "context.detail":
        parts = _case_parts(row)
        return int(parts[2]) if parts and parts[2] else 0
    if ref.startswith("context."):
        return context[ref]
    field = fields[ref]
    source = row if field.sheet == sheet else policy_row
    if source is None:
        raise RulebookError(f"missing policy row for {sheet} rule referencing {ref}")
    if field.header not in source:
        raise RulebookError(f"missing generated field {field.sheet}!{field.header}")
    return source.get(field.header)


def _fires(condition: dict[str, Any] | None, fields: dict[str, Field], row: dict[str, Any],
           sheet: str, policy_row: dict[str, Any] | None, context: dict[str, int]) -> bool:
    if condition is None:
        return True
    if "all" in condition:
        return all(_fires(item, fields, row, sheet, policy_row, context) for item in condition["all"])
    if "any" in condition:
        return any(_fires(item, fields, row, sheet, policy_row, context) for item in condition["any"])
    if "not" in condition:
        return not _fires(condition["not"], fields, row, sheet, policy_row, context)
    actual, expected, op = _read(condition["ref"], fields, row, sheet, policy_row, context), condition["value"], condition["op"]
    if op == "eq": return actual == expected
    if op == "ne": return actual != expected
    if op == "in": return actual in expected
    if op == "not_in": return actual not in expected
    if op == "is_blank": return (actual is None or actual == "") == bool(expected)
    if actual is None or not isinstance(actual, (int, float)) or not isinstance(expected, (int, float)):
        return False
    return {"gt": actual > expected, "gte": actual >= expected, "lt": actual < expected, "lte": actual <= expected}[op]


def _option_key(value: Any) -> str:
    """Compare dropdown options ignoring case, spaces, "$" and thousands commas."""
    return re.sub(r"[\s,$]", "", str(value).casefold())


def snap_to_allowed(value: Any, allowed: tuple[Any, ...], row_index: int, header: str) -> Any:
    """Return the canonical allowed option for ``value`` (idempotent).

    Blank stays blank. A format variant ("1000", "$30/30 Days", "Y") maps to its
    option; anything else is replaced by a deterministic per-row pick so a cell
    can never leave the approved list.
    """
    if value is None or value == "":
        return value
    wanted = _option_key(value)
    for option in allowed:
        if _option_key(option) == wanted:
            return option
    yes_no = {_option_key(option): option for option in allowed}
    if set(yes_no) == {"yes", "no"}:
        # "Yes - small quantities of fuel" answers the question: keep its leading word.
        leading = re.split(r"[^a-z]+", str(value).strip().casefold(), maxsplit=1)[0]
        for answer in (value, leading):
            if is_yes(answer) or is_no(answer):
                return yes_no["yes" if is_yes(answer) else "no"]
    return spread_pick(row_index, allowed, seed=column_seed(header))


def keep_dropdowns(book: Rulebook, merged: dict[str, dict[str, Any]],
                   fallback: dict[str, dict[str, Any]]) -> dict[str, dict[str, Any]]:
    """After an export-time merge, keep each snap_to_allowed cell on its list.

    A merged value that is a format variant of an option becomes that option;
    one that is not an option is replaced by the already-validated ``fallback``
    cell from the same row, so external data can never bypass a dropdown. A
    ``randomize`` field always keeps its generated pick: its value comes from the
    template list, never from the external data.
    """
    for field in book.fields:
        if not field.snap_to_allowed or field.sheet not in merged:
            continue
        keys = {_option_key(option): option for option in field.allowed_values}
        rows = merged[field.sheet]["data"]
        for row, original in zip(rows, fallback.get(field.sheet, {}).get("data", ())):
            value = row.get(field.header)
            if field.randomize and field.header in original:
                row[field.header] = original[field.header]
                continue
            if value is None or value == "" or field.header not in row:
                continue
            row[field.header] = keys.get(_option_key(value), original.get(field.header, ""))
    return merged


def prompt_constraints(book: Rulebook, sheet: str) -> str:
    """Prompt fragment naming each dropdown field's exact options and each length cap for ``sheet``."""
    lines = [
        f'- "{field.header}" must be exactly one of: ' + " | ".join(str(option) for option in field.allowed_values)
        for field in book.fields if field.sheet == sheet and field.allowed_values
    ]
    limits = [f'- "{field.header}" must be at most {field.max_length} characters'
              for field in book.fields if field.sheet == sheet and field.max_length] + [
        f'- "{field.header}" must be blank or at most {field.max_words} words'
        for field in book.fields if field.sheet == sheet and field.max_words]
    lists = [f'- "{field.header}": write {field.list_count.maximum} distinct full names separated by '
             f'"{field.list_count.separator}" (the count kept is set automatically)'
             for field in book.fields if field.sheet == sheet and field.list_count]
    headers = {field.id: field.header for field in book.fields}
    caps = [f'- "{field.header}" must not exceed "{headers[field.at_most]}" (per person and per accident)'
            for field in book.fields if field.sheet == sheet and field.at_most]
    explained = [f'- "{field.header}": explain only when "{headers[field.explains]}" is Yes; otherwise leave it blank'
                 for field in book.fields if field.sheet == sheet and field.explains]
    parts = (["Use only these dropdown options (copy the text exactly):\n" + "\n".join(lines)] if lines else []) + (
        ["Keep these free-text fields short:\n" + "\n".join(limits)] if limits else []) + (
        ["List fields:\n" + "\n".join(lists)] if lists else []) + (
        ["Explanations:\n" + "\n".join(explained)] if explained else []) + (
        ["Coverage limits:\n" + "\n".join(caps)] if caps else [])
    return "\n".join(parts)


def _list_items(value: Any, separator: str) -> list[str]:
    """Distinct items of a list cell, split on its separator, ";", "," or a line break."""
    parts = re.split("|".join(map(re.escape, {separator.strip(), ";", ",", "\n"})), str(value))
    return list(dict.fromkeys(part.strip() for part in parts if part.strip()))


def _limit_lists(book: Rulebook, output: dict[str, dict[str, Any]], fields: dict[str, Field],
                 seed: int, pinned: frozenset[tuple[str, int, str]]) -> None:
    """Keep a deterministic number of items in each ``list_count`` cell (idempotent).

    The count is a per-row pick in min..max, capped by the ``max_from`` number of
    the same row; a cell with fewer items keeps them all.
    """
    for field in book.fields:
        spec, payload = field.list_count, output.get(field.sheet)
        if spec is None or payload is None:
            continue
        cap_header = fields[spec.max_from].header if spec.max_from else None
        for row_index, row in enumerate(payload["data"]):
            value = row.get(field.header)
            if value in (None, "") or (field.sheet, row_index, field.header) in pinned:
                continue
            high = spec.maximum
            cap = to_number(row.get(cap_header)) if cap_header else None
            if cap is not None:
                high = max(1, min(high, int(cap)))
            low = min(spec.minimum, high)
            wanted = shuffled_pick(row_index, tuple(range(low, high + 1)),
                                   seed=seed * 101 + column_seed(field.header))
            row[field.header] = spec.separator.join(_list_items(value, spec.separator)[:wanted])


def _is_case_header(header: str) -> bool:
    return re.sub(r"[^a-z0-9]", "", header.casefold()) in {"testcase", "testcaseno"}


def _case_parts(row: dict[str, Any]) -> tuple[str, str, str] | None:
    """(scenario, transaction step, detail) of a row's Test Case ID, or None."""
    for header, value in row.items():
        if _is_case_header(header) and value:
            match = _CASE_PARTS.fullmatch(str(value).strip())
            return (match.group(1), match.group(2), match.group(3) or "") if match else None
    return None


def _hold_scenario_constants(book: Rulebook, output: dict[str, dict[str, Any]],
                             pinned: frozenset[tuple[str, int, str]] = frozenset()) -> None:
    """Copy each ``scenario_constant`` field's first-transaction value to the later
    transactions of the same test case and detail position, and each ``policy_level``
    field's first value to every row of the test case (pinned cells keep theirs)."""
    for field in book.fields:
        payload = output.get(field.sheet)
        if not (field.scenario_constant or field.policy_level) or payload is None:
            continue
        first: dict[tuple[str, str], Any] = {}
        for row_index, row in enumerate(payload["data"]):
            parts = _case_parts(row)
            if parts is None or field.header not in row:
                continue
            key = (parts[0], "" if field.policy_level else parts[2])
            if key not in first:
                first[key] = row[field.header]
            elif (field.sheet, row_index, field.header) not in pinned:
                row[field.header] = first[key]


def _blank(value: Any) -> bool:
    return value is None or str(value).strip() == ""


def _pair_explanations(book: Rulebook, output: dict[str, dict[str, Any]],
                       pinned: frozenset[tuple[str, int, str]] = frozenset()) -> None:
    """Keep each ``explains`` field consistent with its Yes/No question (idempotent):
    the explanation is blank unless the question is Yes, and a Yes question
    without an explanation becomes No. Pinned cells keep their value."""
    by_id = {field.id: field for field in book.fields}
    for field in book.fields:
        payload = output.get(field.sheet)
        if field.explains is None or payload is None:
            continue
        question = by_id[field.explains]
        options = {_option_key(option): option for option in question.allowed_values}
        for row_index, row in enumerate(payload["data"]):
            if field.header not in row or question.header not in row:
                continue
            answer, text = row[question.header], row[field.header]
            if is_yes(answer) and _blank(text) and (field.sheet, row_index, question.header) not in pinned:
                row[question.header] = answer = options["no"]
            if not is_yes(answer) and text not in (None, "") and (field.sheet, row_index, field.header) not in pinned:
                row[field.header] = ""


def _scenario_number(case: str) -> int | None:
    digits = re.sub(r"\D", "", case.rsplit("-", 1)[-1])
    return int(digits) if digits else None


def _digits(count: int, seed: int, field_id: str, row: dict[str, Any], row_index: int) -> str:
    """A ``count``-digit number (first digit 1-9), one per test case for a generation seed."""
    parts = _case_parts(row)
    key = parts[0] if parts else f"row{row_index}"
    return str(random.Random(f"{seed}:{field_id}:{key}").randint(10 ** (count - 1), 10 ** count - 1))


def _weighted_pool(field: Field) -> tuple[Any, ...]:
    if not field.weights:
        return field.allowed_values
    return tuple(option for option, weight in zip(field.allowed_values, field.weights) for _ in range(weight))


def _truncate(value: Any, limit: int | None) -> Any:
    """Cut text longer than ``limit`` at the last word boundary (idempotent)."""
    if limit is None or value is None or len(str(value)) <= limit:
        return value
    text = str(value)[:limit + 1]
    cut = text.rfind(" ")
    text = (text[:cut] if cut > 0 else text[:limit]).rstrip(" ,;:-")
    return text[:limit]


def _truncate_words(value: Any, limit: int | None) -> Any:
    """Keep the first ``limit`` words of free text, without trailing punctuation (idempotent)."""
    if limit is None or value is None or value == "":
        return value
    return " ".join(str(value).split()[:limit]).rstrip(" .,;:-!?")


def _format(value: Any, value_format: str | None) -> Any:
    """Idempotent canonical form for a formatted field; unparseable text is kept."""
    if value_format == "plain_integer" and value not in (None, ""):
        number = to_number(value)
        return value if number is None else int(round(number))
    if value_format == "mmddyyyy" and value not in (None, ""):
        day = value.date() if isinstance(value, datetime) else value if isinstance(value, date) else parse_date(value)
        return value if day is None else format_date_compact(day)
    return value


def _apply_rules(book: Rulebook, output: dict[str, dict[str, Any]], fields: dict[str, Field],
                 policies: dict[str | None, dict[str, Any]], context: dict[str, int],
                 pinned: frozenset[tuple[str, int, str]] = frozenset(),
                 conflicts: list[dict[str, Any]] | None = None,
                 owned: frozenset[tuple[str, int, str]] = frozenset(), seed: int = 0) -> None:
    """Apply rules in place. ``pinned`` cells (overrides) keep their value and
    report the rule they beat; ``owned`` cells (engine-set detail changes) are
    skipped silently. A ``cycle`` on a transaction sheet advances once per test
    case (by its Test Case number, so paths may differ in length); ``digits``
    gives one number per test case for ``seed``."""
    lookups = {name: dict(pairs) for name, pairs in book.lookups}
    for sheet in sorted(output, key=lambda name: (name != "Policy", name)):
        payload = output[sheet]
        sheet_rules = [rule for rule in book.rules if fields[rule.target].sheet == sheet]
        for row_index, row in enumerate(payload["data"], start=2):
            policy_row = row if sheet == "Policy" else policies.get(_case_id(row))
            assigned: dict[str, Any] = {}
            for rule in sheet_rules:
                target = fields[rule.target].header
                if target not in row:
                    if target in payload.get("unique_headers", ()):
                        raise RulebookError(f"missing generated field {sheet}!{target} row {row_index}")
                    continue
                if not _fires(rule.when, fields, row, sheet, policy_row, context):
                    continue
                if "literal" in rule.value:
                    value = rule.value["literal"]
                elif "cycle" in rule.value:
                    choice_index = row_index - 2
                    transaction_sheet = sheet in book.transaction_sheets and book.transaction_paths
                    if transaction_sheet or rule.value.get("per") == "test_case":
                        parts = _case_parts(row)
                        number = _scenario_number(parts[0]) if parts else None
                        if number:
                            choice_index = number - 1
                        elif transaction_sheet:
                            choice_index //= len(book.transaction_paths[0])
                    value = rule.value["cycle"][choice_index % len(rule.value["cycle"])]
                elif "digits" in rule.value:
                    value = _digits(rule.value["digits"], seed, rule.target, row, row_index)
                else:
                    value = _read(rule.value["ref"], fields, row, sheet, policy_row, context)
                if "lookup" in rule.value:
                    table = lookups[rule.value["lookup"]]
                    if str(value) not in table:
                        raise RulebookError(f"no lookup value for {rule.id} at {sheet} row {row_index}")
                    value = table[str(value)]
                if (sheet, row_index - 2, target) in owned:
                    continue
                if (sheet, row_index - 2, target) in pinned:
                    # A scenario override owns this cell; record where it beat the rule.
                    if conflicts is not None and row[target] != value:
                        conflicts.append(_conflict(rule.id, sheet, row, target, value))
                    continue
                if target in assigned and assigned[target] != value:
                    raise RulebookError(f"conflicting rules for {sheet}!{target} row {row_index}")
                assigned[target] = value
                row[target] = value


def _fits(value: Any, bound: Any) -> bool:
    """True unless both are limits and ``value`` exceeds ``bound`` per person or per accident."""
    mine, theirs = parse_limit(value), parse_limit(bound)
    return mine is None or theirs is None or (mine[0] <= theirs[0] and mine[1] <= theirs[1])


def _cap_limits(book: Rulebook, output: dict[str, dict[str, Any]],
                pinned: frozenset[tuple[str, int, str]] = frozenset()) -> None:
    """Lower each ``at_most`` value that exceeds its bound to the last listed option that
    fits, preferring options with a positive weight (lists run from the lowest limit up).
    Text bounds such as No Coverage set no cap; pinned cells keep their value."""
    headers = {field.id: field.header for field in book.fields}
    for field in _capped_order(book.fields):
        payload = output.get(field.sheet)
        if payload is None:
            continue
        weights = field.weights or (1,) * len(field.allowed_values)
        for row_index, row in enumerate(payload["data"]):
            bound = row.get(headers[field.at_most])
            if (field.header not in row or (field.sheet, row_index, field.header) in pinned
                    or _fits(row[field.header], bound)):
                continue
            fitting = [option for option in field.allowed_values
                       if parse_limit(option) is not None and _fits(option, bound)]
            preferred = [option for option, weight in zip(field.allowed_values, weights)
                         if weight and option in fitting]
            if preferred or fitting:
                row[field.header] = (preferred or fitting)[-1]


def _allocate(book: Rulebook, output: dict[str, dict[str, Any]], fields: dict[str, Field],
              policies: dict[str | None, dict[str, Any]], context: dict[str, int],
              pinned: frozenset[tuple[str, int, str]] = frozenset(), seed: int = 0) -> None:
    """Write every ``Allocation``: pick (or read a pinned) total, split it over the parts."""
    totals: dict[str, dict[int, int]] = {}  # allocation id -> row index -> total (blank rows absent)
    for allocation in book.allocations:
        payload = output.get(allocation.sheet)
        if payload is None:
            continue
        written = totals.setdefault(allocation.id, {})
        for row_index, row in enumerate(payload["data"]):
            if allocation.total not in row:
                if allocation.total in payload.get("unique_headers", ()):
                    raise RulebookError(f"missing generated field {allocation.sheet}!{allocation.total}")
                continue
            policy_row = row if allocation.sheet == "Policy" else policies.get(_case_id(row))
            cells = dict.fromkeys(allocation.headers(), "")
            if allocation.blank_when is None or not _fires(allocation.blank_when, fields, row, allocation.sheet,
                                                           policy_row, context):
                low, high = next(((low, high) for when, low, high in allocation.ranges
                                  if _fires(when, fields, row, allocation.sheet, policy_row, context)),
                                 (allocation.minimum, allocation.maximum))
                leader = totals.get(allocation.same_sign_as, {}).get(row_index) if allocation.same_sign_as else None
                if leader is not None and leader < 0:
                    high = min(high, 0)
                elif leader is not None and leader > 0:
                    low = max(low, 0)
                if low > high:  # the leader's side is outside this range: no modification
                    low = high = 0
                if (allocation.sheet, row_index, allocation.total) in pinned:
                    given = str(row[allocation.total] or "")
                    number = to_number(given[:-len(allocation.suffix)] if allocation.suffix and
                                       given.endswith(allocation.suffix) else given)
                    total = int(number) if number is not None else 0
                else:
                    total = shuffled_pick(row_index, range(low, high + 1),
                                          seed=seed * 101 + column_seed(allocation.total))
                written[row_index] = total
                sign = "+" if allocation.signed and total > 0 else ""
                cells[allocation.total] = f"{sign}{total}{allocation.suffix}"
                remaining = abs(total)
                for part in allocation.negative if total < 0 else allocation.positive if total > 0 else ():
                    share = min(part.maximum, remaining)
                    remaining -= share
                    if share:
                        cells[part.header] = f"{share}{allocation.suffix}"
                        if part.note:
                            cells[part.note] = part.text
            for header, value in cells.items():
                if header in row and (allocation.sheet, row_index, header) not in pinned:
                    row[header] = value


def _label_counts(book: Rulebook, output: dict[str, dict[str, Any]],
                  pinned: frozenset[tuple[str, int, str]] = frozenset()) -> None:
    """Write ``detail_count_label``: per transaction, the detail rows each part's sheet has."""
    label = book.count_label
    if label is None:
        return
    counts: dict[str, dict[tuple[str, str], int]] = {}
    for sheet, _ in label.parts:
        per_step = counts.setdefault(sheet, {})
        for row in output.get(sheet, {}).get("data", []):
            parts = _case_parts(row)
            if parts is not None:
                per_step[(parts[0], parts[1])] = per_step.get((parts[0], parts[1]), 0) + 1
    if not all(sheet in output for sheet, _ in label.parts):
        return  # a workbook without one of the counted sheets keeps its labels
    for sheet, header in label.fields:
        for row_index, row in enumerate(output.get(sheet, {}).get("data", [])):
            parts = _case_parts(row)
            if parts is None or header not in row or (sheet, row_index, header) in pinned:
                continue
            row[header] = " & ".join(f"{counts[part].get((parts[0], parts[1]), 0)} {noun}"
                                     for part, noun in label.parts)


def _mark_changes(book: Rulebook, output: dict[str, dict[str, Any]],
                  pinned: frozenset[tuple[str, int, str]] = frozenset()) -> None:
    """Write each ``change_markers`` field from the final values of consecutive transactions."""
    for marker in book.change_markers:
        previous: dict[str, tuple[Any, ...]] = {}
        for row_index, row in enumerate(output.get(marker.sheet, {}).get("data", [])):
            parts = _case_parts(row)
            if parts is None or marker.header not in row:
                continue
            values = tuple(_option_key(row.get(header, "")) for header in marker.watch)
            before = previous.get(parts[0])
            previous[parts[0]] = values
            if (marker.sheet, row_index, marker.header) in pinned:
                continue
            row[marker.header] = (marker.first if before is None
                                  else marker.changed if values != before else "")


def _conflict(owner: str, sheet: str, row: dict[str, Any], header: str, owner_value: Any) -> dict[str, Any]:
    case = next((str(value) for key, value in row.items() if _is_case_header(key) and value), "")
    return {"owner": owner, "sheet": sheet, "case": case, "header": header,
            "owner_value": owner_value, "pinned_value": row.get(header)}


def _carry_forward(book: Rulebook, output: dict[str, dict[str, Any]], fields: dict[str, Field],
                   policies: dict[str | None, dict[str, Any]], context: dict[str, int],
                   pinned: frozenset[tuple[str, int, str]] = frozenset(),
                   sheets: frozenset[str] | None = None) -> None:
    """Repeat the previous transaction's row where the rulebook says nothing changes
    (only on ``sheets`` when given). A ``back_dated`` detail row repeats the row of the
    transaction whose date it takes, and the next transaction repeats the one before it."""
    changes = book.detail_changes
    named = {spec.sheet: spec.transaction_type for spec in changes.sheets} if changes else {}
    for entry in book.carry_forward:
        payload = output.get(entry.sheet)
        if payload is None or (sheets is not None and entry.sheet not in sheets):
            continue
        previous: dict[tuple[str, str], dict[str, Any]] = {}
        history: dict[tuple[str, str], dict[int, dict[str, Any]]] = {}
        refs = [fields[ref] for ref in _references(entry.when)]
        for row_index, row in enumerate(payload["data"]):
            parts = _case_parts(row)
            if parts is None:
                continue
            key = (parts[0], parts[2])
            step = int(parts[1]) if parts[1].isdigit() else 0
            back = (changes.steps_back(str(row.get(named[entry.sheet]) or ""), step - 1)
                    if entry.sheet in named and step else None)
            policy_row = row if entry.sheet == "Policy" else policies.get(_case_id(row))
            if not all(ref.header in (row if ref.sheet == entry.sheet else policy_row or {}) for ref in refs):
                continue  # an ad hoc upload without the condition's column
            before = history.get(key, {}).get(step - back) if back is not None else previous.get(key)
            if before is not None and _fires(entry.when, fields, row, entry.sheet, policy_row, context):
                for header in row:
                    if (header in before and header not in entry.keep and not _is_case_header(header)
                            and (entry.sheet, row_index, header) not in pinned):
                        row[header] = before[header]
            history.setdefault(key, {})[step] = row
            if back is None:
                previous[key] = row


def apply_links(book: Rulebook, data: dict[str, dict[str, Any]],
                pinned: frozenset[tuple[str, int, str]] = frozenset(),
                conflicts: list[dict[str, Any]] | None = None) -> dict[str, dict[str, Any]]:
    """Apply the rulebook's Test-ID joins in place (idempotent) and return ``data``.

    Run after generation and again after any export-time merge, so a value
    copied from another sheet always matches that sheet's final contents.
    ``pinned`` (sheet, row index, header) cells belong to a scenario override
    and are never rewritten.
    """
    fields = {field.id: field for field in book.fields}
    policies = {_case_id(row): row for row in data.get("Policy", {}).get("data", []) if _case_id(row)}
    for link in book.links:
        target, source = fields[link.target], fields[link.source]
        if target.sheet not in data or source.sheet not in data:
            continue
        by_transaction: dict[tuple[str, str], dict[str, dict[str, Any]]] = {}
        # Transactions on which each (test case, detail) has a row, per sheet: a
        # driver added or deleted later (detail_changes) never becomes the
        # same-position match of a record that exists on more transactions.
        source_steps: dict[tuple[str, str], set[str]] = {}
        target_steps: dict[tuple[str, str], set[str]] = {}
        for row in data[source.sheet]["data"]:
            parts = _case_parts(row)
            if parts is not None:
                by_transaction.setdefault((parts[0], parts[1]), {})[parts[2]] = row
                source_steps.setdefault((parts[0], parts[2]), set()).add(parts[1])
        for row in data[target.sheet]["data"]:
            parts = _case_parts(row)
            if parts is not None:
                target_steps.setdefault((parts[0], parts[2]), set()).add(parts[1])
        target_headers = data[target.sheet].get("unique_headers", ())
        for row_index, row in enumerate(data[target.sheet]["data"]):
            parts = _case_parts(row)
            linked = by_transaction.get((parts[0], parts[1])) if parts else None
            if not linked or (target.header not in row and target.header not in target_headers):
                continue
            if link.mode == "any_nonblank":
                filled = any(item.get(source.header) not in (None, "") for item in linked.values())
                value = link.values[0] if filled else link.values[1]
            elif link.when is not None and not _fires(
                    link.when, fields, row, target.sheet,
                    row if target.sheet == "Policy" else policies.get(_case_id(row)), {}):
                value = ""
            else:
                same = link.detail == "same_or_first" and source_steps.get((parts[0], parts[2]), set()) >= \
                    target_steps.get((parts[0], parts[2]), set())
                pick = linked.get(parts[2]) if same else None
                pick = pick or linked[min(linked)]
                value = pick.get(source.header, "")
            if (target.sheet, row_index, target.header) in pinned:
                if conflicts is not None and row.get(target.header) != value:
                    conflicts.append(_conflict(link.id, target.sheet, row, target.header, value))
                continue
            row[target.header] = value
    return data


def _mark_detail_changes(book: Rulebook, output: dict[str, dict[str, Any]], driver_count: int,
                         vehicle_count: int, pinned: frozenset[tuple[str, int, str]]
                         ) -> tuple[set[tuple[str, int, str]], list[tuple[DetailChangeSheet, int, int]],
                                    dict[str, set[int]]]:
    """Write each change's Add/Edit/Delete cell (``detail_changes``).

    Returns the engine-owned cells, the Edit rows as (sheet spec, row, previous
    row) and, per sheet, the rows of the extra or deleted position on
    transactions where it does not exist (dropped after rules and links).
    """
    owned: set[tuple[str, int, str]] = set()
    edits: list[tuple[DetailChangeSheet, int, int]] = []
    drops: dict[str, set[int]] = {}
    changes = book.detail_changes
    for spec in changes.sheets if changes else ():
        rows = output.get(spec.sheet, {}).get("data")
        if not rows:
            continue
        extra = detail_slot_count(book, spec.sheet, driver_count, vehicle_count)
        if spec.action not in rows[0]:
            # No action column to show a change: drop the extra position entirely.
            drops[spec.sheet] = {index for index, row in enumerate(rows)
                                 if (parts := _case_parts(row)) and parts[2] and int(parts[2]) == extra}
            continue
        cases: dict[str, dict[int, dict[int, int]]] = {}
        names: dict[tuple[str, int], str] = {}
        for index, row in enumerate(rows):
            parts = _case_parts(row)
            if parts and parts[2]:
                cases.setdefault(parts[0], {}).setdefault(int(parts[1]), {})[int(parts[2])] = index
                names[(parts[0], int(parts[1]))] = str(row.get(spec.transaction_type) or "")
        count = extra - 1
        for case, steps in cases.items():
            order = sorted(steps)
            number = int(re.sub(r"\D", "", case.rsplit("-", 1)[-1]) or 1)
            has_extra = any(extra in steps[step] for step in order)
            kinds, extra_rows, last_rows = detail_change_plan(
                changes, tuple(names[(case, step)] for step in order), number, has_extra, count)
            labels = dict(spec.labels)
            for position, step in enumerate(order):
                if has_extra and not extra_rows[position] and extra in steps[step]:
                    drops.setdefault(spec.sheet, set()).add(steps[step][extra])
                if not last_rows[position] and count in steps[step]:
                    drops.setdefault(spec.sheet, set()).add(steps[step][count])
                kind = kinds[position]
                index = steps[step].get(detail_change_target(kind, extra_rows[position], count))
                if kind is None or index is None or (spec.sheet, index, spec.action) in pinned:
                    continue
                rows[index][spec.action] = labels[kind]
                owned.add((spec.sheet, index, spec.action))
                if kind == "edit" and position:
                    # The edit moves away from the latest record, not from back-dated rows.
                    earlier = next((step_before for before, step_before in reversed(list(enumerate(order[:position])))
                                    if changes.steps_back(names[(case, step_before)], before) is None), None)
                    previous = steps[earlier].get(1) if earlier is not None else None
                    if previous is not None:
                        edits.append((spec, index, previous))
    return owned, edits, drops


def _apply_detail_edits(output: dict[str, dict[str, Any]], edits: list[tuple[DetailChangeSheet, int, int]],
                        owned: set[tuple[str, int, str]], pinned: frozenset[tuple[str, int, str]]) -> None:
    """Move each Edit row's edit fields to the first listed option that differs
    from the previous transaction (after carry-forward copied that row)."""
    for spec, index, previous in edits:
        rows = output[spec.sheet]["data"]
        for header, choices in spec.edits:
            if header not in rows[index] or (spec.sheet, index, header) in pinned:
                continue
            before = _option_key(rows[previous].get(header, ""))
            rows[index][header] = next(choice for choice in choices if _option_key(choice) != before)
            owned.add((spec.sheet, index, header))


def _steps_by_case(rows: list[dict[str, Any]]) -> dict[str, dict[int, dict[int, int]]]:
    """Row indexes per test case, transaction step and detail position (0 without one)."""
    cases: dict[str, dict[int, dict[int, int]]] = {}
    for index, row in enumerate(rows):
        parts = _case_parts(row)
        if parts:
            cases.setdefault(parts[0], {}).setdefault(int(parts[1]), {})[int(parts[2] or 0)] = index
    return cases


def _mark_coverage_changes(book: Rulebook, output: dict[str, dict[str, Any]], owned: set[tuple[str, int, str]],
                           pinned: frozenset[tuple[str, int, str]]
                           ) -> list[tuple[CoverageChangeSheet, int, int | None, list[int]]]:
    """Write each coverage tab's Edit/Delete (``coverage_changes``) after the first rules
    pass settled the Policy flags. A Delete sets the Policy flag to No from its
    transaction on. Returns the Edit rows as (tab, row, issuance row, later rows)."""
    changes, policy = book.coverage_changes, output.get("Policy", {}).get("data")
    if changes is None or not policy:
        return []
    tabs = {spec.sheet: _steps_by_case(output[spec.sheet]["data"]) for spec in changes.sheets if spec.sheet in output}
    edits: list[tuple[CoverageChangeSheet, int, int | None, list[int]]] = []
    for case, steps in _steps_by_case(policy).items():
        order = sorted(steps)
        change = next((step for step in order[1:]
                       if policy[steps[step][0]].get(changes.transaction_type) == changes.transaction), None)
        if change is None:
            continue
        later = [steps[step][0] for step in order if step >= change]
        planned = coverage_change_kinds(changes, _scenario_number(case) or 1)
        done: dict[str, str] = {}
        for spec in changes.sheets:
            kind = done.get(spec.follows, "none") if spec.follows else planned[spec.sheet]
            tab = tabs.get(spec.sheet, {}).get(case, {})
            index = tab.get(change, {}).get(0)
            done[spec.sheet] = "none"
            if (kind == "none" or index is None or not is_yes(policy[steps[order[0]][0]].get(spec.flag))
                    or (spec.sheet, index, spec.action) in pinned
                    or (kind == "delete" and any(("Policy", row, spec.flag) in pinned for row in later))):
                continue
            done[spec.sheet] = kind
            rows = output[spec.sheet]["data"]
            rows[index][spec.action] = dict(spec.labels)[kind]
            owned.add((spec.sheet, index, spec.action))
            if kind == "delete":
                for row in later:
                    policy[row][spec.flag] = spec.flag_off
                    owned.add(("Policy", row, spec.flag))
                if spec.delete_marker and (spec.sheet, index, spec.delete_marker) not in pinned:
                    rows[index][spec.delete_marker] = "Yes"
                    owned.add((spec.sheet, index, spec.delete_marker))
            elif spec.edits:
                edits.append((spec, index, tab.get(order[0], {}).get(0),
                              [tab[step][0] for step in order if step > change and 0 in tab.get(step, {})]))
    return edits


def _next_option(choices: tuple[Any, ...], before: Any) -> Any:
    """The option after ``before`` in ``choices`` (wrapping), or the first when it is not listed."""
    keys = [_option_key(choice) for choice in choices]
    wanted = _option_key(before)
    return choices[(keys.index(wanted) + 1) % len(choices)] if wanted in keys else choices[0]


def _apply_coverage_edits(output: dict[str, dict[str, Any]],
                          edits: list[tuple[CoverageChangeSheet, int, int | None, list[int]]],
                          owned: set[tuple[str, int, str]], pinned: frozenset[tuple[str, int, str]]) -> None:
    """Move each Edit row's edit fields to the next option after the issuance value; later
    rows that held the old value take the new one."""
    for spec, index, entry, later in edits:
        rows = output[spec.sheet]["data"]
        for header, choices in spec.edits:
            if header not in rows[index] or (spec.sheet, index, header) in pinned:
                continue
            before = rows[entry].get(header, "") if entry is not None else ""
            new = _next_option(choices, before)
            rows[index][header] = new
            owned.add((spec.sheet, index, header))
            for row in later:
                held = rows[row].get(header)
                if (spec.sheet, row, header) not in pinned and not _blank(held) and _option_key(held) == _option_key(before):
                    rows[row][header] = new
                    owned.add((spec.sheet, row, header))


def _delete_parts(book: Rulebook, output: dict[str, dict[str, Any]], owned: set[tuple[str, int, str]],
                  pinned: frozenset[tuple[str, int, str]], drops: dict[str, set[int]]) -> None:
    """Apply ``part_deletes`` after the rules (so the parts are final): mark the first
    record in position order that has a part, and remove the part from its later rows."""
    for spec in book.part_deletes:
        rows = output.get(spec.sheet, {}).get("data")
        if not rows:
            continue
        gone = drops.get(spec.sheet, set())
        for case, steps in _steps_by_case(rows).items():
            if not spec.cycle[((_scenario_number(case) or 1) - 1) % len(spec.cycle)]:
                continue
            present = {step: {detail: index for detail, index in details.items() if detail and index not in gone}
                       for step, details in steps.items()}
            order = sorted(present)
            change = next((step for step in order[1:] if any(
                rows[index].get(spec.transaction_type) == spec.transaction for index in present[step].values())), None)
            if change is None:
                continue
            position = order.index(change)
            before, after = present[order[position - 1]], [present[step] for step in order[position + 1:]]
            # The record existed before this transaction (not added on it) and stays after it (not deleted).
            records = [detail for detail in sorted(present[change])
                       if detail in before and all(detail in later for later in after)]
            chosen = next(((part, detail) for part in spec.parts for detail in records
                           if not _blank(rows[present[change][detail]].get(part.filled))
                           and (spec.sheet, present[change][detail], part.marker) not in pinned), None)
            if chosen is None:
                continue
            part, detail = chosen
            rows[present[change][detail]][part.marker] = "Yes"
            owned.add((spec.sheet, present[change][detail], part.marker))
            for later in after:
                row = rows[later[detail]]
                for header, value in [(header, "") for header in part.clear] + list(part.set):
                    if header in row and (spec.sheet, later[detail], header) not in pinned:
                        row[header] = value
                        owned.add((spec.sheet, later[detail], header))


def apply_rulebook(book: Rulebook, generated: dict[str, dict[str, Any]],
                   driver_count: int, vehicle_count: int, seed: int = 0,
                   overrides: Iterable[Any] = (),
                   conflicts: list[dict[str, Any]] | None = None) -> dict[str, dict[str, Any]]:
    """Return a new workbook data mapping after deterministic rules are applied.

    Order: ``randomize`` fields get a shuffled (optionally weighted) pick from
    their allowed list (``seed`` varies the shuffle per generation); scenario
    ``overrides`` (validated ``scenario_overrides.Override`` records) pin their
    cells; ``at_most`` limits are capped; rules run; ``allocations`` split their
    totals; ``carry_forward`` repeats unchanged transactions; rules run again so
    transaction-owned values hold; limits are capped again; ``links`` join sheets; then
    every field contract (format, dropdown, pattern, required) is checked.
    ``scenario_constant`` fields take their first transaction's value on every
    later transaction of the test case (``policy_level`` fields: on every row of
    the test case) before any rule reads them; ``explains`` fields are paired
    with their Yes/No question before and after the rules.
    Pinned cells are skipped by rules, carry-forward and links, but rules that
    read them still fire, so dependent fields follow the override. When
    ``conflicts`` is a list, each rule/link a pin overruled (with the value it
    would have written) is appended to it once.
    """
    fields = {field.id: field for field in book.fields}
    output = {name: {**payload, "data": [dict(row) for row in payload["data"]]} for name, payload in generated.items()}
    policy_rows = output.get("Policy", {}).get("data", [])
    policies = {_case_id(row): row for row in policy_rows if _case_id(row)}
    context = {"context.driver_count": driver_count, "context.vehicle_count": vehicle_count}
    for sheet, payload in output.items():
        random_fields = [field for field in book.fields if field.sheet == sheet and field.randomize]
        for row_index, row in enumerate(payload["data"]):
            for field in random_fields:
                if field.header in row or field.header in payload.get("unique_headers", ()):
                    row[field.header] = shuffled_pick(row_index, _weighted_pool(field),
                                                      seed=seed * 101 + column_seed(field.header))
    pinned: frozenset[tuple[str, int, str]] = frozenset()
    if overrides:
        from .scenario_overrides import apply_overrides  # local: that module imports this one
        pinned = frozenset(apply_overrides(
            book, {sheet: payload["data"] for sheet, payload in output.items()}, overrides))
    # Canonicalise dropdown cells before rules read them, so a condition such as
    # `payment_plan eq "EFT - 10 Pay Pick a Day"` sees the option, not a model variant.
    for field in book.fields:
        if not field.snap_to_allowed or field.sheet not in output:
            continue
        for row_index, row in enumerate(output[field.sheet]["data"]):
            if row.get(field.header) not in (None, ""):
                row[field.header] = snap_to_allowed(row[field.header], field.allowed_values, row_index, field.header)
    _hold_scenario_constants(book, output, pinned)
    _cap_limits(book, output, pinned)  # after the policy-level hold, so every row of a test case agrees
    _pair_explanations(book, output, pinned)  # before rules, so a rule reads the settled answer
    owned, edits, drops = _mark_detail_changes(book, output, driver_count, vehicle_count, pinned)
    found: list[dict[str, Any]] = []
    if book.carry_forward:
        # Rules on every sheet read Policy fields: settle the Policy rows that repeat the
        # previous transaction first, so no rule reads a value carry-forward later replaces.
        _carry_forward(book, output, fields, policies, context, pinned | frozenset(owned), frozenset({"Policy"}))
    _apply_rules(book, output, fields, policies, context, pinned, found, frozenset(owned), seed)
    # Allocations read Policy flags the first pass set (MCA: Fleet Vehicles? sets the IRPM
    # range); the second pass lets rules read the split (MCA: IRPM risk judgment).
    _allocate(book, output, fields, policies, context, pinned, seed)
    # Coverage tab Edit/Delete reads the Policy flags the first pass settled; a Delete's
    # Policy flags are owned, so the second pass blanks the tab from that transaction on.
    coverage_edits = _mark_coverage_changes(book, output, owned, pinned)
    if book.carry_forward:
        _carry_forward(book, output, fields, policies, context, pinned | frozenset(owned))
    _apply_detail_edits(output, edits, owned, pinned)
    _apply_coverage_edits(output, coverage_edits, owned, pinned)
    if book.carry_forward and edits:
        # Later transactions repeat the edited record (the edited cells are owned, so stay).
        _carry_forward(book, output, fields, policies, context, pinned | frozenset(owned))
    if book.carry_forward or edits or book.coverage_changes or book.allocations:
        _apply_rules(book, output, fields, policies, context, pinned, found, frozenset(owned), seed)
    _delete_parts(book, output, owned, pinned, drops)
    _pair_explanations(book, output, pinned)  # again, in case a rule wrote a question or explanation
    _limit_lists(book, output, fields, seed, pinned)
    _cap_limits(book, output, pinned)  # again, in case a rule changed a bound
    for sheet, indexes in drops.items():
        kept = [index for index in range(len(output[sheet]["data"])) if index not in indexes]
        moved = {old: new for new, old in enumerate(kept)}
        output[sheet]["data"] = [output[sheet]["data"][index] for index in kept]
        pinned = frozenset((name, moved[index] if name == sheet else index, header)
                           for name, index, header in pinned if name != sheet or index in moved)
    _label_counts(book, output, pinned)  # after the drops, so each label counts the rows that remain
    apply_links(book, output, pinned, found)
    _mark_changes(book, output, pinned)  # last: compares the final values of consecutive transactions
    if conflicts is not None:
        seen: set[tuple[Any, ...]] = set()
        for item in found:
            key = (item["owner"], item["sheet"], item["case"], item["header"])
            if key not in seen:
                seen.add(key)
                conflicts.append(item)
    for field in book.fields:
        payload = output.get(field.sheet)
        if payload is None:
            continue
        for row_index, row in enumerate(payload["data"], start=2):
            if field.header not in row and field.header not in payload.get("unique_headers", ()):
                continue
            policy_row = row if field.sheet == "Policy" else policies.get(_case_id(row))
            if field.format is not None and field.header in row:
                row[field.header] = _format(row[field.header], field.format)
            if field.max_length is not None and field.header in row:
                row[field.header] = _truncate(row[field.header], field.max_length)
            if field.max_words is not None and field.header in row:
                row[field.header] = _truncate_words(row[field.header], field.max_words)
            value = row.get(field.header)
            needed = field.required or (field.required_when is not None and
                                       _fires(field.required_when, fields, row, field.sheet, policy_row, context))
            if needed and (value is None or value == ""):
                raise RulebookError(f"required field missing: {field.sheet}!{field.header} row {row_index}")
            if value is None or value == "":
                continue
            if field.snap_to_allowed:
                value = row[field.header] = snap_to_allowed(value, field.allowed_values, row_index - 2, field.header)
            if field.allowed_values and value not in field.allowed_values:
                raise RulebookError(f"value outside allowed options: {field.sheet}!{field.header} row {row_index}")
            if field.pattern is not None and re.fullmatch(field.pattern, str(value)) is None:
                raise RulebookError(f"invalid format: {field.sheet}!{field.header} row {row_index}")
    return output
