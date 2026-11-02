"""Safe, versioned field rules shared by line-of-business configurations.

Rulebooks contain data, never Python expressions. A loaded snapshot is retained
for the whole generation request so editing a file cannot change a running job.
"""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import sha256
import json
from pathlib import Path
import os
import re
from typing import Any

from .primitives import column_seed, is_no, is_yes, spread_pick


class RulebookError(ValueError):
    """An invalid rulebook or a generated record violating its contract."""


_ID = re.compile(r"^[a-z][a-z0-9_.-]*$")
_CONTEXT = frozenset({"context.driver_count", "context.vehicle_count"})
_OPERATORS = frozenset({"eq", "ne", "in", "not_in", "is_blank", "gt", "gte", "lt", "lte"})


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


@dataclass(frozen=True)
class Rule:
    id: str
    target: str
    when: dict[str, Any] | None
    value: dict[str, Any]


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
        if not isinstance(allowed, list) or not all(_scalar(value) for value in allowed):
            raise RulebookError(f"field {item['id']} has invalid allowed values")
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
                            tuple(allowed), pattern, required, required_when, snap))
    ids = [field.id for field in fields]
    locations = [(field.sheet, field.header) for field in fields]
    if len(ids) != len(set(ids)) or len(locations) != len(set(locations)):
        raise RulebookError("duplicate field id or sheet/header mapping")
    by_id = {field.id: field for field in fields}
    for field in fields:
        for ref in _references(field.required_when) if field.required_when else ():
            if ref not in by_id and ref not in _CONTEXT:
                raise RulebookError(f"field {field.id} has unknown field {ref}")
            if ref in by_id and by_id[ref].sheet not in {field.sheet, "Policy"}:
                raise RulebookError(f"field {field.id} cannot read unrelated sheet {by_id[ref].sheet}")
    return tuple(fields)


def _parse_rules(items: list[Any], by_id: dict[str, Field], lookup_names: set[str]) -> tuple[Rule, ...]:
    rules: list[Rule] = []
    for item in items:
        if not isinstance(item, dict) or not isinstance(item.get("id"), str) or not isinstance(item.get("target"), str):
            raise RulebookError("invalid rule definition")
        if item["target"] not in by_id:
            raise RulebookError(f"rule {item['id']} has unknown field target")
        value = item.get("value")
        if not isinstance(value, dict) or set(value) not in ({"literal"}, {"ref"}, {"ref", "lookup"}, {"cycle"}):
            raise RulebookError(f"rule {item['id']} needs a literal, field ref, lookup, or cycle")
        if "literal" in value and not _scalar(value["literal"]):
            raise RulebookError(f"rule {item['id']} literal must be scalar")
        if "cycle" in value and (not isinstance(value["cycle"], list) or not value["cycle"] or
                                 not all(_scalar(choice) and choice is not None and choice != ""
                                         for choice in value["cycle"])):
            raise RulebookError(f"rule {item['id']} cycle needs nonempty scalar choices")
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


def _parse_structure(structure: Any) -> tuple[tuple[tuple[str, ...], ...], dict[str, frozenset[str]]]:
    if not isinstance(structure, dict):
        raise RulebookError("structure must be an object")
    paths = structure.get("transaction_paths", [])
    if not isinstance(paths, list) or any(
        not isinstance(path, list) or not path or not all(isinstance(step, str) and step for step in path)
        for path in paths
    ):
        raise RulebookError("invalid transaction paths")
    if paths and len({len(path) for path in paths}) != 1:
        raise RulebookError("transaction paths must have equal length")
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
    lookups = _parse_lookups(data.get("lookups", {}))
    rules = _parse_rules(data["rules"], {field.id: field for field in fields}, {name for name, _ in lookups})
    names, sheets = _parse_template(data.get("template", {}), fields)
    paths, groups = _parse_structure(data.get("structure", {}))
    label, group, detail_counts = _parse_ui(data.get("ui", {}), data["lob"])
    return Rulebook(data["lob"], data["version"], sha256(raw).hexdigest(), fields,
                    rules, names, sheets, paths, groups["transaction_sheets"],
                    groups["scenario_sheets"], groups["detail_sheets"], label, group, detail_counts, lookups,
                    groups["detail_count_from"])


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
    if set(yes_no) == {"yes", "no"} and (is_yes(value) or is_no(value)):
        return yes_no["yes" if is_yes(value) else "no"]
    return spread_pick(row_index, allowed, seed=column_seed(header))


def keep_dropdowns(book: Rulebook, merged: dict[str, dict[str, Any]],
                   fallback: dict[str, dict[str, Any]]) -> dict[str, dict[str, Any]]:
    """After an export-time merge, keep each snap_to_allowed cell on its list.

    A merged value that is a format variant of an option becomes that option;
    one that is not an option is replaced by the already-validated ``fallback``
    cell from the same row, so external data can never bypass a dropdown.
    """
    for field in book.fields:
        if not field.snap_to_allowed or field.sheet not in merged:
            continue
        keys = {_option_key(option): option for option in field.allowed_values}
        rows = merged[field.sheet]["data"]
        for row, original in zip(rows, fallback.get(field.sheet, {}).get("data", ())):
            value = row.get(field.header)
            if value is None or value == "" or field.header not in row:
                continue
            row[field.header] = keys.get(_option_key(value), original.get(field.header, ""))
    return merged


def prompt_constraints(book: Rulebook, sheet: str) -> str:
    """Prompt fragment naming each dropdown field's exact options for ``sheet``."""
    lines = [
        f'- "{field.header}" must be exactly one of: ' + " | ".join(str(option) for option in field.allowed_values)
        for field in book.fields if field.sheet == sheet and field.allowed_values
    ]
    return "Use only these dropdown options (copy the text exactly):\n" + "\n".join(lines) if lines else ""


def apply_rulebook(book: Rulebook, generated: dict[str, dict[str, Any]],
                   driver_count: int, vehicle_count: int) -> dict[str, dict[str, Any]]:
    """Return a new workbook data mapping after deterministic rules are applied."""
    fields = {field.id: field for field in book.fields}
    output = {name: {**payload, "data": [dict(row) for row in payload["data"]]} for name, payload in generated.items()}
    policy_rows = output.get("Policy", {}).get("data", [])
    policies = {_case_id(row): row for row in policy_rows if _case_id(row)}
    context = {"context.driver_count": driver_count, "context.vehicle_count": vehicle_count}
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
                    transaction_count = len(book.transaction_paths[0]) if sheet in book.transaction_sheets and book.transaction_paths else 1
                    choice_index = (row_index - 2) // transaction_count
                    value = rule.value["cycle"][choice_index % len(rule.value["cycle"])]
                else:
                    value = _read(rule.value["ref"], fields, row, sheet, policy_row, context)
                if "lookup" in rule.value:
                    table = lookups[rule.value["lookup"]]
                    if str(value) not in table:
                        raise RulebookError(f"no lookup value for {rule.id} at {sheet} row {row_index}")
                    value = table[str(value)]
                if target in assigned and assigned[target] != value:
                    raise RulebookError(f"conflicting rules for {sheet}!{target} row {row_index}")
                assigned[target] = value
                row[target] = value
    for field in book.fields:
        payload = output.get(field.sheet)
        if payload is None:
            continue
        for row_index, row in enumerate(payload["data"], start=2):
            if field.header not in row and field.header not in payload.get("unique_headers", ()):
                continue
            policy_row = row if field.sheet == "Policy" else policies.get(_case_id(row))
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
