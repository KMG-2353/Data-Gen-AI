"""Scenario-driven MCA data generation (used by the Quin-scnerio skill).

Commands
  catalog [--sheet S] [--search TEXT]   field IDs, dropdown options and rule owners
  check SPEC.json                       validate a scenario spec and show the plan
  run SPEC.json --out DIR [--template X.xlsx] [--offline]
                                        generate one merged workbook + report

A spec lists scenarios; each may set its own driver/vehicle count, transaction
path and pinned field values (see .claude/skills/Quin-scnerio/spec-format.md).
Scenarios are grouped by (driver count, vehicle count) because one generation
request uses one count; each group is generated through the real in-process
``/api/generate`` (model + handler + rulebook) and the groups are merged with
Test Case IDs renumbered in spec order.

Private MCA source data (LOCAL_AUTO_DATA_DIR) never reaches generation: the
variable is cleared before the app is imported, so every model call and rule
sees synthetic data. With ``run --local-data`` the real driver/vehicle/insured
records (read from LOCAL_AUTO_DATA_DIR in backend/.env) are copied into the
merged workbook afterwards, at the export boundary, exactly as the private
download does; sheets are re-joined and requirements verified on that result.
"""
from __future__ import annotations

import argparse
from collections import OrderedDict
from dataclasses import dataclass, field as dc_field
from datetime import datetime
from io import BytesIO
import json
import os
from pathlib import Path
import re
import sys
from typing import Any

BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from app.rulebook.configured import (  # noqa: E402
    Rulebook, RulebookError, active_rulebook, detail_change_plan, detail_slot_count, scenario_path_index,
)
from app.rulebook.scenario_overrides import (  # noqa: E402
    _is_structural, _squash, parse_overrides, verify_overrides,
)

LOB = "MCA"
DEFAULT_TEMPLATE_NAME = "MCA_Policy_Transaction_Lifecycle.xlsx"
_CASE = re.compile(r"^([A-Za-z]+-)(\d+)(-.*)?$")


class SpecError(ValueError):
    """The scenario spec cannot be planned; message lists every problem."""


@dataclass
class Scenario:
    number: int                 # global, 1-based, in spec order (repeats expanded)
    name: str
    source: str
    notes: str
    driver_count: int
    vehicle_count: int
    path_index: int | None      # None = any path
    sets: list[dict[str, Any]]
    group: tuple[int, int] = (1, 1)
    slot: int = 0               # scenario number inside its group's request
    path: tuple[str, ...] = dc_field(default_factory=tuple)


def _book() -> Rulebook:
    book = active_rulebook(LOB)
    if book is None:
        raise SystemExit("MCA rulebook is not configured")
    return book


def _count_for(book: Rulebook, sheet: str, drivers: int, vehicles: int) -> int:
    """Rows per transaction: Driver/Vehicle counts, else one (e.g. IRPM Worksheet)."""
    source = _squash(dict(book.detail_count_from).get(sheet, sheet))
    return drivers if source == "driver" else vehicles if source == "vehicle" else 1


def _path_index(book: Rulebook, selector: Any, errors: list[str], where: str) -> int | None:
    if selector in (None, "", "any"):
        return None
    paths = book.transaction_paths
    if isinstance(selector, list):
        wanted = [_squash(name) for name in selector]
        hits = [i for i, path in enumerate(paths) if [_squash(n) for n in path] == wanted]
    else:
        hits = [i for i, path in enumerate(paths) if _squash(selector) in {_squash(n) for n in path}]
    if len(hits) != 1:
        options = " | ".join(" > ".join(path) for path in paths)
        errors.append(f"{where}: path {selector!r} must identify exactly one transaction path ({options})")
        return None
    return hits[0]


def load_spec(book: Rulebook, spec: dict[str, Any]) -> list[Scenario]:
    """Expand, validate and plan a spec; raise SpecError listing every problem."""
    errors: list[str] = []
    defaults = spec.get("defaults") or {}
    raw = spec.get("scenarios")
    if not isinstance(raw, list) or not raw:
        raise SpecError("spec needs a non-empty \"scenarios\" list")
    scenarios: list[Scenario] = []
    for position, item in enumerate(raw, 1):
        where = f"scenario {position} ({item.get('name', 'unnamed')})" if isinstance(item, dict) else f"scenario {position}"
        before = len(errors)
        if not isinstance(item, dict):
            errors.append(f"{where}: must be an object")
            continue
        repeat = item.get("repeat", 1)
        drivers = item.get("driver_count", defaults.get("driver_count", 1))
        vehicles = item.get("vehicle_count", defaults.get("vehicle_count", 1))
        for label, value, top in (("repeat", repeat, 500), ("driver_count", drivers, 50), ("vehicle_count", vehicles, 50)):
            if type(value) is not int or not 1 <= value <= top:
                errors.append(f"{where}: {label} must be an integer 1..{top}, got {value!r}")
        sets = item.get("set") or []
        if not isinstance(sets, list):
            errors.append(f"{where}: \"set\" must be a list")
            sets = []
        path_index = _path_index(book, item.get("path", defaults.get("path")), errors, where)
        referenced = {_squash(name) for entry in sets if isinstance(entry, dict) for name in entry.get("transactions") or ()}
        if referenced:
            fits = [i for i, path in enumerate(book.transaction_paths) if referenced <= {_squash(n) for n in path}]
            if path_index is None and len(fits) == 1:
                path_index = fits[0]  # e.g. a Reinstatement requirement picks that path
            elif not fits or (path_index is not None and path_index not in fits):
                errors.append(f"{where}: transactions {sorted(referenced)} are not all on one transaction path")
        for entry in sets:
            if isinstance(entry, dict) and entry.get("details"):
                field = next((f for f in book.fields if f.id == entry.get("field")), None)
                if field and field.sheet in book.detail_sheets and type(drivers) is int and type(vehicles) is int:
                    # The extra position (count + 1) is the driver/vehicle added or deleted later.
                    limit = detail_slot_count(book, field.sheet, drivers, vehicles)
                    too_high = [d for d in entry["details"] if type(d) is int and d > limit]
                    if too_high:
                        errors.append(f"{where}: {field.id} details {too_high} exceed the {field.sheet} positions 1-{limit}")
        if len(errors) > before:
            continue
        for copy in range(repeat):
            scenarios.append(Scenario(
                number=len(scenarios) + 1,
                name=str(item.get("name") or f"Scenario {position}") + (f" #{copy + 1}" if repeat > 1 else ""),
                source=str(item.get("source") or ""), notes=str(item.get("notes") or ""),
                driver_count=drivers, vehicle_count=vehicles, path_index=path_index, sets=sets,
            ))
    if len(scenarios) > 500:
        errors.append(f"{len(scenarios)} scenarios requested; the generator accepts at most 500 per run")
    if not errors:
        try:  # field contract check on the global numbering (same validator the API uses)
            parse_overrides(book, global_overrides(scenarios), scenario_count=len(scenarios))
        except RulebookError as exc:
            errors.append(str(exc))
    if errors:
        raise SpecError("\n".join(errors))
    _assign_slots(book, scenarios)
    return scenarios


def _assign_slots(book: Rulebook, scenarios: list[Scenario]) -> None:
    """Place each scenario in its group so the planner gives it the wanted path.

    The transaction planner gives slot s the path ``scenario_path_index`` names
    (the rulebook ``path_cycle``, else one path after another). Fixed-path
    scenarios take the next free slot of their path; "any" scenarios fill the
    remaining gaps. Unused slots are fillers.
    """
    n_paths = len(book.transaction_paths)

    def path_of(slot: int) -> int:
        return scenario_path_index(n_paths, book.path_cycle, slot)
    groups: "OrderedDict[tuple[int, int], list[Scenario]]" = OrderedDict()
    for scenario in scenarios:
        scenario.group = (scenario.driver_count, scenario.vehicle_count)
        groups.setdefault(scenario.group, []).append(scenario)
    for members in groups.values():
        taken: set[int] = set()
        for scenario in (s for s in members if s.path_index is not None):
            slot = 1
            while slot in taken or path_of(slot) != scenario.path_index:
                slot += 1
            scenario.slot = slot
            taken.add(slot)
        slot = 1
        for scenario in (s for s in members if s.path_index is None):
            while slot in taken:
                slot += 1
            scenario.slot = slot
            taken.add(slot)
        for scenario in members:
            scenario.path = tuple(book.transaction_paths[path_of(scenario.slot)])


def global_overrides(scenarios: list[Scenario]) -> list[dict[str, Any]]:
    return [{**entry, "scenario": s.number} for s in scenarios for entry in s.sets]


def _group_overrides(members: list[Scenario]) -> list[dict[str, Any]]:
    return [{**entry, "scenario": s.slot} for s in members for entry in s.sets]


def _template_bytes(book: Rulebook, template: Path | None) -> tuple[str, bytes]:
    if template is not None:
        return template.name, template.read_bytes()
    from openpyxl import Workbook
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet, headers in book.template_sheets:
        workbook.create_sheet(sheet).append(list(headers))
        if sheet in book.hidden_sheets:
            workbook[sheet].sheet_state = "hidden"
    stream = BytesIO()
    workbook.save(stream)
    return DEFAULT_TEMPLATE_NAME, stream.getvalue()


def _offline_model(**kwargs: Any) -> list[dict[str, Any]]:
    """Deterministic stand-in for the model (smoke tests / no API key)."""
    effective = datetime.now().replace(day=1).strftime("%m%d%Y")
    rows = []
    for index in range(kwargs["row_count_override"]):
        row = {}
        for header in kwargs["headers"]:
            key = header.casefold()
            if "birth" in key or key == "dob":
                row[header] = "01151985"
            elif "mmddyyyy" in key:
                row[header] = effective
            else:
                row[header] = f"Sample {index + 1}"
        rows.append(row)
    return rows


def _renumber(rows: list[dict[str, Any]], mapping: dict[int, int]) -> list[tuple[int, dict[str, Any]]]:
    """Return (global scenario, row) pairs with Test Case IDs renumbered; drop fillers."""
    kept = []
    for row in rows:
        scenario = None
        for header, value in list(row.items()):
            if _squash(header) in {"testcase", "testcaseno"} and value:
                match = _CASE.fullmatch(str(value).strip())
                if match and int(match.group(2)) in mapping:
                    scenario = mapping[int(match.group(2))]
                    row[header] = f"{match.group(1)}{scenario:02d}{match.group(3) or ''}"
        if scenario is not None:
            kept.append((scenario, row))
    return kept


def local_data_root() -> Path:
    """LOCAL_AUTO_DATA_DIR from the environment or backend/.env (read, never exported)."""
    from dotenv import dotenv_values

    raw = os.environ.get("LOCAL_AUTO_DATA_DIR") or dotenv_values(BACKEND / ".env").get("LOCAL_AUTO_DATA_DIR") or ""
    if not raw.strip():
        raise SystemExit("--local-data needs LOCAL_AUTO_DATA_DIR (environment or backend/.env)")
    return Path(raw.strip())


def run(book: Rulebook, scenarios: list[Scenario], template: Path | None, offline: bool,
        instructions: str = "", local_root: Path | None = None) -> tuple[bytes, dict[str, Any]]:
    # Generation is synthetic: clear the private-data root before the app (and its
    # load_dotenv, which never overrides an existing variable) is imported.
    os.environ["LOCAL_AUTO_DATA_DIR"] = ""
    from app import main

    real_model = main.generate_test_data
    if offline:
        main.generate_test_data = _offline_model
    try:
        return _run(main, book, scenarios, template, offline, instructions, local_root)
    finally:
        main.generate_test_data = real_model


def _merge_local_data(book: Rulebook, merged: dict[str, dict[str, Any]], root: Path,
                      vehicle_start: int = 0) -> tuple[dict[str, dict[str, Any]], dict[str, frozenset[str]]]:
    """Copy private records in after every model call; keep dropdowns and Test-ID joins.
    ``vehicle_start`` (the run's dropdown seed) picks where the vehicle records begin."""
    from app.policies.mca_local_data import LocalAutoDataError, apply_mca_local_data
    from app.rulebook.configured import apply_links, keep_dropdowns

    try:
        local, sourced = apply_mca_local_data(merged, root, vehicle_start=vehicle_start)
    except LocalAutoDataError as exc:
        raise SystemExit(f"private MCA data merge failed: {exc}") from exc
    return apply_links(book, keep_dropdowns(book, local, merged)), sourced


def _run(main: Any, book: Rulebook, scenarios: list[Scenario], template: Path | None, offline: bool,
         instructions: str, local_root: Path | None = None) -> tuple[bytes, dict[str, Any]]:
    from fastapi.testclient import TestClient

    filename, content = _template_bytes(book, template)
    client = TestClient(main.app)
    groups: "OrderedDict[tuple[int, int], list[Scenario]]" = OrderedDict()
    for scenario in scenarios:
        groups.setdefault(scenario.group, []).append(scenario)
    merged: dict[str, dict[str, Any]] = {}
    collected: dict[str, list[tuple[int, dict[str, Any]]]] = {}
    conflicts: list[dict[str, Any]] = []
    formula_templates: dict[str, Any] = {}
    hidden_sheets: list[str] = []
    seeds: list[int] = []
    for (drivers, vehicles), members in groups.items():
        upload = client.post("/api/upload", files={"file": (
            filename, content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
        if upload.status_code != 200:
            raise SystemExit(f"upload failed: {upload.text}")
        session_id = upload.json()["session_id"]
        notes = [f"Scenario {s.slot} ({s.name}): {s.notes or s.source}" for s in members if s.notes or s.source]
        special = "\n".join(part for part in (
            instructions,
            "SCENARIO NOTES (guidance for free-text fields):\n" + "\n".join(notes) if notes else "",
        ) if part)
        response = client.post("/api/generate", json={
            "session_id": session_id, "row_count": max(s.slot for s in members),
            "driver_count": drivers, "vehicle_count": vehicles, "lob_selection": [book.label],
            "special_inst": special, "scenario_overrides": _group_overrides(members),
        })
        if response.status_code != 200:
            raise SystemExit(f"generation failed for {drivers} driver / {vehicles} vehicle group: {response.text}")
        session = main.sessions.pop(session_id)
        seeds.append(int(session.get("dropdown_seed") or 0))
        formula_templates = formula_templates or session.get("formula_templates_by_sheet", {})
        hidden_sheets = session.get("hidden_sheets", [])
        mapping = {s.slot: s.number for s in members}
        for conflict in response.json()["scenario_overrides"]["rule_conflicts"]:
            renamed = _renumber([{"Test Case No": conflict["case"]}], mapping)
            if renamed:
                conflicts.append({**conflict, "scenario": renamed[0][0], "case": renamed[0][1]["Test Case No"]})
        for sheet, payload in session["generated_data_by_sheet"].items():
            merged.setdefault(sheet, {"original_headers": payload["original_headers"],
                                      "unique_headers": payload["unique_headers"], "data": []})
            collected.setdefault(sheet, []).extend(_renumber(payload["data"], mapping))
    for sheet, pairs in collected.items():
        merged[sheet]["data"] = [row for _, row in sorted(pairs, key=lambda pair: pair[0])]
    sheet_order = [sheet for sheet, _ in book.template_sheets if sheet in merged]
    merged = {sheet: merged[sheet] for sheet in sheet_order + [s for s in merged if s not in sheet_order]}
    sourced: dict[str, frozenset[str]] = {}
    if local_root is not None:
        merged, sourced = _merge_local_data(book, merged, local_root, vehicle_start=seeds[0] if seeds else 0)

    overrides, warnings = parse_overrides(book, global_overrides(scenarios), scenario_count=len(scenarios))
    results = verify_overrides(book, merged, overrides)
    checks = _structure_checks(book, merged, scenarios)

    export_id = f"quin-scenarios-{os.getpid()}"
    main.sessions[export_id] = {"generated_data_by_sheet": merged, "policy_type": LOB,
                                "formula_templates_by_sheet": formula_templates, "sourced_fields": sourced,
                                "hidden_sheets": hidden_sheets}
    try:
        download = client.get(f"/api/download/{export_id}")
        if download.status_code != 200:
            raise SystemExit(f"workbook export failed: {download.text}")
    finally:
        main.sessions.pop(export_id, None)
    report = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "mode": ("offline-stub-model" if offline else "live-model") + (" + private MCA data" if sourced else ""),
        "rulebook_version": book.version,
        "template": filename,
        "warnings": warnings,
        "scenarios": [{
            "number": s.number, "test_case": f"TS-{s.number:02d}", "name": s.name, "source": s.source,
            "path": list(s.path), "driver_count": s.driver_count, "vehicle_count": s.vehicle_count,
            "structure": checks[s.number],
            "requirements": [r for r in results if r["scenario"] == s.number],
            "rule_conflicts": [c for c in conflicts if c["scenario"] == s.number],
        } for s in scenarios],
    }
    return download.content, report


def _structure_checks(book: Rulebook, data: dict[str, dict[str, Any]], scenarios: list[Scenario]) -> dict[int, list[str]]:
    """Per scenario: problems with path or detail counts (empty list = OK)."""
    problems: dict[int, list[str]] = {s.number: [] for s in scenarios}

    def cell(row: dict[str, Any], names: set[str]) -> str:
        return next((str(v) for h, v in row.items() if _squash(h) in names), "")

    for scenario in scenarios:
        prefix = f"TS-{scenario.number:02d}-"
        policy = [row for row in data.get("Policy", {}).get("data", [])
                  if cell(row, {"testcase", "testcaseno"}).startswith(prefix)]
        transactions = tuple(cell(row, {"transactions", "transactiontype"}) for row in policy)
        if transactions != scenario.path:
            problems[scenario.number].append(f"Policy transactions {transactions} != planned {scenario.path}")
        for sheet in book.detail_sheets:
            rows = [row for row in data.get(sheet, {}).get("data", [])
                    if any(_squash(h) in {"testcase", "testcaseno"} and str(v).startswith(prefix) for h, v in row.items())]
            count = _count_for(book, sheet, scenario.driver_count, scenario.vehicle_count)
            expected = len(scenario.path) * count
            if book.detail_changes and any(item.sheet == sheet for item in book.detail_changes.sheets):
                # The generation slot numbers the test case inside its group, as the engine saw it:
                # plus the added record's rows, minus the rows after a requested record's Delete.
                _, extra_rows, last_rows = detail_change_plan(
                    book.detail_changes, scenario.path, scenario.slot, count=count)
                expected += sum(extra_rows) - last_rows.count(False)
            if sheet in data and len(rows) != expected:
                problems[scenario.number].append(f"{sheet}: {len(rows)} rows, expected {expected}")
    return problems


def report_markdown(report: dict[str, Any], workbook_path: Path) -> str:
    total = sum(len(s["requirements"]) for s in report["scenarios"])
    passed = sum(r["status"] == "pass" for s in report["scenarios"] for r in s["requirements"])
    structural = sum(bool(s["structure"]) for s in report["scenarios"])
    lines = [
        "# MCA scenario generation report", "",
        f"- Workbook: `{workbook_path}`",
        f"- Mode: {report['mode']} | rulebook v{report['rulebook_version']} | template `{report['template']}`",
        f"- Requirements: **{passed}/{total} pass**; scenarios with structure problems: **{structural}**",
        "", "| # | Test Case | Scenario | Path | Drivers | Vehicles | Requirements |",
        "|---|---|---|---|---|---|---|",
    ]
    for s in report["scenarios"]:
        ok = sum(r["status"] == "pass" for r in s["requirements"])
        lines.append(f"| {s['number']} | {s['test_case']} | {s['name']} | {' > '.join(s['path'])} | "
                     f"{s['driver_count']} | {s['vehicle_count']} | {ok}/{len(s['requirements'])} |")
    for s in report["scenarios"]:
        lines += ["", f"## {s['test_case']} — {s['name']}"]
        if s["source"]:
            lines.append(f"> {s['source']}")
        for problem in s["structure"]:
            lines.append(f"- STRUCTURE: {problem}")
        for r in s["requirements"]:
            scope = ", ".join(filter(None, [", ".join(r["transactions"]),
                                            "detail " + ", ".join(map(str, r["details"])) if r["details"] else ""]))
            mark = {"pass": "PASS", "fail": "FAIL", "no_rows": "NO ROWS"}[r["status"]]
            lines.append(f"- {mark} — {r['sheet']} `{r['header']}` = `{r['value']}`"
                         + (f" ({scope})" if scope else "") + f" — {r['cells']} cell(s)")
            for miss in r["mismatches"][:5]:
                lines.append(f"  - {miss['case']}: got `{miss['actual']}`")
        for c in s["rule_conflicts"]:
            lines.append(f"- RULE OVERRIDDEN — {c['case']} {c['sheet']} `{c['header']}`: kept `{c['pinned_value']}`, "
                         f"rulebook `{c['owner']}` would write `{c['owner_value']}`")
    if report["warnings"]:
        lines += ["", "## Fixed rules replaced by scenario values", *[f"- {w}" for w in report["warnings"]]]
    return "\n".join(lines) + "\n"


def catalog(book: Rulebook, sheet: str | None, search: str | None) -> str:
    owners: dict[str, list[str]] = {}
    for rule in book.rules:
        owners.setdefault(rule.target, []).append(f"rule:{rule.id}")
    for link in book.links:
        owners.setdefault(link.target, []).append(f"link:{link.id}")
    lines = [f"MCA rulebook v{book.version} — transaction paths:"]
    lines += [f"  path {i + 1}: {' > '.join(path)}" for i, path in enumerate(book.transaction_paths)]
    counts = dict(book.detail_count_from)
    lines += ["  detail sheets (rows per transaction): " + ", ".join(
                  f"{name} ({'driver count' if _squash(counts.get(name, name)) == 'driver' else 'vehicle count' if _squash(counts.get(name, name)) == 'vehicle' else '1'})"
                  for name in sorted(book.detail_sheets)),
              f"  scenario sheets (one row per scenario): {', '.join(sorted(book.scenario_sheets))}"]
    if book.detail_changes:
        changes = book.detail_changes
        lines += [f"  driver/vehicle changes on {', '.join(sorted(changes.transactions))}: "
                  f"{' > '.join(changes.rotation)} by test case number; Add/Delete use position count + 1, "
                  "Edit uses position 1"]
    lines += [""]
    for field in book.fields:
        if sheet and _squash(field.sheet) != _squash(sheet):
            continue
        text = " ".join([field.id, field.sheet, field.header, *map(str, field.allowed_values)])
        if search and _squash(search) not in _squash(text):
            continue
        tags = []
        if _is_structural(field):
            tags.append("STRUCTURAL (not overridable)")
        if field.allowed_values:
            tags.append("options: " + " | ".join(map(str, field.allowed_values)))
        if field.randomize:
            tags.append("random pick")
        if field.required_when:
            tags.append("required when " + json.dumps(field.required_when))
        if field.pattern:
            tags.append(f"pattern {field.pattern}")
        tags += owners.get(field.id, [])
        lines.append(f"{field.id:48} {field.sheet}!{field.header}" + (f"  [{'; '.join(tags)}]" if tags else ""))
    return "\n".join(lines)


def main_cli(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)
    cat = sub.add_parser("catalog")
    cat.add_argument("--sheet")
    cat.add_argument("--search")
    chk = sub.add_parser("check")
    chk.add_argument("spec", type=Path)
    gen = sub.add_parser("run")
    gen.add_argument("spec", type=Path)
    gen.add_argument("--out", type=Path, required=True)
    gen.add_argument("--template", type=Path)
    gen.add_argument("--offline", action="store_true", help="stub model: no API calls (smoke test)")
    gen.add_argument("--local-data", action="store_true",
                     help="copy real driver/vehicle/insured records from LOCAL_AUTO_DATA_DIR into the export")
    args = parser.parse_args(argv)
    book = _book()
    if args.command == "catalog":
        print(catalog(book, args.sheet, args.search))
        return 0
    spec = json.loads(args.spec.read_text())
    try:
        scenarios = load_spec(book, spec)
    except SpecError as exc:
        print(f"SPEC INVALID\n{exc}", file=sys.stderr)
        return 1
    if args.command == "check":
        print(f"SPEC OK — {len(spec['scenarios'])} scenario(s) -> {len(scenarios)} test case(s) after repeats, "
              f"{len({s.group for s in scenarios})} generation group(s) (one per driver/vehicle count)")
        for s in scenarios:
            print(f"  TS-{s.number:02d} {s.name}: {s.driver_count}D/{s.vehicle_count}V, "
                  f"path {' > '.join(s.path)}, {len(s.sets)} pinned value(s)")
        try:
            _, warnings = parse_overrides(book, global_overrides(scenarios), scenario_count=len(scenarios))
        except RulebookError:
            warnings = []
        for warning in warnings:
            print(f"  WARNING {warning}")
        return 0
    content, report = run(book, scenarios, args.template, args.offline, str(spec.get("instructions") or ""),
                          local_data_root() if args.local_data else None)
    args.out.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    workbook_path = args.out / f"MCA_scenarios_{stamp}{'_OFFLINE' if args.offline else ''}.xlsx"
    workbook_path.write_bytes(content)
    (args.out / f"MCA_scenarios_{stamp}_report.json").write_text(json.dumps(report, indent=2, default=str))
    markdown = report_markdown(report, workbook_path)
    (args.out / f"MCA_scenarios_{stamp}_report.md").write_text(markdown)
    print(markdown)
    failed = any(r["status"] != "pass" for s in report["scenarios"] for r in s["requirements"]) or any(
        s["structure"] for s in report["scenarios"])
    return 2 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main_cli())
