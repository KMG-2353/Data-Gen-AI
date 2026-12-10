"""Reconcile a configured LOB rulebook with a new revision of its header workbook.

The header workbook is authoritative for sheet names, headers and order. This
script compares it with ``template.sheets`` and the ``fields`` catalog, then
(with ``--write``) rewrites the snapshot and catalog:

* unchanged headers keep their field (ID and every constraint);
* a header that differs only in case, spacing or punctuation on the same sheet
  is a rename and keeps its field ID; ``--rename "Sheet|Old=>New"`` declares
  any other rename;
* new headers get draft IDs (``<sheet>.<header>`` slug, no constraints);
* removed headers drop their field, and rules that *target* a dropped field
  are dropped with it. A rule, link or carry-forward entry that only *reads*
  a dropped field blocks the write: a person must decide what replaces it;
* removed sheets leave the structure groups and ``detail_count_from``; a new
  sheet must be placed with ``--sheet-group "Sheet=transaction_sheets"`` (or
  ``scenario_sheets`` / ``detail_sheets`` / ``none``) when the rulebook has
  a transaction structure. ``--sheet-group`` also moves an existing sheet, and
  ``--count-from "Sheet=Vehicle"`` sizes a detail sheet by the Driver or
  Vehicle count (a detail sheet without one gets one row per transaction).

Reads headers only (row 1), never sample data. Without ``--write`` it only
reports. The written file still has to pass ``validate_rulebook.py``.
"""
from __future__ import annotations

import argparse
from collections import Counter
import json
from pathlib import Path
import re
import sys

from openpyxl import load_workbook

GROUPS = ("transaction_sheets", "scenario_sheets", "detail_sheets")


def slug(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", value.casefold()).strip("_") or "field"


def loose(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", value.casefold()).strip()


def read_headers(path: Path) -> dict[str, list[str]]:
    """Row-1 headers per sheet, exactly as upload and validate_rulebook read them."""
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        return {
            sheet.title: row
            for sheet in workbook.worksheets
            if (row := [str(value) for value in next(sheet.iter_rows(max_row=1, values_only=True), ()) if value])
        }
    finally:
        workbook.close()


def read_hidden_sheets(path: Path) -> list[str]:
    """Sheets the workbook hides; the rulebook records them so exports keep them hidden."""
    workbook = load_workbook(path, read_only=True)
    try:
        return [sheet.title for sheet in workbook.worksheets if sheet.sheet_state != "visible"]
    finally:
        workbook.close()


def unique_headers(headers: list[str]) -> list[str]:
    return [f"{h} (Col {i})" if headers.count(h) > 1 else h for i, h in enumerate(headers, 1)]


def field_refs(node) -> set[str]:
    """Every string value under a ``ref``/``target``/``source``/``field``/``total``/``note``/``at_most``
    key or ``keep``/``watch``/``fields`` list."""
    found: set[str] = set()
    if isinstance(node, dict):
        for key, value in node.items():
            if key in {"ref", "target", "source", "field", "total", "note", "at_most"} and isinstance(value, str):
                found.add(value)
            elif key in {"keep", "watch", "fields"} and isinstance(value, list):
                found.update(v for v in value if isinstance(v, str))
            else:
                found |= field_refs(value)
    elif isinstance(node, list):
        for item in node:
            found |= field_refs(item)
    return found


def parse_renames(items: list[str]) -> dict[tuple[str, str], str]:
    renames = {}
    for item in items:
        match = re.fullmatch(r"(.+?)\|(.+)=>(.+)", item)
        if not match:
            raise SystemExit(f"bad --rename {item!r}; use 'Sheet|Old header=>New header'")
        renames[(match[1], match[2])] = match[3]
    return renames


def reconcile(book: dict, new_sheets: dict[str, list[str]], renames: dict[tuple[str, str], str],
              sheet_groups: dict[str, str], count_from: dict[str, str] | None = None,
              hidden: list[str] | None = None) -> tuple[dict, dict]:
    count_from = count_from or {}
    old_sheets: dict[str, list[str]] = book["template"]["sheets"]
    by_location = {(f["sheet"], f["header"]): f for f in book["fields"]}
    report: dict = {"sheets_added": [], "sheets_removed": [], "headers_added": [], "headers_removed": [],
                    "renamed": [], "order_changed": [], "regrouped": [], "visibility_changed": [], "rules_dropped": [], "blocking": [], "new_ids": []}

    report["sheets_added"] = [s for s in new_sheets if s not in old_sheets]
    report["sheets_removed"] = [s for s in old_sheets if s not in new_sheets]

    # Match each new (sheet, unique header) to an old field: exact, declared rename, then loose rename.
    kept: dict[tuple[str, str], dict] = {}
    for sheet, headers in new_sheets.items():
        old_unique = unique_headers(old_sheets.get(sheet, []))
        new_unique = unique_headers(headers)
        unmatched_old = [h for h in old_unique if h not in new_unique]
        for header in new_unique:
            if (sheet, header) in by_location and header in old_unique:
                kept[(sheet, header)] = by_location[(sheet, header)]
        for header in new_unique:
            if (sheet, header) in kept:
                continue
            source = next((old for (s, old), new in renames.items() if s == sheet and new == header), None)
            if source is None:
                candidates = [old for old in unmatched_old if loose(old) == loose(header)]
                source = candidates[0] if len(candidates) == 1 else None
            if source is not None and source in unmatched_old and (sheet, source) in by_location:
                unmatched_old.remove(source)
                kept[(sheet, header)] = {**by_location[(sheet, source)], "header": header}
                report["renamed"].append({"sheet": sheet, "from": source, "to": header,
                                          "id": by_location[(sheet, source)]["id"]})
        if sheet in old_sheets:
            old_order = [by_location[(sheet, h)]["id"] for h in old_unique if (sheet, h) in by_location]
            new_order = [kept[(sheet, h)]["id"] for h in new_unique if (sheet, h) in kept]
            surviving = set(new_order)
            if [i for i in old_order if i in surviving] != new_order:
                report["order_changed"].append(sheet)

    kept_ids = {f["id"] for f in kept.values()}
    dropped = [f for f in book["fields"] if f["id"] not in kept_ids]
    dropped_ids = {f["id"] for f in dropped}
    report["headers_removed"] = [{"sheet": f["sheet"], "header": f["header"], "id": f["id"]} for f in dropped]

    used_ids = set(kept_ids)
    fields = []
    for sheet, headers in new_sheets.items():
        for header in unique_headers(headers):
            if (sheet, header) in kept:
                fields.append(kept[(sheet, header)])
                continue
            base = identifier = f"{slug(sheet)}.{slug(re.sub(r' [(]Col [0-9]+[)]$', '', header))}"
            suffix = 2
            while identifier in used_ids:
                identifier, suffix = f"{base}_{suffix}", suffix + 1
            used_ids.add(identifier)
            fields.append({"id": identifier, "sheet": sheet, "header": header})
            report["headers_added"].append({"sheet": sheet, "header": header, "id": identifier})
            report["new_ids"].append(identifier)

    rules = []
    for rule in book.get("rules", []):
        if rule["target"] in dropped_ids:
            report["rules_dropped"].append({"id": rule["id"], "target": rule["target"]})
            continue
        reads = field_refs({k: v for k, v in rule.items() if k != "target"}) & dropped_ids
        if reads:
            report["blocking"].append(f"rule {rule['id']} reads removed field(s) {sorted(reads)}")
        rules.append(rule)
    for field in fields:
        if field.get("at_most") in dropped_ids:
            report["blocking"].append(f"field {field['id']} at_most names removed field {field['at_most']}")
    for section in ("carry_forward", "links", "allocations", "change_markers"):
        for entry in book.get(section, []):
            if section == "carry_forward":
                gone = set(entry.get("keep", [])) & dropped_ids
                reads = field_refs(entry.get("when")) & dropped_ids
                if gone and not reads:
                    entry["keep"] = [k for k in entry["keep"] if k not in dropped_ids]
                if reads:
                    report["blocking"].append(f"carry_forward for {entry.get('sheet')} reads removed {sorted(reads)}")
            else:
                hits = field_refs(entry) & dropped_ids
                if hits:
                    report["blocking"].append(f"{section[:-1]} {json.dumps(entry)[:120]} uses removed {sorted(hits)}")
        if section == "carry_forward":
            book[section] = [e for e in book.get(section, []) if e.get("sheet") in new_sheets]

    structure = book.get("structure")
    if structure:
        label_hits = field_refs(structure.get("detail_count_label")) & dropped_ids
        if label_hits:
            report["blocking"].append(f"structure detail_count_label uses removed {sorted(label_hits)}")
        for group in GROUPS:
            if group in structure:
                structure[group] = [s for s in structure[group] if s in new_sheets]
        if "detail_count_from" in structure:
            structure["detail_count_from"] = {
                s: src for s, src in structure["detail_count_from"].items() if s in new_sheets and src in new_sheets}
        for sheet, group in sheet_groups.items():
            if group not in (*GROUPS, "none"):
                raise SystemExit(f"unknown sheet group {group!r}")
            if sheet not in new_sheets:
                raise SystemExit(f"--sheet-group names {sheet!r}, which is not in the workbook")
            current = next((g for g in GROUPS if sheet in structure.get(g, [])), "none")
            if current != group:
                for g in GROUPS:
                    if sheet in structure.get(g, []):
                        structure[g].remove(sheet)
                if group in GROUPS:
                    structure.setdefault(group, []).append(sheet)
                if sheet not in report["sheets_added"]:
                    report["regrouped"].append(f"{sheet}: {current} -> {group}")
        for sheet in report["sheets_added"]:
            if sheet not in sheet_groups and structure.get("transaction_paths"):
                report["blocking"].append(
                    f"new sheet {sheet!r} needs --sheet-group '{sheet}=transaction_sheets|scenario_sheets|detail_sheets|none'")
        for sheet, source in count_from.items():
            if sheet not in structure.get("detail_sheets", []) or source not in structure.get("detail_sheets", []):
                raise SystemExit(f"--count-from {sheet}={source}: both must be detail sheets")
            if structure.setdefault("detail_count_from", {}).get(sheet) != source:
                structure["detail_count_from"][sheet] = source
                report["regrouped"].append(f"{sheet}: row count follows {source}")
        for sheet in list(structure.get("detail_count_from", {})):
            if sheet not in structure.get("detail_sheets", []):
                del structure["detail_count_from"][sheet]

    old_hidden = book["template"].get("hidden_sheets", [])
    new_hidden = [s for s in new_sheets if s in (old_hidden if hidden is None else hidden)]
    report["visibility_changed"] = (
        [f"{s}: hidden -> visible" for s in old_hidden if s in new_sheets and s not in new_hidden]
        + [f"{s}: visible -> hidden" for s in new_hidden if s not in old_hidden and s in old_sheets])
    if len(new_hidden) >= len(new_sheets):
        report["blocking"].append("the workbook hides every sheet; an export needs one visible sheet")

    updated = dict(book)
    updated["template"] = {**book["template"], "sheets": new_sheets}
    if new_hidden:
        updated["template"]["hidden_sheets"] = new_hidden
    else:
        updated["template"].pop("hidden_sheets", None)
    updated["fields"] = fields
    updated["rules"] = rules
    if not report["blocking"] and (report["sheets_added"] or report["sheets_removed"] or report["headers_added"]
                                   or report["headers_removed"] or report["renamed"] or report["order_changed"]
                                   or report["regrouped"] or report["visibility_changed"]):
        version = str(book.get("version", "0"))
        updated["version"] = str(int(version) + 1) if version.isdigit() else version
    return updated, report


def print_report(report: dict, old_version: str, new_version: str) -> None:
    def section(title, items, fmt):
        print(f"\n{title} ({len(items)})")
        for item in items:
            print("  " + fmt(item))
    print(f"rulebook version {old_version} -> {new_version}")
    section("Sheets added", report["sheets_added"], str)
    section("Sheets removed", report["sheets_removed"], str)
    section("Headers added (draft IDs, no constraints yet)", report["headers_added"],
            lambda i: f"{i['sheet']} | {i['header']!r} -> {i['id']}")
    section("Headers removed (field dropped)", report["headers_removed"],
            lambda i: f"{i['sheet']} | {i['header']!r} ({i['id']})")
    section("Renamed (field ID kept)", report["renamed"],
            lambda i: f"{i['sheet']} | {i['from']!r} -> {i['to']!r} ({i['id']})")
    section("Column order changed", report["order_changed"], str)
    section("Structure regrouped", report["regrouped"], str)
    section("Sheet visibility changed", report["visibility_changed"], str)
    section("Rules dropped with their target field", report["rules_dropped"],
            lambda i: f"{i['id']} -> {i['target']}")
    section("BLOCKING (needs a human decision)", report["blocking"], str)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("rulebook", type=Path)
    parser.add_argument("template", type=Path, help="new header workbook (.xlsx)")
    parser.add_argument("--rename", action="append", default=[], metavar="'Sheet|Old=>New'")
    parser.add_argument("--sheet-group", action="append", default=[], metavar="'Sheet=group'")
    parser.add_argument("--count-from", action="append", default=[], metavar="'Sheet=Driver|Vehicle'")
    parser.add_argument("--write", action="store_true", help="rewrite the rulebook in place")
    parser.add_argument("--json", action="store_true", help="print the report as JSON")
    args = parser.parse_args()

    book = json.loads(args.rulebook.read_text(encoding="utf-8"))
    groups = dict(item.split("=", 1) for item in args.sheet_group)
    counts = dict(item.split("=", 1) for item in args.count_from)
    updated, report = reconcile(book, read_headers(args.template), parse_renames(args.rename), groups, counts,
                                read_hidden_sheets(args.template))
    if args.json:
        print(json.dumps(report, indent=2))
    else:
        print_report(report, str(book.get("version")), str(updated.get("version")))
    if report["blocking"]:
        print("\nNot written: resolve the blocking items first.", file=sys.stderr)
        return 2
    if args.write:
        tmp = args.rulebook.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(updated, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        tmp.replace(args.rulebook)
        print(f"\nwrote {args.rulebook}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
