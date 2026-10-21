"""Create a draft field catalog from a header workbook for a new LOB.

This reads headers only. Review field identities and add confirmed rules before
placing the draft in DATA_RULEBOOK_DIR as the active LOB configuration.
"""
from __future__ import annotations

import argparse
from collections import Counter
import json
from pathlib import Path
import re

from openpyxl import load_workbook


def slug(value: str) -> str:
    result = re.sub(r"[^a-z0-9]+", "_", value.casefold()).strip("_")
    return result or "field"


def catalog(path: Path, lob: str, prefix: str, display_name: str,
            group: str, detail_counts: bool) -> dict:
    workbook = load_workbook(path, read_only=True, data_only=False)
    fields: list[dict[str, str]] = []
    sheets: dict[str, list[str]] = {}
    used_ids: set[str] = set()
    try:
        for sheet in workbook.worksheets:
            headers = [str(cell.value) for cell in sheet[1] if cell.value]
            if not headers:
                continue
            sheets[sheet.title] = headers
            occurrences: Counter[str] = Counter()
            for index, header in enumerate(headers, 1):
                occurrences[header] += 1
                unique = f"{header} (Col {index})" if headers.count(header) > 1 else header
                identifier = f"{slug(sheet.title)}.{slug(header)}"
                if occurrences[header] > 1:
                    identifier += f"_{occurrences[header]}"
                base = identifier
                suffix = 2
                while identifier in used_ids:
                    identifier = f"{base}_{suffix}"
                    suffix += 1
                used_ids.add(identifier)
                fields.append({"id": identifier, "sheet": sheet.title, "header": unique})
    finally:
        workbook.close()
    return {
        "lob": lob.upper(), "version": "1",
        "ui": {"label": display_name, "group": group, "detail_counts": detail_counts},
        "template": {
            "filename_prefixes": [prefix], "sheets": sheets,
        }, "fields": fields, "rules": [],
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path)
    parser.add_argument("--lob", required=True)
    parser.add_argument("--filename-prefix", required=True)
    parser.add_argument("--display-name", required=True)
    parser.add_argument("--group", choices=("Monoline", "Multiline"), default="Monoline")
    parser.add_argument("--detail-counts", action="store_true")
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    if not re.fullmatch(r"[A-Z][A-Z0-9_]{1,19}", args.lob.upper()):
        parser.error("LOB must contain 2-20 uppercase letters, digits or underscores")
    result = catalog(args.template, args.lob, args.filename_prefix,
                     args.display_name, args.group, args.detail_counts)
    with args.output.open("x", encoding="utf-8") as target:
        json.dump(result, target, indent=2, ensure_ascii=False)
        target.write("\n")
