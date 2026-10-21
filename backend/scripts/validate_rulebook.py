"""Validate one configured LOB and optionally its current header workbook."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app.rulebook.configured import RulebookError, load_rulebook, validate_template


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("rulebook", type=Path)
    parser.add_argument("--template", type=Path)
    args = parser.parse_args()
    try:
        book = load_rulebook(args.rulebook)
        if args.template:
            workbook = load_workbook(args.template, read_only=True, data_only=False)
            try:
                headers = {
                    sheet.title: [str(cell.value) for cell in sheet[1] if cell.value]
                    for sheet in workbook.worksheets
                }
            finally:
                workbook.close()
            validate_template(book, args.template.name, headers)
        print(f"valid lob={book.lob} version={book.version} fields={len(book.fields)} rules={len(book.rules)} digest={book.digest}")
    except (RulebookError, OSError, ValueError) as exc:
        parser.exit(1, f"invalid rulebook: {exc}\n")
