---
name: quincy-rulebook
description: Maintain the editable insurance test-data rulebooks in Data-Gen-AI when a LOB template, field dependency, allowed value, or transaction path changes. Do not use for ordinary data generation.
---

# Quincy Rulebook

Maintain `backend/rulebooks/<lob>.json` as business data consumed by the backend. Read `backend/rulebooks/README.md` for the supported rule format and activation checks. The uploaded header workbook defines output sheet names, header names, order, and duplicates. The rulebook maps them to stable field IDs and stores approved behavior. Never infer a universal rule from an example cell alone; use the user's stated business rule or another explicit source.

For a rule change, locate the target field ID and all rules that read or write it. Translate the user's condition into the supported `when` tree and `value` action; use a named lookup for a source-to-output mapping, or field-level `allowed_values`, `pattern`, `required`, and `required_when` for dropdown and format constraints. Include transaction and count scope when supplied; preserve unrelated LOBs and fields. Reject ambiguous outcomes such as "field is off" until the intended generated cell value is clear. If the requested behavior needs an unsupported operator, say which engine capability is missing and add it with a test before changing the active rulebook.

For a header change, compare the updated workbook with `template.sheets`. Preserve field IDs for renames, update the corresponding `header` mapping, and check every rule reference. Assign IDs to new fields and remove obsolete mappings only after verifying no rule depends on them. Distinguish similarly named sheets and repeated headers by exact sheet and unique column header. For a new LOB, use `backend/scripts/bootstrap_rulebook.py` to create a draft field catalog, add a human-facing `ui.label`, and configure transaction sheet groups only when the LOB has that structure. Review IDs and add only confirmed rules before activation.

Increment the rulebook version for behavior or template changes. Validate JSON, references, sheet groups, dependency order, and conflicts. Run focused tests in `backend/tests/rulebook` and the affected LOB tests. Compare representative matching and nonmatching scenarios and verify that generated sheets remain linked. Keep the approved rulebook in a runtime `DATA_RULEBOOK_DIR` for updates without rebuilding the application, and replace files atomically after validation. The frontend sends only the LOB selection and workbook.
