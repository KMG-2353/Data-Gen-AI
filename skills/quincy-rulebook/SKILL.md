---
name: quincy-rulebook
description: Use when an insurance test-data rule in Data-Gen-AI must change — a field dependency, allowed value, transaction path or sequence, or Yes/No flag logic — including when the user attaches a meeting recording (.mp4/.mov), call notes or transcript (.docx/.txt/.vtt), screenshots, or a written QA observation describing how generated data should behave. Not for column/sheet changes in a new template (qui-input-update), QA defect trackers (Dgen-defect-analysis), or ordinary data generation (Quin-scnerio).
---

# Quincy Rulebook

Maintain `backend/rulebooks/<lob>.json` as business data consumed by the backend. Read `backend/rulebooks/README.md` for the supported rule format and activation checks. The uploaded header workbook defines output sheet names, header names, order, and duplicates. The rulebook maps them to stable field IDs and stores approved behavior. Never infer a universal rule from an example cell alone; use the user's stated business rule or another explicit source.

For a rule change, locate the target field ID and all rules that read or write it. Translate the user's condition into the supported `when` tree and `value` action; use a named lookup for a source-to-output mapping, or field-level `allowed_values`, `pattern`, `required`, and `required_when` for dropdown and format constraints. Include transaction and count scope when supplied; preserve unrelated LOBs and fields. Reject ambiguous outcomes such as "field is off" until the intended generated cell value is clear. If the requested behavior needs an unsupported operator, say which engine capability is missing and add it with a test before changing the active rulebook.

For a header change, compare the updated workbook with `template.sheets`. Preserve field IDs for renames, update the corresponding `header` mapping, and check every rule reference. Assign IDs to new fields and remove obsolete mappings only after verifying no rule depends on them. Distinguish similarly named sheets and repeated headers by exact sheet and unique column header. For a new LOB, use `backend/scripts/bootstrap_rulebook.py` to create a draft field catalog, add a human-facing `ui.label`, and configure transaction sheet groups only when the LOB has that structure. Review IDs and add only confirmed rules before activation.

Increment the rulebook version for behavior or template changes. Validate JSON, references, sheet groups, dependency order, and conflicts. Run focused tests in `backend/tests/rulebook` and the affected LOB tests. Compare representative matching and nonmatching scenarios and verify that generated sheets remain linked. Keep the approved rulebook in a runtime `DATA_RULEBOOK_DIR` for updates without rebuilding the application, and replace files atomically after validation. The frontend sends only the LOB selection and workbook.

## Complete flow for a rule change from a recording, notes or observation

When the request comes with a recording, call notes, screenshots or a written observation, finish every step below in the same turn, in this order: analyse every attachment, change the rulebook, then generate a fresh output workbook. The deliverable is that new workbook, not only an edited rulebook. Generate it even when the user did not ask for it.

1. **Analyse every attachment.** Copy each one into a fresh scratch dir.
   - Notes or transcript (`.docx`): `pandoc <file> -t plain --wrap=none`. Read it first; it gives the timestamps for the recording.
   - Recording: always watch it with the `watch` skill, also when a transcript is attached. The transcript has no on-screen evidence: dropdown options, highlighted cells, typed labels, which test cases are being shown. When a transcript exists, pass `--no-whisper` so meeting audio is not uploaded. Pass `--timestamps` for each moment the speaker points at the screen ("here", "these two rows", "this value"), `--resolution 1024` so cells are readable, and `--max-frames 80` for a call over 10 minutes. Read every frame, in batches of about eight.
   - Screenshots: read them.
   - Weigh the evidence in this order: on-screen labels and values set exact cell text, spoken rules set behaviour, and sample rows in a template never set a rule. Notes the speaker types on screen and says to ignore are not rules, but they can confirm cell text.
   - Before asking what a portal field means, search the other Quincy handlers and rulebooks (`backend/app/policies/pap_quincy.py`, for example, holds the Retroactive / Retro Option pairs). MCA runs on the same portal.
   - When QA names the test cases that look wrong, find what those test cases share (path, change kind from the rotation, driver/vehicle count). That shared trait is the defect class to fix, not the individual rows.
   - Write the rule list. For each rule give the sheet and field, the condition (transaction, driver/vehicle position), the resulting cell value, and its source (timestamp or quote).
   - Ask the user, all questions in one batch, when two readings give different cell values (for example a spoken name and a typed label).
   - A new or removed column or sheet goes to `qui-input-update` first.
2. **Write the tests first.** Add `backend/tests/policies/test_mca_<topic>.py` with one test per rule. Drive it through `/api/generate` with the stub-model helper in `test_mca_review_rules.py`. Run it and watch it fail.
3. **Change the rulebook as data.** Use the method above: lookups, rule `when`/`value`, `carry_forward`, `links`, `structure.transaction_paths` and `path_cycle` (the share of test cases per path), field `weights`, `list_count` and `at_most` (a limit never above another field), and `allocations` (a total split into credits/debits, e.g. IRPM). Bump `version`.
   - Edit code only for a named code hook, such as the policy dates in `mca.py` `_align_policy_dates`.
   - Keep the `MCA_PROFILE` mirror in `mca.py` equal to `structure`.
   - Validate with `scripts/validate_rulebook.py rulebooks/mca.json --template <latest header workbook>`.
4. **Run the whole suite** (`cd backend && .venv/bin/python -m pytest -q`). Update older tests that encoded the old rule, keeping each test's intent. A step-count change shifts IDs, row strides (`[::4]`) and per-path lists. Finish green.
5. **Generate the new output file.**
   - Spec: the newest QA scenario spec in `Data/scenario-runs/` (`mca_*.json`). Write one with the `Quin-scnerio` skill if none fits, or if the newest one pins something the new rules change (for example paths, when the share of test cases that cancel changed). Name it `mca_<source>_<date>.json`, and give each scenario a `source` that cites the new rule.
   - From `backend/`, run `scripts/mca_scenarios.py check <spec>`, then a free `run <spec> --out <scratch dir> --offline` smoke test. Fix any structure problem before the live run.
   - Then run `scripts/mca_scenarios.py run <spec> --out ../Data/scenario-runs --local-data > ../Data/scenario-runs/run_<date>-<topic>.log 2>&1`. Use the `--local-data` live run for QA hand-off. `--offline` is only a smoke test; say so if that is all that ran.
   - Leave out `--template`: the script then builds a headers-only workbook from `template.sheets`. QA's workbooks contain sample rows, and the app copies their row patterns (`auto_template.py`), which can override rules. For example, a coverage-tab `Transaction` Yes on Endorsement came from the sample rows.
   - Open the workbook and check that each new rule is visible in the cells, and that the report has no FAIL.
6. **Update the docs.** Edit the version line in `backend/rulebooks/README.md` and `backend/rulebooks/CLAUDE.md`. Also edit any user-facing wording in `Quin-scnerio` (paths, which transaction adds drivers or vehicles).
7. **Report to the user:**
   - The rules found, each with its source.
   - What changed: the rulebook version, code hooks, and tests.
   - The test result.
   - The output workbook path, its report summary, and a few rows that show each rule.
   - Open questions.


Stop and go back a step if you catch yourself thinking:

- "The transcript covers it, I can skip the recording." The cell text and the rows being discussed are on screen only. Watch it.
- "The rulebook and tests are done; the output can wait." Every change from a recording or notes ends with a fresh workbook from step 5.
- "The old spec still runs." If it pins values the new rules changed, write a new spec.
