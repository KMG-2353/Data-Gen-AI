from openai import OpenAI
import json
import os
import time
import random
import re
from datetime import date
from typing import Any
from app.rulebook.primitives import (
    # S2 decision: effective/expiration/endorsement dates emit MM/DD/YYYY across
    # all templates (was format_date_compact "06222026"; unified to slash per QA
    # sign-off — see DF-IM-001 sibling: eff/exp shipped as "07272026").
    format_date_slash as _format_mmddyyyy,
    add_one_year as _add_one_year,
    find_header_key as _find_header_key,
    normalize_sheet_name as _normalize_sheet_name,
)

# Rows requested per LLM call. Small enough that the model reliably returns the
# exact count without truncating its JSON (the "asked 50, got 16" defect);
# generate_test_data loops batches until the full requested count is reached.
_GEN_BATCH_SIZE = int(os.getenv("GEN_BATCH_SIZE", "20"))


def _clean_response_text(text: str) -> str:
    """Normalize common fenced-code formatting around model output."""
    cleaned = text.strip()
    if cleaned.startswith("```json"):
        cleaned = cleaned[7:]
    if cleaned.startswith("```"):
        cleaned = cleaned[3:]
    if cleaned.endswith("```"):
        cleaned = cleaned[:-3]
    return cleaned.strip()


def _parse_json_array(text: str) -> list[dict[str, Any]]:
    """Parse model output, extracting array from wrapped objects when needed."""
    cleaned = _clean_response_text(text)

    # raw_decode stops at the first complete JSON value, ignoring any trailing
    # content the LLM may have appended (duplicate objects, commentary, etc.)
    parsed, _ = json.JSONDecoder().raw_decode(cleaned)

    if isinstance(parsed, list):
        return parsed

    if isinstance(parsed, dict):
        # Look for any value that is a list of dicts (the generated rows)
        for value in parsed.values():
            if isinstance(value, list) and value and isinstance(value[0], dict):
                return value
        # Fallback: single dict might be one row
        return [parsed]

    raise ValueError(f"Model output is not a JSON array or wrapped array. Got: {type(parsed)}")


def _extract_effective_expiration_year_range(special_instruction: str) -> tuple[int, int] | None:
    """Extract year range like 2020-2026 when instructions mention effective/expiration dates."""
    if not special_instruction:
        return None

    text = special_instruction.lower()
    has_date_intent = any(
        phrase in text
        for phrase in [
            "effective",
            "expiration",
            "expiry",
            "effective date",
            "expiration date",
        ]
    )
    if not has_date_intent:
        return None

    match = re.search(r"(20\d{2})\s*(?:-|to|–|—)\s*(20\d{2})", text)
    if not match:
        return None

    start_year = int(match.group(1))
    end_year = int(match.group(2))
    if start_year > end_year:
        start_year, end_year = end_year, start_year
    return start_year, end_year


def _has_date_intent(special_instruction: str) -> bool:
    text = (special_instruction or "").lower()
    return any(
        phrase in text
        for phrase in [
            "effective",
            "expiration",
            "expiry",
            "date range",
            "from 20",
            "current date",
            "current year",
        ]
    )


def _include_every_year_requested(special_instruction: str) -> bool:
    text = (special_instruction or "").lower()
    return any(
        phrase in text
        for phrase in [
            "every year",
            "each year",
            "all years",
            "year from",
            "years from",
            "to be included",
            "include all years",
        ]
    )


def _build_date_policy_summary(special_instruction: str) -> str:
    """Return compact guidance injected into the prompt."""
    year_range = _extract_effective_expiration_year_range(special_instruction)
    include_every_year = _include_every_year_requested(special_instruction)

    if year_range:
        start_year, end_year = year_range
        if include_every_year:
            return (
                "Apply date range policy from user instruction: include all years in "
                f"{start_year}-{end_year} across generated rows, and keep expiration one year after effective when possible."
            )
        return (
            "Apply date range policy from user instruction: effective/expiration dates must follow "
            f"the range {start_year}-{end_year}."
        )

    return "No explicit date range instruction. Use current year for effective date; expiration is one year later."


def _enforce_effective_expiration_date_range(
    rows: list[dict[str, Any]],
    special_instruction: str,
) -> list[dict[str, Any]]:
    """Apply instruction-driven policy for effective/expiration dates.

    Key rules enforced deterministically:
    1. All transactions in the same test case (TS-XX) share the SAME effective date,
       except Renewal which gets its own date (300+ days in the past).
    2. For New Business rows: Endorsement Date = Effective Date.
    3. No slashes or dashes — format is MMDDYYYY (8 digits).
    """
    from datetime import timedelta

    year_range = _extract_effective_expiration_year_range(special_instruction)
    effective_candidates = ["effective date", "effective"]
    expiration_candidates = ["expiration date", "expiry date", "expiry", "expiration", "exp date"]
    endorsement_candidates = ["endorsement date", "endorsement"]

    include_every_year = _include_every_year_requested(special_instruction)
    today = date.today()

    effective_cycle: list[int] = []
    if year_range:
        start_year, end_year = year_range
        effective_cycle = list(range(start_year, end_year + 1)) if end_year > start_year else [start_year]

    # Track effective date per test-case group (TS-XX) so all transactions share
    # the same date. Renewal always gets its own independently generated date.
    tc_group_dates: dict[str, date] = {}

    for idx, row in enumerate(rows):
        effective_key = _find_header_key(row, effective_candidates)
        expiration_key = _find_header_key(row, expiration_candidates)
        endorsement_key = _find_header_key(row, endorsement_candidates)
        if not effective_key and not expiration_key:
            continue

        # Extract test case number and derive the group (TS-XX)
        tc_no = ""
        txn_type = ""
        for key, val in row.items():
            kl = key.lower()
            if "test case no" in kl and not tc_no:
                tc_no = str(val or "").strip()
            if "transaction type" in kl and not txn_type:
                txn_type = str(val or "").strip().lower()

        # Group = first two dash-separated segments (TS-XX); handles TS-XX-YY-ZZ too
        # When no test case number exists (e.g. RRG sheets), use row index so each
        # row gets its own unique effective date instead of all sharing the same one.
        if not tc_no:
            tc_group = f"__row_{idx}__"
        else:
            parts = tc_no.split("-")
            tc_group = "-".join(parts[:2]) if len(parts) >= 2 else tc_no

        is_renewal = "renewal" in txn_type
        is_new_business = "new business" in txn_type

        if is_renewal:
            # Renewal: 300–400 days in the past (independent per row)
            days_back = random.randint(300, 400)
            effective_dt = today - timedelta(days=days_back)
        elif tc_group in tc_group_dates:
            # Reuse the date already generated for this test-case group
            effective_dt = tc_group_dates[tc_group]
        else:
            # Generate a new date and cache it for this test-case group.
            # Default (no explicit date instruction): keep the effective date on
            # or after today so it never precedes the Quote Date (data-creation
            # date == today) — coverage cannot begin before the quote is created.
            # [DF-IM-020 / DEF-023 / HO-022 / CARGO-006 / WH-003 / APD-013]
            if not year_range and not _has_date_intent(special_instruction):
                offset = random.randint(0, 60)
                effective_dt = today + timedelta(days=offset)
            elif year_range:
                start_year, end_year = year_range
                if include_every_year and effective_cycle:
                    effective_year = effective_cycle[len(tc_group_dates) % len(effective_cycle)]
                else:
                    effective_year = random.randint(start_year, end_year)
                effective_month = random.randint(1, 12)
                effective_day = random.randint(1, 28)
                effective_dt = date(effective_year, effective_month, effective_day)
            else:
                offset = random.randint(0, 60)
                effective_dt = today + timedelta(days=offset)

            tc_group_dates[tc_group] = effective_dt

        expiration_dt = _add_one_year(effective_dt)
        if year_range and expiration_dt.year > year_range[1]:
            expiration_dt = date(year_range[1], effective_dt.month, effective_dt.day)

        if effective_key:
            row[effective_key] = _format_mmddyyyy(effective_dt)
        if expiration_key:
            row[expiration_key] = _format_mmddyyyy(expiration_dt)

        # For New Business: Endorsement Date must equal Effective Date
        if is_new_business and endorsement_key:
            row[endorsement_key] = _format_mmddyyyy(effective_dt)

    return rows


def configure_openai() -> OpenAI:
    """Configure LLM client, routing to Google or OpenAI based on MODEL_PROVIDER env."""
    provider = os.getenv("MODEL_PROVIDER", "openai").lower()
    if provider == "gemini":
        key = os.getenv("GOOGLE_API_KEY")
        if not key:
            raise ValueError("GOOGLE_API_KEY not found (required when MODEL_PROVIDER=gemini)")
        return OpenAI(
            api_key=key,
            base_url="https://generativelanguage.googleapis.com/v1beta/openai/",
        )
    key = os.getenv("OPENAI_API_KEY")
    if not key:
        raise ValueError("OPENAI_API_KEY not found")
    return OpenAI(api_key=key)


# ---------------------------------------------------------------------------
# Policy type detection (PAP, MCA, etc.)
# ---------------------------------------------------------------------------

def detect_policy_type(filename: str) -> str:
    """Detect insurance policy type from the uploaded filename (legacy fallback).

    Filename prefixes (case-insensitive) determine the handler:
      IMS*  → IMS   (commercial insurance, 9-sheet workbook)
      PAP*  → PAP   (Personal Auto Policy — Quincy)
      MCA*  → MCA   (future auto policy type)
      else  → GENERIC (fallback: preserves baseline main behavior)

    Prefer detect_policy_type_from_headers() when headers are available.
    """
    name = (filename or "").strip().upper()
    # Strip any leading path separators
    name = name.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    if name.startswith("IMS"):
        return "IMS"
    if name.startswith("PAP"):
        return "PAP"
    if name.startswith("MCA"):
        return "MCA"
    if name.startswith("MPA"):
        return "MPA"
    # SPG Commercial Package rater (filename like "SPG_CPGL_...").
    if "CPGL" in name:
        return "CPGL"
    # SPG Inland Marine rater (filename like "SPG_IM_Rater_...").
    if name.startswith("SPG_IM") or "IM_RATER" in name:
        return "IM"
    # SPG commercial-auto raters (filename like "SPG_Cargo_..." / "SPG_APD_...").
    if "CARGO" in name:
        return "CARGO"
    if "_APD" in name or name.startswith("APD"):
        return "APD"
    # SPG Wind/Hail rater (filename like "SPG_WH_...").
    if "_WH" in name or name.startswith("WH"):
        return "WH"
    # SPG Personal Lines raters. DW checked first so the combined HO_DW template
    # (which carries DF sheets too) routes to the Dwelling Fire handler.
    if "_DW" in name:
        return "DW"
    if "_HO" in name:
        return "HO"
    return "GENERIC"


def detect_policy_type_from_headers(headers_by_sheet: dict) -> str:
    """Detect policy type from workbook sheet names and header content.

    Checks sheet names and key header signals in order:
      1. MCA  — commercial-auto policy fields and coverage sheets
      2. PAP  — has driver + vehicle + assignment sheets
      3. IMS  — has 2+ commercial LOB sheets (crime, property, etc.)
      4. GENERIC — fallback

    This is the primary detection path; filename-based detection is a
    legacy fallback for sessions that pre-date header storage.
    """
    sheets_lower = [s.lower().strip() for s in headers_by_sheet.keys()]
    all_headers_lower = [
        h.lower().strip()
        for hdrs in headers_by_sheet.values()
        for h in hdrs
    ]

    # Quincy MCA has its own Policy-level commercial-auto coverage switches
    # and matching coverage sheets. Check before PAP and the broad IMS header
    # signal ("Test Case No") so this template cannot inherit either handler.
    policy_headers = {
        h.lower().strip() for sheet, headers in headers_by_sheet.items()
        if sheet.lower().strip() == "policy" for h in headers
    }
    mca_coverage_sheets = {
        "hired vehicle coverage", "hired vehicle", "non owned vehicle",
        "non-owned vehicle", "drive other car",
    }
    if (
        {"hired vehicle coverage?", "non-owned vehicle coverage?"} <= policy_headers
        and any(h in policy_headers for h in ("business type", "license # / fein"))
        and len(set(sheets_lower) & mca_coverage_sheets) >= 2
    ):
        return "MCA"

    # PAP: must have driver + vehicle + assignment sheets.
    # "Vehical" is a known typo in the Quincy template — treat it as "vehicle".
    has_driver = any("driver" in s for s in sheets_lower)
    has_vehicle = any("vehicle" in s or "vehical" in s for s in sheets_lower)
    has_assignment = any("assignment" in s for s in sheets_lower)
    if has_driver and has_vehicle and has_assignment:
        return "PAP"

    # IMS: two or more commercial LOB sheet names present
    ims_lob_keywords = [
        "crime", "property", "inland marine", "general liability",
        "commercial auto", "optional coverage", "netrate",
    ]
    ims_sheet_hits = sum(
        1 for kw in ims_lob_keywords if any(kw in s for s in sheets_lower)
    )
    if ims_sheet_hits >= 2:
        return "IMS"

    # IMS: header-level signals (ds#, test case no)
    ims_header_signals = ["ds#", "test case no", "netrate"]
    if any(sig in h for h in all_headers_lower for sig in ims_header_signals):
        return "IMS"

    # RRG Excel Rater: distinctive combination of rating sheets
    rrg_signals = ["gl_rating", "pl_rating", "ebl_rating", "abuse_rating", "auto_rating"]
    rrg_hits = sum(1 for kw in rrg_signals if any(kw in s for s in sheets_lower))
    if rrg_hits >= 3:
        return "RRG"

    # RRG alternate: sheet names with spaces
    rrg_spaced = ["gl rating", "pl rating", "ebl rating", "sched of vehicles"]
    rrg_spaced_hits = sum(1 for kw in rrg_spaced if any(kw in s for s in sheets_lower))
    if rrg_spaced_hits >= 2:
        return "RRG"

    # Normalised sheet names collapse the newer numbered/underscore templates
    # ("01_Policy_Info", "03_IM_Equipment", "09_APD_LossPayees") onto the same
    # spaced tokens the older templates used, so one set of checks matches both.
    sheets_norm = [_normalize_sheet_name(s) for s in headers_by_sheet.keys()]

    # MPA: flat monoline-personal-auto header used by the existing frontend LOB.
    # Require the linked vehicle triplet plus a policy state field so unrelated
    # single-sheet vehicle schedules do not get misrouted.  Customer flat files
    # commonly label it simply ``State`` rather than ``Ph1 State``.
    # Customer MPA templates use either a combined "Make Model" field or a
    # standalone "Model" field.  Both are linked to VIN and Model Year.
    mpa_model_headers = {"make model", "make/model", "model", "vehicle model"}
    if (
        any("vin" in header for header in all_headers_lower)
        and "model year" in all_headers_lower
        and any(header in mpa_model_headers for header in all_headers_lower)
        and any(h in {"ph1 state", "state"} for h in all_headers_lower)
    ):
        return "MPA"

    # SPG Wind/Hail rater: a Locations schedule keyed off a binding state derived
    # from Location 1. Checked first — its WH-tokened sheets are distinctive.
    wh_token = any("wh location" in s or s.startswith("wh ") for s in sheets_norm)
    wh_header = any("auto from location" in h for h in all_headers_lower)
    if wh_token or wh_header:
        return "WH"

    # SPG commercial-auto raters (Cargo / APD): a commodities schedule plus
    # power-unit/trailer schedules, or the explicit Cargo/APD sheet tokens used by
    # the numbered templates ("03_APD_Drivers", "05_Cargo_Commodities").
    has_commodities = any("commodit" in s for s in sheets_lower + sheets_norm)
    has_trailers = any("trailer" in s for s in sheets_lower + sheets_norm)
    has_power_units = any(
        "power unit" in s or "sched of power" in s for s in sheets_lower + sheets_norm
    )
    cargo_token = any("cargo" in s for s in sheets_norm) or any(
        "motor truck cargo" in h for h in all_headers_lower
    )
    apd_token = any(
        "apd" in s or "auto physical damage" in s for s in sheets_norm
    )
    if apd_token:
        return "APD"
    if cargo_token:
        return "CARGO"
    if has_commodities and has_trailers:
        return "APD"
    if has_commodities and has_power_units:
        return "CARGO"

    # SPG CPGL (Commercial Package — Property + GL): a distinctive combination of
    # CP + GL numbered sheets ("02_CP_Locations", "03_CP_Buildings",
    # "04_GL_ClassCodes", "09_CP_OccupancyQ" …). Two or more of these tokens is a
    # confident CPGL signature. Checked before IM / GENERIC.
    cpgl_tokens = [
        "cp locations", "cp buildings", "gl classcodes", "gl vacantq",
        "cp occupancyq", "cp optcoverages", "cp losspayees",
    ]
    cpgl_hits = sum(1 for kw in cpgl_tokens if any(kw in s for s in sheets_norm))
    if cpgl_hits >= 2:
        return "CPGL"

    # IM (SPG Inland Marine rater): an Equipment + Misc Articles + Loss Payees
    # signature, the numbered "IM Equipment" / "IM MiscArticles" tokens, or the
    # legacy Scheduled Equipment Coverage header. Checked before GENERIC.
    has_equipment = any(
        "equipment schedule" in s or "im equipment" in s for s in sheets_lower + sheets_norm
    )
    has_misc_articles = any(
        "misc articles" in s or "miscellaneous articles" in s or "im miscarticles" in s
        for s in sheets_lower + sheets_norm
    )
    has_sched_equip_header = any("scheduled equipment coverage" in h for h in all_headers_lower)
    if (has_equipment and has_misc_articles) or has_sched_equip_header:
        return "IM"

    # SPG Personal Lines raters. Distinguished by their LOB-prefixed sheets:
    #   DW → "DF Policy" / "DF Locations";  HO → "HO Dwelling" / "HO Policy".
    # DW is checked first so a combined HO+DW workbook routes to the DW handler.
    if any("df policy" in s or "df location" in s for s in sheets_norm):
        return "DW"
    if any("ho dwelling" in s or "ho policy" in s for s in sheets_norm):
        return "HO"

    return "GENERIC"



# ---------------------------------------------------------------------------
# Main generation function
# ---------------------------------------------------------------------------

def generate_test_data(
    headers: list[str],
    row_count: int,
    special_instruction: str,
    sheet_name: str = "",
    previous_sheets_data: dict[str, Any] | None = None,
    row_count_override: int | None = None,
    additional_rules: str = "",
) -> list[dict[str, Any]]:
    """Generate test data using OpenAI for US insurance domain."""

    client = configure_openai()
    provider = os.getenv("MODEL_PROVIDER", "openai").lower()
    model_name = os.getenv("GEMINI_MODEL" if provider == "gemini" else "OPENAI_MODEL", os.getenv("OPENAI_MODEL", "gpt-4o"))

    effective_row_count = row_count_override if row_count_override is not None else row_count

    # Handle zero-row sheets (e.g., infraction with no infractions)
    if effective_row_count == 0:
        return []

    # Build context from previously generated sheets.
    # To keep the prompt size manageable (and leave room for the LLM to produce
    # all required output rows), we cap each previous sheet at MAX_PREV_ROWS rows.
    # This prevents context overflow that causes the LLM to truncate its output.
    MAX_PREV_ROWS = 6  # enough to show patterns without blowing up the prompt

    previous_context = ""
    if previous_sheets_data:
        previous_context = """
CRITICAL - CROSS-SHEET DATA CONSISTENCY:
The following sheets have already been generated (sample shown). You MUST reuse the SAME values for matching/similar fields across sheets.
Row-level correspondence is based on Test Case No matching, NOT row position.
For Driver/Vehicle/Assignment sheets, expand rows according to the EXACT ROW MAPPING in the rules section.

Fields that MUST stay consistent across sheets include (when the column exists):
- Test Case No (matching prefix determines the test case)
- Names (first driver Name = Insured Name from Policy)
- Addresses (Street, City, State, ZIP)
- Phone numbers, Email addresses
- Policy numbers, Account numbers
- Effective dates, Endorsement dates
- Transaction Type must match the Policy sheet for the same Test Case No prefix
- Rating State and all state-dependent fields

Previously generated data (capped at first few rows per sheet for context):
"""
        for prev_sheet_name, prev_data in previous_sheets_data.items():
            sample = prev_data[:MAX_PREV_ROWS]
            previous_context += f"\n--- Sheet: '{prev_sheet_name}' (showing {len(sample)} of {len(prev_data)} rows) ---\n"
            previous_context += json.dumps(sample, indent=2)
            previous_context += "\n"

    user_instruction_block = (special_instruction or "").strip()
    if not user_instruction_block:
        user_instruction_block = "No additional instructions provided."
    date_policy_summary = _build_date_policy_summary(special_instruction)

    # Additional insurance rules
    insurance_rules_block = ""
    if additional_rules:
        insurance_rules_block = f"""
INSURANCE DOMAIN RULES (MUST FOLLOW):
{additional_rules}
"""

    def _build_prompt(batch_n: int, produced_so_far: int, avoid_sample: list[dict[str, Any]]) -> str:
        # When generating a large dataset in batches, tell the model where it is so
        # it produces fresh, non-duplicate rows and never restarts numbering. The
        # de-dup sample is a few already-produced rows the model must NOT repeat.
        continuation_block = ""
        if produced_so_far:
            continuation_block = f"""
BATCH CONTINUATION (IMPORTANT):
This is a continuation of a larger dataset. {produced_so_far} rows have ALREADY
been generated. Generate the NEXT {batch_n} rows ONLY — brand-new records that are
DIFFERENT from every prior row and from each other (fresh names, addresses, policy
numbers, VINs, phone numbers). Do NOT repeat earlier rows and do NOT restart at the
first record. A few already-generated rows are shown ONLY so you can avoid
duplicating them — do not reproduce them:
{json.dumps(avoid_sample, indent=2)}
"""
        return f"""You are a test data generator for US insurance applications.

You are generating data for sheet: "{sheet_name}"

Generate exactly {batch_n} rows of realistic test data for the following columns:
{json.dumps(headers)}
{continuation_block}
DUPLICATE COLUMN HANDLING:
Some columns may have a suffix like "(Col X)" — this means the original spreadsheet has multiple columns with the same name.
You MUST generate DIFFERENT values for each such column. For example, "Address (Col 3)" and "Address (Col 7)" are two separate columns that need different address values.
Use ALL column names exactly as provided (including suffixes) as JSON keys.

{previous_context}

{insurance_rules_block}

INSTRUCTION PRIORITY (highest to lowest):
1. INSURANCE DOMAIN RULES above (row mappings, sheet-specific rules).
2. USER SPECIAL INSTRUCTIONS (MUST be followed exactly when relevant):
    {user_instruction_block}
3. Cross-sheet consistency constraints from previously generated sheets.
4. Default important rules below (apply ONLY when they do not conflict with above).

DATE POLICY FOR EFFECTIVE/EXPIRATION:
{date_policy_summary}

IMPORTANT RULES:
1. Generate realistic US insurance test data
2. Use valid US formats:
   - Phone: 1111111111 (10 digits, no dashes or parentheses)
   - SSN: XXX-XX-XXXX (use fake but valid format)
   - ZIP: 5 digits or ZIP+4
   - State: 2-letter abbreviations
   - Dates: MMDDYYYY format (8 digits, NO slashes, NO dashes)
3. For policy numbers, use realistic formats used in United States.
4. For currency amounts, use realistic insurance values
5. Names should be diverse and realistic
6. Address fields are managed by the system — generate any placeholder values.
7. For vehicles, use exact data from the VIN table provided in the rules.
8. All the Dollar values should be numbers and not in string. But should have a dollar sign before them.
9. The effective date, endorsement date should match across all sheets for same test case.
10. CRITICAL: Generate EXACTLY {batch_n} rows. No more, no less.

Return a JSON object with a single key "data" whose value is an array of {batch_n} objects.
Each object must use the exact column names as keys.
No markdown, no explanation, just the JSON object.

Example format:
{{"data": [{{"column1": "value1", "column2": "value2"}}, ...]}}
"""

    def _run_batch(prompt: str) -> list[dict[str, Any]]:
        """One LLM call → normalized rows. Retries on rate limits only."""
        max_retries = 2
        for attempt in range(max_retries):
            try:
                response = client.chat.completions.create(
                    model=model_name,
                    temperature=1,
                    response_format={"type": "json_object"},
                    messages=[
                        {
                            "role": "system",
                            "content": (
                                "You are a precise JSON-only data generator for US insurance test datasets. "
                                "Always return a JSON object with a single key \"data\" containing an array of row objects. "
                                "If insurance domain rules specify exact row mappings with Test Case No values, follow them EXACTLY. "
                                "If user special instructions conflict with defaults, follow user special instructions."
                            ),
                        },
                        {"role": "user", "content": prompt},
                    ],
                )
                content = response.choices[0].message.content
                text: str = content if isinstance(content, str) else ""
                if not text.strip():
                    raise ValueError("OpenAI returned an empty response")
                data = _parse_json_array(text)
                return [
                    {header: row.get(header, "") for header in headers}
                    for row in data
                    if isinstance(row, dict)
                ]
            except Exception as e:
                error_msg = str(e)
                if "429" in error_msg or "quota" in error_msg.lower() or "rate" in error_msg.lower():
                    wait_time = 60 * (attempt + 1)
                    print(f"Rate limit hit for sheet '{sheet_name}'. Waiting {wait_time}s before retry {attempt + 1}/{max_retries}...")
                    time.sleep(wait_time)
                    if attempt == max_retries - 1:
                        raise
                else:
                    raise
        raise RuntimeError("OpenAI response was not received after retries")

    # Deterministic exact-count guarantee. Large single-shot requests truncate —
    # the LLM asked for 50 returns ~16 (defect: "generating 50, getting 16"). We
    # instead request the rows in small batches and loop until the FULL count is
    # collected, then trim/pad to exactly ``effective_row_count`` (any N:
    # 100/200/500 …). Row count is a deterministic field (CLAUDE.md §2) — the
    # engine produces the exact count rather than trusting the LLM to.
    collected: list[dict[str, Any]] = []
    empty_streak = 0
    # Generous ceiling so we never loop forever if the model keeps under-delivering.
    max_batches = ((effective_row_count + _GEN_BATCH_SIZE - 1) // _GEN_BATCH_SIZE) * 2 + 3
    for _ in range(max_batches):
        if len(collected) >= effective_row_count:
            break
        need = min(_GEN_BATCH_SIZE, effective_row_count - len(collected))
        prompt = _build_prompt(need, len(collected), collected[-3:])
        batch = _run_batch(prompt)
        if not batch:
            empty_streak += 1
            if empty_streak >= 2:
                break
            continue
        empty_streak = 0
        collected.extend(batch)

    if not collected:
        raise ValueError("Model output did not contain valid row objects")

    # Exact-count guarantee: trim any overflow; pad any shortfall by cloning
    # existing rows round-robin (rare — only if batching still under-delivered).
    # Downstream handlers re-stamp Test IDs sequentially, so padded rows still
    # become distinct records.
    if len(collected) > effective_row_count:
        collected = collected[:effective_row_count]
    else:
        i = 0
        while len(collected) < effective_row_count:
            collected.append(dict(collected[i % len(collected)]))
            i += 1

    return _enforce_effective_expiration_date_range(collected, special_instruction)
