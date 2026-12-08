import re

# Control chars the OOXML/openpyxl writer rejects (C0 controls except tab/LF/CR).
# An LLM value containing e.g. 0x0B otherwise crashes the entire xlsx download.
_ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

from fastapi import FastAPI, UploadFile, File, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from openpyxl import load_workbook, Workbook
from io import BytesIO
import secrets
import uuid
import os
from ipaddress import ip_address
from hmac import compare_digest
from pathlib import Path
from urllib.parse import urlsplit
from dotenv import load_dotenv

from app.llm_service import generate_test_data, detect_policy_type, detect_policy_type_from_headers
from app.policies import get_handler
from app.policies.mca import handler_from_rulebook
from app.policies.mca_local_data import LocalAutoDataError, apply_mca_local_data
from app.policies.configured_lob import ConfiguredLobHandler
from app.policies.auto_policy import is_auto_policy_type
from app.policies.auto_template import (
    extract_formula_templates, apply_formula_templates,
    extract_row_patterns, apply_row_patterns,
)
from app.rulebook import config as rb_config
from app.rulebook.configured import (
    RulebookError, active_rulebook, apply_links, apply_rulebook, available_rulebooks,
    keep_dropdowns, prompt_constraints, rulebook_for_filename, validate_template,
)
from app.rulebook.profiles import select_profile
from app.rulebook.scenario_overrides import (
    apply_overrides as _apply_scenario_overrides,
    override_prompt as _scenario_override_prompt,
    parse_overrides as _parse_scenario_overrides,
    verify_overrides as _verify_scenario_overrides,
)
from app.rulebook.scenario import parse_scenarios
from app.rulebook.variety import enforce_address_consistency, enforce_variety_fields
from app.rulebook.primitives import US_STATES_DC

# SPG rater family that shares the universal dropdown-variety contract
# (phone/fax format + address-state spread). RRG/IMS/PAP manage their own
# (restricted) states and are intentionally excluded.
_SPG_LOBS = frozenset({"IM", "DW", "HO", "CARGO", "APD", "WH", "CPGL"})
_PUBLIC_AUTO_LABELS = {"PAP": "Personal Auto Policy", "MPA": "Personal Auto Policy"}
from app.policies.spg_cpgl import CPGL_BINDING_STATES as _CPGL_STATES
from app.policies.ims import (
    canonical_sheet_name as _ims_canonical_sheet_name,
    extract_lob_flags as _ims_extract_lob_flags,
    filter_rows_by_lob as _ims_filter_rows_by_lob,
    enforce_lob_selection as _ims_enforce_lob_selection,
    enforce_state_selection as _ims_enforce_state_selection,
)
from app.policies.pap_quincy import (
    enforce_pap_state_selection as _pap_enforce_state_selection,
    enforce_pap_policy_field_rules as _pap_enforce_field_rules,
)
from app.policies.mpa import (
    enforce_personal_auto_vehicle_fields as _enforce_personal_auto_vehicle_fields,
)
from app.address_service import generate_verified_addresses as _generate_verified_addresses
from app.llm_service import configure_openai as _configure_openai

load_dotenv()

app = FastAPI()

# Configure CORS with environment-aware origins
_FIXED_ORIGINS = [
    "http://localhost:5173",
    "http://localhost:5174",
    "https://data-gen-ai-1.onrender.com",
]

frontend_url = os.getenv("FRONTEND_URL")
if frontend_url and frontend_url not in _FIXED_ORIGINS:
    _FIXED_ORIGINS.append(frontend_url)

# Allow any device on a local network (192.168.x.x, 10.x.x.x, 172.16-31.x.x)

app.add_middleware(
    CORSMiddleware,
    allow_origins=_FIXED_ORIGINS,
    # Allow localhost/127.0.0.1 on ANY port (Vite picks 5173/5174/5175/… based on
    # what's free) plus any device on a local network.
    allow_origin_regex=r"http://(localhost|127\.0\.0\.1|192\.168\.\d+\.\d+|10\.\d+\.\d+\.\d+|172\.(1[6-9]|2\d|3[01])\.\d+\.\d+):\d+",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Store uploaded file data temporarily
sessions = {}


def _local_private_export_request(request: Request) -> bool:
    """Require a local peer and a browser page served from this machine."""
    try:
        if not request.client or not ip_address(request.client.host).is_loopback:
            return False
        if request.url.hostname not in {"localhost", "127.0.0.1", "::1"}:
            return False
        page_url = request.headers.get("origin") or request.headers.get("referer")
        if not page_url:
            return False
        parsed = urlsplit(page_url)
        return parsed.scheme == "http" and parsed.hostname in {"localhost", "127.0.0.1", "::1"}
    except ValueError:
        return False


@app.get("/api/lobs")
def list_configured_lobs():
    try:
        return [{"name": book.label, "group": book.group, "detail_counts": book.detail_counts}
                for book in available_rulebooks()]
    except RulebookError as exc:
        raise HTTPException(status_code=503, detail="LOB setup needs correction") from exc


def _explicit_instruction_states(text: str) -> list[str]:
    """Return the last explicitly requested state list in free-form instructions.

    UI selections are the default, but an instruction such as ``states: CA`` or
    ``only TX, FL`` must override them for every LOB.
    """
    patterns = (
        r"\b(?:state|states)\b\s*(?:is|are|=|:|should\s+be|must\s+be|to\s+be)?\s*"
        r"([A-Z]{2}(?:\s*(?:,|/|and)\s*[A-Z]{2})*)",
        r"\b(?:only|for)\s+([A-Z]{2}(?:\s*(?:,|/|and)\s*[A-Z]{2})*)",
    )
    matches: list[str] = []
    for pattern in patterns:
        matches.extend(re.findall(pattern, text or "", flags=re.IGNORECASE))
    if not matches:
        return []
    requested = re.findall(r"\b[A-Z]{2}\b", matches[-1].upper())
    return [state for state in requested if state in US_STATES_DC]

# @app.get("/api/hello")
# def read_hello():
#     return {"message": "Test123"}

@app.post("/api/upload")
async def upload_file(file: UploadFile = File(...)):
    try:
        # Validate file type
        if not file.filename.endswith(('.xlsx', '.xls')):
            raise HTTPException(status_code=400, detail="Only Excel files (.xlsx, .xls) are allowed")

        # Read file content
        content = await file.read()

        # Load workbook from bytes
        workbook = load_workbook(BytesIO(content), read_only=True)

        # Canonicalize sheet names when the upload is an IMS workbook
        # (corrects known misspellings like "LIBIALITY" → "LIABILITY").
        policy_type_for_upload = detect_policy_type(file.filename)

        # Extract headers from first row of all sheets
        headers_by_sheet = {}       # original names (for display & Excel output)
        unique_headers_by_sheet = {} # deduplicated names (for LLM)
        hidden_sheets = []           # sheets the template hides stay hidden in the export
        for sheet in workbook.worksheets:
            original_headers = []
            for cell in sheet[1]:
                if cell.value:
                    original_headers.append(str(cell.value))
            if not original_headers:
                continue

            # Make duplicate headers unique by appending column position
            seen = {}
            unique_headers = []
            for idx, h in enumerate(original_headers):
                if original_headers.count(h) > 1:
                    # Track occurrence number
                    seen[h] = seen.get(h, 0) + 1
                    unique_headers.append(f"{h} (Col {idx + 1})")
                else:
                    unique_headers.append(h)

            sheet_title = sheet.title
            if policy_type_for_upload == "IMS":
                sheet_title = _ims_canonical_sheet_name(sheet_title)
            headers_by_sheet[sheet_title] = original_headers
            unique_headers_by_sheet[sheet_title] = unique_headers
            if sheet.sheet_state != "visible":
                hidden_sheets.append(sheet_title)

        if not headers_by_sheet:
            raise HTTPException(status_code=400, detail="No headers found in any sheet")

        matched_book = rulebook_for_filename(file.filename)

        # Detect from headers first. An explicit MCA filename must not be
        # mistaken for IMS just because both templates use "Test Case No".
        detected_policy_type = detect_policy_type_from_headers(headers_by_sheet)
        if policy_type_for_upload == "MCA" and detected_policy_type != "PAP":
            detected_policy_type = "MCA"
        elif detected_policy_type == "GENERIC":
            detected_policy_type = policy_type_for_upload
        if matched_book is not None:
            detected_policy_type = matched_book.lob

        book = matched_book or active_rulebook(detected_policy_type)
        if detected_policy_type == "MCA" and book is None:
            raise HTTPException(status_code=503, detail="MCA generation is not configured")
        if book is not None:
            validate_template(book, file.filename, headers_by_sheet)

        formula_templates_by_sheet = (
            extract_formula_templates(workbook)
            if is_auto_policy_type(detected_policy_type) or (book is not None and book.transaction_paths)
            else {}
        )
        auto_policy_profile = getattr(get_handler(detected_policy_type), "auto_policy_profile", None)
        row_patterns_by_sheet = (
            extract_row_patterns(workbook, unique_headers_by_sheet)
            if auto_policy_profile else {}
        )
        workbook.close()

        # Generate session ID
        session_id = str(uuid.uuid4())

        # Store session data
        sessions[session_id] = {
            "headers_by_sheet": headers_by_sheet,
            "unique_headers_by_sheet": unique_headers_by_sheet,
            "filename": file.filename,
            "policy_type": detected_policy_type,
            "formula_templates_by_sheet": formula_templates_by_sheet,
            "row_patterns_by_sheet": row_patterns_by_sheet,
            "hidden_sheets": hidden_sheets,
        }

        return {
            "session_id": session_id,
            "headers_by_sheet": headers_by_sheet,
            "sheet_names": list(headers_by_sheet.keys()),
            "sheet_count": len(headers_by_sheet),
            "lob_name": book.label if book is not None else _PUBLIC_AUTO_LABELS.get(detected_policy_type),
            "lob_group": book.group if book is not None else ("Monoline" if detected_policy_type in _PUBLIC_AUTO_LABELS else None),
            "detail_counts": book.detail_counts if book is not None else (detected_policy_type in _PUBLIC_AUTO_LABELS),
            "filename": file.filename
        }

    except HTTPException:
        raise
    except RulebookError as e:
        raise HTTPException(status_code=422, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error processing file: {str(e)}")

@app.post("/api/generate")
async def generate_data(request: dict):
    """Generate test data using LLM for all sheets"""
    session_id = request.get("session_id")
    row_count = request.get("row_count", 10)
    special_instructions = request.get("special_inst", "")
    lob_selection: list[str] = request.get("lob_selection", [])   # e.g. ["Crime", "General Liability"]
    state_selection: list[str] = request.get("state_selection", [])  # e.g. ["CA", "TX"]
    driver_count: int | None = request.get("driver_count")   # PAP: user-selected driver count
    vehicle_count: int | None = request.get("vehicle_count")  # PAP: user-selected vehicle count
    # Optional per-scenario pinned values (configured LOBs only), e.g. from the
    # Quin-scnerio skill: [{"scenario": 1, "field": "vehicle.type", "value": "Truck",
    # "transactions": ["Issue From Quote"], "details": [2]}]. Validated against the rulebook.
    raw_scenario_overrides = request.get("scenario_overrides") or []

    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    if not isinstance(lob_selection, list) or not all(isinstance(lob, str) for lob in lob_selection):
        raise HTTPException(status_code=422, detail="lob_selection must be a list of LOB names")

    unique_headers_by_sheet = sessions[session_id]["unique_headers_by_sheet"]
    original_headers_by_sheet = sessions[session_id]["headers_by_sheet"]
    filename = sessions[session_id].get("filename", "")

    # Use header-based detection stored at upload time.
    # If not stored (session created before code update) re-detect from headers.
    policy_type = sessions[session_id].get("policy_type")
    if not policy_type:
        policy_type = detect_policy_type_from_headers(unique_headers_by_sheet)
        filename_policy_type = detect_policy_type(filename)
        if filename_policy_type == "MCA" and policy_type != "PAP":
            policy_type = "MCA"
        elif policy_type == "GENERIC":
            policy_type = filename_policy_type
        # Cache it so subsequent generate calls for same session are fast
        sessions[session_id]["policy_type"] = policy_type
    handler = get_handler(policy_type)
    try:
        book = active_rulebook(policy_type)
    except RulebookError as exc:
        raise HTTPException(status_code=503, detail="LOB setup needs correction") from exc
    if book is not None and lob_selection and (
        len(lob_selection) != 1 or lob_selection[0].strip().casefold() != book.label.casefold()
    ):
        raise HTTPException(status_code=422, detail="Selected LOB does not match the uploaded template")
    if policy_type == "MCA":
        try:
            if book is not None:
                handler = handler_from_rulebook(book)
        except RulebookError as exc:
            raise HTTPException(status_code=503, detail="LOB setup needs correction") from exc
        if book is None:
            raise HTTPException(status_code=503, detail="MCA generation is not configured")
        if type(row_count) is not int or not 1 <= row_count <= 500:
            raise HTTPException(status_code=422, detail="row_count must be an integer from 1 to 500")
        for label, count in (("driver_count", driver_count), ("vehicle_count", vehicle_count)):
            if count is not None and (type(count) is not int or count < 1):
                raise HTTPException(status_code=422, detail=f"{label} must be a positive integer")
    elif book is not None and book.transaction_paths:
        if type(row_count) is not int or not 1 <= row_count <= 500:
            raise HTTPException(status_code=422, detail="row_count must be an integer from 1 to 500")
        for label, count in (("driver_count", driver_count), ("vehicle_count", vehicle_count)):
            if count is not None and (type(count) is not int or count < 1):
                raise HTTPException(status_code=422, detail=f"{label} must be a positive integer")
        handler = ConfiguredLobHandler(book, driver_count or 1, vehicle_count or 1)
    if book is not None:
        try:
            validate_template(book, filename, original_headers_by_sheet)
        except RulebookError as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc
    scenario_overrides: tuple = ()
    scenario_override_warnings: list[str] = []
    if raw_scenario_overrides:
        if book is None or not isinstance(raw_scenario_overrides, list):
            raise HTTPException(status_code=422, detail="scenario_overrides need a configured LOB rulebook and must be a list")
        try:
            scenario_overrides, scenario_override_warnings = _parse_scenario_overrides(
                book, raw_scenario_overrides, scenario_count=row_count)
        except RulebookError as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc
    auto_policy_profile = getattr(handler, "auto_policy_profile", None)
    personal_auto_selected = policy_type != "MCA" and any(
        str(lob).strip().lower() in {"personal auto policy", "pap"}
        for lob in lob_selection
    )
    print(f"Detected policy_type={policy_type} for filename='{filename}'")

    # -------------------------------------------------------------------------
    # Build augmented_special: user instructions + UI-level LOB/state hints.
    # LOB selection is injected at the TOP so it sits inside USER SPECIAL
    # INSTRUCTIONS in the LLM prompt.  Special instructions from the text box
    # always take precedence because they are written AFTER the LOB hint.
    # -------------------------------------------------------------------------
    augmented_special = special_instructions or ""

    # LOB selection hint — injected BEFORE user text so user text can still override.
    # Format: individual "LOBName = Yes/No" lines so parse_special_instructions
    # regex (lob_name\s*=\s*yes) can correctly populate pi.active_lobs.
    if lob_selection and policy_type == "IMS":
        all_ims_lobs = [
            "General Liability", "Property", "Crime",
            "Inland Marine", "Commercial Auto", "Optional Coverage",
        ]
        selected_lower = {s.lower().strip() for s in lob_selection}
        lob_lines = []
        for lob in all_ims_lobs:
            val = "Yes" if lob.lower() in selected_lower else "No"
            lob_lines.append(f"{lob} = {val}")
        lob_hint = "SELECTED LOBs (Policy sheet): " + ", ".join(lob_lines) + "."
        augmented_special = f"{lob_hint}\n{augmented_special}".strip()

    # The UI state selector is the default for every LOB. A state explicitly
    # named in Special Instructions wins, so users can deliberately override a
    # selected default for one generation run.
    frontend_states = [
        str(state).strip().upper()
        for state in state_selection
        if str(state).strip().upper() in US_STATES_DC
    ]
    instruction_states = _explicit_instruction_states(special_instructions)
    effective_states = instruction_states or frontend_states
    if effective_states:
        # Canonicalize the final choice into a form every existing handler parses.
        state_hint = f"states: {', '.join(effective_states)}."
        augmented_special = f"{augmented_special}\n{state_hint}".strip() if augmented_special else state_hint

    # PAP: inject user-selected driver/vehicle combination hint.
    # This tells the LLM exactly which combo to use in Test Case Details.
    # Goes at the TOP so it takes highest precedence over any default behavior.
    if driver_count and vehicle_count and policy_type == "PAP":
        combo_hint = (
            f"DRIVER/VEHICLE COMBINATION: Use exactly {driver_count} Driver & {vehicle_count} Vehicle "
            f"for ALL test cases. Test Case Details must be \"{driver_count} Driver & {vehicle_count} Vehicle\"."
        )
        augmented_special = f"{combo_hint}\n{augmented_special}".strip() if augmented_special else combo_hint
    if policy_type == "MCA":
        count_hints = []
        if driver_count is not None:
            count_hints.append(f"MCA DRIVER COUNT: {driver_count}.")
        if vehicle_count is not None:
            count_hints.append(f"MCA VEHICLE COUNT: {vehicle_count}.")
        if count_hints:
            augmented_special = "\n".join(count_hints + [augmented_special]).strip()
    if scenario_overrides:
        # Dual-emit: the model sees the pinned values; enforcement happens below.
        augmented_special = "\n".join(
            part for part in (augmented_special, _scenario_override_prompt(book, scenario_overrides)) if part)

    # Rulebook engine: select the profile (via existing detection) and parse any
    # scenarios from the special instructions. The handlers self-parse the same
    # text at their count/validate seams; here we only surface the profile and
    # any cap adjustments (R11) back to the caller. The whole path is gated by
    # the RULEBOOK_ENABLED fallback flag.
    scenario_adjustments: list[str] = []
    scenario_insured_count = 0
    if rb_config.RULEBOOK_ENABLED:
        _scenarios = parse_scenarios(augmented_special)
        scenario_adjustments = list(_scenarios.adjustments)
        scenario_insured_count = len(_scenarios.specs)
        if _scenarios.specs:
            print(
                f"[rulebook] profile={select_profile(policy_type).policy_type} "
                f"scenario_insureds={scenario_insured_count} "
                f"adjustments={scenario_adjustments}"
            )

    try:
        # PAP: pre-generate Census-verified addresses before any sheet LLM call.
        # The post-processor will overwrite all address fields from this map —
        # the main LLM calls play no role in address generation.
        _pap_verified_addresses: dict[str, dict] = {}
        if policy_type == "PAP" and effective_states:
            try:
                _provider = os.getenv("MODEL_PROVIDER", "openai").lower()
                _model = os.getenv(
                    "GEMINI_MODEL" if _provider == "gemini" else "OPENAI_MODEL",
                    "gpt-4o",
                )
                _pap_verified_addresses = _generate_verified_addresses(
                    effective_states,
                    n_groups=row_count,
                    client=_configure_openai(),
                    model=_model,
                )
            except Exception as _addr_exc:
                print(f"[PAP] Address pre-generation failed (will fall back to LLM values): {_addr_exc}")

        # Generate data for ALL sheets sequentially, passing previous data for consistency
        generated_data_by_sheet = {}
        previous_sheets_data = {}

        # Track policy, driver, and vehicle data for cross-sheet row expansion
        policy_data = None
        driver_data = None
        vehicle_data = None

        # IMS-only: LOB flags extracted from the Policy sheet so we can filter
        # sub-sheet rows where the LOB is toggled off.
        lob_flags: dict[int, dict[str, bool]] = {}

        # Process sheets in dependency order regardless of workbook sheet order:
        #   policy → driver/vehicle/infraction → summary/policy_info/questions → assignment
        # Summary, Policy Info, and Questions sheets all need policy_data, so they
        # must come after Policy. Assignment needs driver+vehicle, so it stays last.
        _SHEET_ORDER = {
            "policy": 0, "driver": 1, "vehicle": 2, "infraction": 3,
            "summary": 4, "policy_info": 5, "questions_remarks": 6, "assignment": 7,
        }
        sheet_items = sorted(
            list(unique_headers_by_sheet.items()),
            key=lambda x: _SHEET_ORDER.get(handler.detect_sheet_type(x[0]), 3),
        )

        for sheet_name, unique_headers in sheet_items:
            original_headers = original_headers_by_sheet[sheet_name]

            # Handler decides row count and sheet-specific prompt augmentation
            sheet_type = handler.detect_sheet_type(sheet_name)
            effective_row_count, additional_rules = handler.build_sheet_context(
                sheet_name=sheet_name,
                policy_data=policy_data,
                driver_data=driver_data,
                original_row_count=row_count,
                special_instruction=augmented_special,
            )
            if book is not None:
                # Dual-emit: the same dropdown lists apply_rulebook snaps to.
                dropdowns = prompt_constraints(book, sheet_name)
                additional_rules = "\n".join(part for part in (additional_rules, dropdowns) if part)

            print(f"Generating {effective_row_count} rows for sheet '{sheet_name}' (type={sheet_type}) with headers: {unique_headers}")

            # Deterministic pre-generation path (e.g. PAP assignment sheet).
            pre_generated = handler.pre_generate(
                sheet_name=sheet_name,
                unique_headers=unique_headers,
                policy_data=policy_data,
                driver_data=driver_data,
                vehicle_data=vehicle_data,
                previous_sheets_data=previous_sheets_data if previous_sheets_data else None,
            )

            if pre_generated is not None:
                print(f"Using deterministic pre-generation for sheet '{sheet_name}'")
                data = pre_generated
            elif effective_row_count == 0:
                # Zero-row sheets (e.g. infraction with no drivers flagged)
                data = []
            else:
                data = generate_test_data(
                    headers=unique_headers,
                    row_count=row_count,
                    special_instruction=augmented_special,
                    sheet_name=sheet_name,
                    previous_sheets_data=previous_sheets_data if previous_sheets_data else None,
                    row_count_override=effective_row_count,
                    additional_rules=additional_rules,
                )

            # Run handler-specific post-processing (IMS sheet enforcers +
            # cross-sheet consistency; generic/PAP are no-ops here).
            data = handler.post_process(
                rows=data,
                sheet_name=sheet_name,
                special_instruction=augmented_special,
                previous_sheets_data=previous_sheets_data if previous_sheets_data else None,
            )

            # Scenario overrides land before downstream sheets read this one
            # (e.g. a Policy coverage flag decides whether its coverage tab is
            # cleared). The idempotent post-process runs once more so code
            # hooks (policy-date alignment, coverage clearing) see the pins.
            if scenario_overrides and data:
                pinned_view = {**previous_sheets_data, sheet_name: data}
                pinned_cells = _apply_scenario_overrides(book, pinned_view, scenario_overrides)
                if any(sheet == sheet_name for sheet, _, _ in pinned_cells):
                    data = handler.post_process(
                        rows=pinned_view[sheet_name],
                        sheet_name=sheet_name,
                        special_instruction=augmented_special,
                        previous_sheets_data=previous_sheets_data if previous_sheets_data else None,
                    )

            # UI-selected Personal Auto is independent of filename/header routing.
            # Apply the linked vehicle identity rule to any uploaded workbook that
            # exposes a VIN column. MPA already applies the same rule in its handler.
            if personal_auto_selected and policy_type != "MPA" and data:
                data = _enforce_personal_auto_vehicle_fields(data, augmented_special)

            # SPG family (IM/DW/HO/Cargo/APD): universal dropdown-variety pass —
            # snap phone/fax to U.S. format and fan address-state columns across
            # the full US-state pool (never collapsing onto the binding state).
            # Runs AFTER the handler so dependency-blanked cells stay blank;
            # honours a UI state filter when present. Deterministic summary sheets
            # are skipped (their state mirrors the binding state by design).
            if (
                rb_config.RULEBOOK_ENABLED
                and policy_type in _SPG_LOBS
                and sheet_type != "scenario_details"
                and data
            ):
                # CPGL restricts every risk/address state to the eligible footprint
                # (VA/MD/DC/PA/NC/WV/DE) — locations outside it are ineligible — so
                # when the UI supplies no state filter, the footprint IS the pool.
                _variety_states = effective_states
                if policy_type == "CPGL" and not effective_states:
                    _variety_states = list(_CPGL_STATES)
                data = enforce_variety_fields(data, state_selection=_variety_states)

            # IMS: once the Policy sheet is done, extract LOB flags so later
            # sub-sheets can be filtered (Defect #216: LOB=No → drop row).
            if policy_type == "IMS" and sheet_type == "policy":
                # Enforce UI LOB selection before extracting flags (special instructions win)
                if lob_selection:
                    data = _ims_enforce_lob_selection(data, lob_selection, special_instructions)
                    print(f"LOB selection enforced on '{sheet_name}': {lob_selection}")
                lob_flags = _ims_extract_lob_flags(data)
                print(f"Extracted LOB flags from '{sheet_name}': {len(lob_flags)} rows")

            # IMS: filter sub-sheet rows against the LOB toggles.
            if policy_type == "IMS" and lob_flags:
                original_count = len(data)
                data = _ims_filter_rows_by_lob(data, sheet_name, lob_flags)
                if len(data) < original_count:
                    print(
                        f"LOB filtering: removed {original_count - len(data)} "
                        f"rows from '{sheet_name}' (LOB=No)"
                    )

            # IMS: deterministically enforce state selection across all sheets.
            # This is a hard post-processing step — LLM prompt alone is unreliable.
            if policy_type == "IMS" and effective_states and data:
                data = _ims_enforce_state_selection(data, sheet_name, effective_states)
                print(f"State selection enforced on '{sheet_name}': {effective_states}")

            # PAP: deterministically enforce state selection + verified addresses.
            if policy_type == "PAP" and effective_states and data:
                data = _pap_enforce_state_selection(
                    data, sheet_name, effective_states,
                    policy_rows=policy_data,
                    pre_generated_addresses=_pap_verified_addresses,
                )
                print(f"PAP state selection enforced on '{sheet_name}': {state_selection}")

            # PAP: enforce field-level rules (UMPD blank for ME, endorsement >= effective).
            if policy_type == "PAP" and sheet_type == "policy" and data:
                data = _pap_enforce_field_rules(data)
                print(f"PAP field rules enforced on '{sheet_name}'")

            # Universal City/State/ZIP correspondence. The frontend state filter
            # is also a deterministic fallback for a completely blank address
            # block, so an LLM or PAP address-service failure cannot leave a
            # selected state without its matching City/ZIP. MPA and UI-selected
            # Personal Auto already have a separate verified-address pipeline.
            if (
                rb_config.RULEBOOK_ENABLED
                and policy_type != "MPA"
                and not personal_auto_selected
                and sheet_type != "scenario_details"
                and data
            ):
                data = enforce_address_consistency(
                    data,
                    state_selection=effective_states,
                )

            if auto_policy_profile:
                data = apply_row_patterns(
                    data, sheet_name,
                    sessions[session_id].get("row_patterns_by_sheet", {}),
                    row_count, len(auto_policy_profile.transaction_paths[0]),
                )

            generated_data_by_sheet[sheet_name] = {
                "original_headers": original_headers,
                "unique_headers": unique_headers,
                "data": data
            }

            # Add this sheet's data to context for subsequent sheets
            previous_sheets_data[sheet_name] = data

            # Track policy, driver, and vehicle data for downstream sheets
            if sheet_type == "policy":
                policy_data = data
            elif sheet_type == "driver":
                driver_data = data
            elif sheet_type == "vehicle":
                vehicle_data = data

            print(f"Generated {len(data)} rows for sheet '{sheet_name}' successfully")

        # Restore original workbook sheet order for the Excel output
        generated_data_by_sheet = {
            name: generated_data_by_sheet[name]
            for name in unique_headers_by_sheet
            if name in generated_data_by_sheet
        }

        if book is not None:
            # Fresh per generation so randomized dropdowns differ run to run;
            # stored on the session so an output can be reproduced.
            dropdown_seed = secrets.randbelow(1_000_000)
            rule_conflicts: list[dict] = []
            generated_data_by_sheet = apply_rulebook(
                book, generated_data_by_sheet,
                driver_count=driver_count or 1, vehicle_count=vehicle_count or 1,
                seed=dropdown_seed, overrides=scenario_overrides,
                conflicts=rule_conflicts if scenario_overrides else None,
            )
            sessions[session_id]["rulebook_version"] = book.version
            sessions[session_id]["dropdown_seed"] = dropdown_seed
            sessions[session_id]["rulebook_digest"] = book.digest

        scenario_override_report = (
            _verify_scenario_overrides(book, generated_data_by_sheet, scenario_overrides)
            if scenario_overrides else []
        )
        scenario_rule_conflicts = rule_conflicts if book is not None and scenario_overrides else []
        sessions[session_id]["scenario_override_report"] = scenario_override_report

        # Store generated data in session
        sessions[session_id]["generated_data_by_sheet"] = generated_data_by_sheet

        return {
            "session_id": session_id,
            "sheets_generated": list(generated_data_by_sheet.keys()),
            "row_count_per_sheet": row_count,
            "scenario_insured_count": scenario_insured_count,
            "scenario_adjustments": scenario_adjustments,
            "scenario_overrides": {
                "warnings": scenario_override_warnings,
                "results": scenario_override_report,
                "rule_conflicts": scenario_rule_conflicts,
            },
            "status": "complete"
        }
    except RulebookError as e:
        raise HTTPException(status_code=422, detail=str(e)) from e
    except Exception as e:
        import traceback
        print(f"Error generating data: {traceback.format_exc()}")
        raise HTTPException(status_code=500, detail=f"Error generating data: {str(e)}")


@app.get("/api/download/{session_id}")
async def download_excel(session_id: str, request: Request):
    """Download generated data as Excel file with all sheets"""
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")

    session = sessions[session_id]

    if "generated_data_by_sheet" not in session:
        raise HTTPException(status_code=400, detail="No generated data found")

    generated_data_by_sheet = session["generated_data_by_sheet"]
    # A caller that merged private records itself (the scenario runner) marks
    # them so they are still written as literal text without template formulas.
    sourced_fields: dict[str, frozenset[str]] = dict(session.get("sourced_fields") or {})
    local_root = os.getenv("LOCAL_AUTO_DATA_DIR", "").strip()
    if session.get("policy_type") == "MCA" and local_root:
        if not _local_private_export_request(request):
            raise HTTPException(status_code=403, detail="Private MCA export requires a local browser connection")
        export_token = os.getenv("LOCAL_AUTO_DATA_TOKEN", "")
        if len(export_token) < 32:
            raise HTTPException(status_code=503, detail="Private MCA export key is not configured")
        supplied_token = request.headers.get("X-Local-Data-Token", "")
        if not compare_digest(supplied_token, export_token):
            raise HTTPException(status_code=401, detail="Private MCA export key required")
        try:
            # The generation's dropdown seed starts the vehicle records, so each new
            # generation exports different VINs and a repeat download the same ones.
            merged, sourced_fields = apply_mca_local_data(
                generated_data_by_sheet, Path(local_root),
                vehicle_start=int(session.get("dropdown_seed") or 0),
            )
        except LocalAutoDataError as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc
        book = active_rulebook("MCA")
        # Re-join sheets after the merge so copied values (License # / FEIN,
        # vehicle owner) match the private driver records actually exported.
        generated_data_by_sheet = (
            apply_links(book, keep_dropdowns(book, merged, generated_data_by_sheet)) if book else merged
        )

    # Create Excel workbook
    workbook = Workbook()
    # Remove default sheet
    workbook.remove(workbook.active)

    # Create a sheet for each generated dataset
    for sheet_name, sheet_data in generated_data_by_sheet.items():
        sheet = workbook.create_sheet(title=sheet_name[:31])  # Excel limits sheet names to 31 chars
        original_headers = sheet_data["original_headers"]
        unique_headers = sheet_data["unique_headers"]
        data = sheet_data["data"]

        # Write original headers in row 1
        for col, header in enumerate(original_headers, 1):
            sheet.cell(row=1, column=col, value=header)

        # Write data rows using unique header keys to look up values
        for row_idx, row_data in enumerate(data, 2):
            for col_idx, unique_header in enumerate(unique_headers, 1):
                value = row_data.get(unique_header, "")
                # Strip control characters openpyxl rejects (e.g. an LLM-emitted
                # 0x0B inside a value crashed the whole download). Sanitising at
                # the write boundary keeps ANY model output safe to serialise.
                if isinstance(value, str):
                    value = _ILLEGAL_XLSX_CHARS.sub("", value)
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                if sourced_fields and isinstance(value, str):
                    # Private exports contain no executable formulas.
                    cell.data_type = "s"

        # Auto-adjust column widths
        for column in sheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            sheet.column_dimensions[column_letter].width = min(max_length + 2, 50)

    # Keep the template's hidden sheets hidden (e.g. MCA Hired Vehicle beside Hired
    # Vehicle Coverage), but never hide every sheet: Excel needs one visible.
    hidden = {name[:31] for name in session.get("hidden_sheets", ())}
    if any(sheet.title not in hidden for sheet in workbook.worksheets):
        for sheet in workbook.worksheets:
            if sheet.title in hidden:
                sheet.sheet_state = "hidden"

    if not sourced_fields:
        apply_formula_templates(workbook, session.get("formula_templates_by_sheet", {}))

    # Save to BytesIO
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    filename = f"test_data_{session_id[:8]}.xlsx"

    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}", "Cache-Control": "no-store"}
    )
