"""End-to-end CPGL generation driver against the real backend pipeline.

Uploads the CPGL blank template, generates N test cases through the live
FastAPI app (real LLM for open fields + deterministic rulebook enforcement),
downloads the assembled workbook, and reports per-sheet row counts + uniqueness.
"""
import io
import sys
from collections import Counter

import openpyxl
from fastapi.testclient import TestClient

sys.path.insert(0, ".")
from app.main import app  # noqa: E402

N = int(sys.argv[1]) if len(sys.argv) > 1 else 100
OUT = sys.argv[2] if len(sys.argv) > 2 else "cpgl_output.xlsx"
BLANK = "Rater Files/Blank Templates/SPG_CPGL_Sample_Headers.xlsx"

client = TestClient(app)

with open(BLANK, "rb") as f:
    up = client.post(
        "/api/upload",
        files={"file": ("SPG_CPGL_Sample_Headers.xlsx", f,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
up.raise_for_status()
session_id = up.json()["session_id"]
print(f"[upload] session={session_id} policy_type={up.json().get('policy_type')}")

gen = client.post("/api/generate", json={"session_id": session_id, "row_count": N})
if gen.status_code != 200:
    print("[generate] FAILED", gen.status_code, gen.text[:2000])
    sys.exit(1)
gj = gen.json()
print(f"[generate] status={gj['status']} sheets={gj['sheets_generated']}")

dl = client.get(f"/api/download/{session_id}")
dl.raise_for_status()
with open(OUT, "wb") as f:
    f.write(dl.content)
print(f"[download] wrote {OUT} ({len(dl.content)} bytes)")

# ---- Verify ----------------------------------------------------------------
wb = openpyxl.load_workbook(io.BytesIO(dl.content))
print("\n=== PER-SHEET SUMMARY ===")
policy_ids = []
for ws in wb.worksheets:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print(f"{ws.title}: EMPTY")
        continue
    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    data = rows[1:]
    tid_idx = next((i for i, h in enumerate(header) if h.lower() == "test id"), None)
    tids = [str(r[tid_idx]).strip() for r in data if tid_idx is not None and r[tid_idx] not in (None, "")]
    if ws.title == "01_Policy_Info":
        policy_ids = tids
    uniq_tids = len(set(tids))
    print(f"{ws.title}: {len(data)} rows | {uniq_tids} distinct Test IDs")

# Policy-level uniqueness checks
print("\n=== UNIQUENESS (01_Policy_Info) ===")
ws = wb["01_Policy_Info"]
rows = list(ws.iter_rows(values_only=True))
header = [str(c).strip() if c is not None else "" for c in rows[0]]
data = rows[1:]
print(f"Test cases: {len(data)} (requested {N})")
dup_tid = [t for t, c in Counter(policy_ids).items() if c > 1]
print(f"Duplicate Test IDs: {dup_tid or 'NONE'}")

def col(name):
    i = next((j for j, h in enumerate(header) if h.lower() == name.lower()), None)
    return [str(r[i]).strip() if i is not None and r[i] is not None else "" for r in data] if i is not None else []

for c in ["Business / Insured Name", "Policy Number", "Federal Tax ID / EIN",
          "Email Address", "Type of Entity", "Binding State"]:
    vals = col(c)
    if not vals:
        continue
    nonblank = [v for v in vals if v]
    print(f"  {c}: {len(set(nonblank))} distinct / {len(nonblank)} non-blank")

# Full-row duplicate check across the policy sheet
sigs = [tuple(str(c) for c in r) for r in data]
full_dupe = len(sigs) - len(set(sigs))
print(f"  Identical full Policy rows: {full_dupe}")
print("\nDONE")
