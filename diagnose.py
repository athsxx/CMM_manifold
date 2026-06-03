"""
Diagnostic: find exactly why measurements are not being mapped.
"""
import os, re, shutil, zipfile, openpyxl
from cmm_processor import compile_cmm_files, parse_cmm_file
from database import get_all_serials, get_measurements_by_serial

DIR = "/Users/a91788/Desktop/CMM_manifold "

CMM_FILES = [
    os.path.join(DIR, "CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH_508.xlsx"),
    os.path.join(DIR, "CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH508.xlsx"),
]
TEMPLATE  = os.path.join(DIR, "0020-0 (GH-508) (Final-Rev-7) FAIR.xlsx")
DB        = os.path.join(DIR, "diag_cmm.db")

# ── 1. Compile ────────────────────────────────────────────────────────────────
print("=" * 60)
print("STEP 1 – Compile CMM files")
summary = compile_cmm_files(CMM_FILES, db_path=DB)
for s in summary:
    print(f"  {s['file']}  serial={s['serial']}  records={s['count']}")

serials = get_all_serials(db_path=DB)
print(f"Serials in DB: {serials}")

# ── 2. Check the template ─────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("STEP 2 – Inspect FAIR template (rows 11-40, key columns)")
wb = openpyxl.load_workbook(TEMPLATE, data_only=True)
sheet = wb.active
print(f"  Sheet name : {sheet.title}")
print(f"  Max row    : {sheet.max_row}")
print(f"  Max col    : {sheet.max_column}")
print()

# Check merged cells
merged = list(sheet.merged_cells.ranges)
print(f"  Merged ranges (first 10): {[str(m) for m in merged[:10]]}")
print()

for r in range(11, 45):
    c_a  = sheet.cell(r, 1)
    c_e  = sheet.cell(r, 5)
    c_j  = sheet.cell(r, 10)
    a_type = type(c_a).__name__
    e_type = type(c_e).__name__
    j_type = type(c_j).__name__
    print(f"  Row {r:3d} | A={str(c_a.value)[:12]:<13}({a_type[:5]}) | "
          f"E={str(c_e.value)[:12]:<13}({e_type[:5]}) | "
          f"J={str(c_j.value)[:12]:<13}({j_type[:5]})")

# ── 3. Match CMM → FAIR ───────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("STEP 3 – Try to match CMM measurements to FAIR rows")
db_rows = get_measurements_by_serial("GH508", db_path=DB)
print(f"  Rows for GH508: {len(db_rows)}")

if not db_rows:
    # Try fallback
    for s in serials:
        if "508" in s:
            db_rows = get_measurements_by_serial(s, db_path=DB)
            print(f"  Fallback: using serial '{s}', rows={len(db_rows)}")
            break

# Build CMM map
cmm_map = {}
for r in db_rows:
    cmm_map.setdefault(r['sr_no'], []).append(r)

print(f"  Unique CMM SR NOs: {len(cmm_map)}")
print(f"  First 10: {sorted(cmm_map.keys())[:10]}")

# Check matching for FAIR SR 1,2,7
for target_sr in ["1", "2", "7", "15", "16"]:
    candidates = []
    for cmm_sr, mlist in cmm_map.items():
        clean = cmm_sr.strip("-")
        if clean == target_sr or clean.startswith(f"{target_sr}-"):
            candidates.extend(mlist)
    print(f"  FAIR SR {target_sr} → {len(candidates)} CMM candidates "
          f"(e.g. {[c['sr_no'] for c in candidates[:3]]})")

# ── 4. Check what INST.NO column looks like in the template ───────────────────
print("\n" + "=" * 60)
print("STEP 4 – INST.NO values in Col J (rows 13-35)")
for r in range(13, 36):
    cell_j = sheet.cell(r, 10)
    cell_a = sheet.cell(r, 1)
    print(f"  Row {r:3d} | SR={str(cell_a.value):<6} "
          f"| J type={type(cell_j).__name__:<12} | J val={repr(cell_j.value)}")

# ── 5. Check Output.xlsx if it exists ─────────────────────────────────────────
out_file = os.path.join(DIR, "Output .xlsx")
if os.path.exists(out_file):
    print("\n" + "=" * 60)
    print("STEP 5 – Inspect Output .xlsx")
    wb2 = openpyxl.load_workbook(out_file, data_only=True)
    print(f"  Sheets: {wb2.sheetnames}")
    s2 = wb2.active
    print(f"  Active sheet: {s2.title}")
    print(f"  Row 12 Col E: {s2.cell(12,5).value!r}")
    print(f"  Row 14 Col E: {s2.cell(14,5).value!r}")
    print(f"  Row 15 Col E: {s2.cell(15,5).value!r}")
    # List all sheets
    for sname in wb2.sheetnames:
        ws = wb2[sname]
        print(f"    Sheet '{sname}': {ws.max_row} rows")
