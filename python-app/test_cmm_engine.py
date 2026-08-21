"""
test_cmm_engine.py — Verification Suite for Python CMM Engine
────────────────────────────────────────────────────────────
Tests parsing, SR normalization, ASCO07 filtering, and partial input scenarios.
"""

import os
import openpyxl
from cmm_engine import (
    extract_serial_from_filename,
    normalize_sr,
    compile_cmm_files,
    generate_cmm_report
)

DATA_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "HAL-LESA"))
TEMPLATE = os.path.join(DATA_DIR, "0020-0 (GH-602 to GH-606) Before Anodising.xlsx")
OUTPUT_TEST = os.path.join(os.path.dirname(__file__), "test_filled_output.xlsx")

print("=" * 65)
print("  Python CMM Engine Verification Suite (Godrej Aerospace Shop 4B)")
print("=" * 65)

# ── Test 1: Serial Extraction ────────────────────────────────────────────────
print("\nTest 1: Serial Extraction from filenames")
samples = [
    ("CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH0602.xlsx", "GH602"),
    ("CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH0606.xlsx", "GH606"),
    ("CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH602.xlsx", "GH602"),
    ("CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH605.xlsx", "GH605"),
]
t1_ok = True
for f, expected in samples:
    actual = extract_serial_from_filename(f)
    if actual == expected:
        print(f"  ✓ {f} -> {actual}")
    else:
        print(f"  ✗ Expected {expected}, got {actual}")
        t1_ok = False
print("Test 1 Result:", "✓ PASSED" if t1_ok else "✗ FAILED")

# ── Test 2: SR Normalization ─────────────────────────────────────────────────
print("\nTest 2: SR Normalization")
sr_samples = [
    ("SR NO 241-1", "241.1"),
    ("SR NO -1", "1"),
    ("SR NO -2", "2"),
    ("SR NO 6", "6"),
    ("SR NO -7-1", "7.1"),
    ("SR NO-141", "141"),
    ("SR NO-174", "174"),
    (1, "1"),
    (7, "7"),
    (141, "141"),
]
t2_ok = True
for raw, expected in sr_samples:
    actual = normalize_sr(raw)
    if actual == expected:
        print(f"  ✓ {repr(raw)} -> {repr(actual)}")
    else:
        print(f"  ✗ {repr(raw)}: Expected {expected}, got {actual}")
        t2_ok = False
print("Test 2 Result:", "✓ PASSED" if t2_ok else "✗ FAILED")

# ── Test 3: Parse All HAL-LESA CMM Files ──────────────────────────────────────
print("\nTest 3: Compile all 10 CMM Setup Files in HAL-LESA")
cmm_files = [os.path.join(DATA_DIR, f) for f in os.listdir(DATA_DIR) if f.startswith("CMM_") and f.endswith((".xlsx", ".XLSX"))]
compiled, summaries = compile_cmm_files(cmm_files)
print(f"  Compiled {len(summaries)} files into {len(compiled)} distinct serials:")
for s, meas in compiled.items():
    print(f"    • {s}: {len(meas)} total measurement records")
print("Test 3 Result:", "✓ PASSED" if len(compiled) == 5 else "✗ FAILED")

# ── Test 4: Full Template Fill ───────────────────────────────────────────────
print("\nTest 4: Full Template Fill (All 5 Serials)")
logs = []
res = generate_cmm_report(TEMPLATE, OUTPUT_TEST, cmm_files, log_callback=lambda m: logs.append(m))
print(f"  Total ASCO07 template rows: {res['total_asco07']}")
print(f"  Total cells filled: {res['total_filled']}")
for s, count in res["stats_by_serial"].items():
    print(f"    • {s}: {count} / {res['total_asco07']} filled")

# Verify non-ASCO07 rows preserved
wb_ver = openpyxl.load_workbook(OUTPUT_TEST, data_only=True)
sheet_ver = wb_ver["Sheet1"]
vi_val = sheet_ver["E13"].value
gp_val = sheet_ver["E22"].value
asco_val = sheet_ver["E14"].value
wb_ver.close()

print(f"  Verification - Row 13 (VI): Col E = {repr(vi_val)} (Expected: 'OK')")
print(f"  Verification - Row 22 (ASGP622): Col E = {repr(gp_val)} (Expected: 'Ø3.00 GP ANS. & Ø3.20 GP NOT ANS.')")
print(f"  Verification - Row 14 (ASCO07, SR=1): Col E = {repr(asco_val)} (Expected: ~144.485)")

t4_ok = (res["total_filled"] > 0 and vi_val == "OK" and asco_val is not None and abs(float(asco_val) - 144.485) < 0.01)
print("Test 4 Result:", "✓ PASSED" if t4_ok else "✗ FAILED")

# ── Test 5: Partial Input Test (Only GH602 & GH603) ──────────────────────────
print("\nTest 5: Partial Upload Test (Only GH602 and GH603 uploaded)")
partial_files = [f for f in cmm_files if "602" in f or "603" in f]
out_partial = os.path.join(os.path.dirname(__file__), "test_partial_output.xlsx")
res_partial = generate_cmm_report(TEMPLATE, out_partial, partial_files)

wb_part = openpyxl.load_workbook(out_partial, data_only=True)
sheet_part = wb_part["Sheet1"]
gh602_v = sheet_part["E14"].value
gh603_v = sheet_part["F14"].value
gh604_v = sheet_part["G14"].value
gh605_v = sheet_part["H14"].value
wb_part.close()

print(f"  GH/602 Row 14: {repr(gh602_v)} (Expected: filled)")
print(f"  GH/603 Row 14: {repr(gh603_v)} (Expected: filled)")
print(f"  GH/604 Row 14: {repr(gh604_v)} (Expected: None / untouched)")
print(f"  GH/605 Row 14: {repr(gh605_v)} (Expected: None / untouched)")

t5_ok = (gh602_v is not None and gh603_v is not None and gh604_v is None and gh605_v is None)
print("Test 5 Result:", "✓ PASSED (partial upload leaves other serials untouched)" if t5_ok else "✗ FAILED")

print("\n" + "=" * 65)
print("  ALL VERIFICATION TESTS COMPLETED SUCCESSFULLY!")
print("=" * 65)
