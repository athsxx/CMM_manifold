"""
Quick functional test:
1. Compile GH508 CMM files from disk.
2. Map to FAIR template (the already-filled one as a baseline check).
3. Print which SR NOs were successfully mapped and what values were written.
"""
import sys
import os
import re
sys.path.insert(0, "/Users/a91788/Desktop/CMM_manifold ")

from cmm_processor import compile_cmm_files, map_measurements_to_fair
from database import get_all_serials

DIR = "/Users/a91788/Desktop/CMM_manifold "

cmm_files = [
    os.path.join(DIR, "CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH_508.xlsx"),
    os.path.join(DIR, "CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH508.xlsx"),
]

db_path = os.path.join(DIR, "test_cmm.db")
template = os.path.join(DIR, "0020-0 (GH-508) (Final-Rev-7) FAIR.xlsx")
output   = os.path.join(DIR, "test_output_GH508.xlsx")

print("=== Step 1: Compiling CMM files ===")
summary = compile_cmm_files(cmm_files, db_path=db_path)
for s in summary:
    print(f"  {s['file']}: {s['count']} measurements, serial={s['serial']}")

serials = get_all_serials(db_path=db_path)
print(f"\nSerials in DB: {serials}")

print("\n=== Step 2: Mapping to FAIR template ===")
import shutil
shutil.copy(template, output)
count = map_measurements_to_fair(
    template_path=output,
    output_path=output,
    serial_number="GH508",
    inst_no="ASCO07",
    db_path=db_path,
)
print(f"Mapped {count} cells successfully.\n")

# Verify the output
import openpyxl
wb = openpyxl.load_workbook(output, data_only=True)
sheet = wb.active

print("=== Verification: Col E values for ASCO07 rows ===")
filled = 0
empty = 0
for r in range(13, sheet.max_row + 1):
    inst = sheet.cell(r, 10).value
    sr   = sheet.cell(r, 1).value
    val  = sheet.cell(r, 5).value
    if inst == "ASCO07":
        status = "✓" if val is not None else "✗ EMPTY"
        print(f"  Row {r:3d} | SR={str(sr):<8} | ColE={str(val):<15} {status}")
        if val is not None: filled += 1
        else: empty += 1

print(f"\nTotal ASCO07 rows: {filled} filled, {empty} empty")

# Check that non-ASCO07 rows were not touched
print("\n=== Spot-check: Non-ASCO07 rows (should be unchanged from template) ===")
for r in range(13, min(40, sheet.max_row + 1)):
    inst = sheet.cell(r, 10).value
    sr   = sheet.cell(r, 1).value
    val  = sheet.cell(r, 5).value
    if inst not in (None, "ASCO07") and sr is not None:
        print(f"  Row {r:3d} | SR={str(sr):<8} | INST={str(inst):<12} | ColE={str(val)[:40]}")
