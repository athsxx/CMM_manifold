import openpyxl
import os

dir_path = "/Users/a91788/Desktop/CMM_manifold "
fair_file = os.path.join(dir_path, "0020-0 (GH-508) (Final-Rev-7) FAIR.xlsx")
wb = openpyxl.load_workbook(fair_file, data_only=True)
sheet = wb["Sheet1"]

print("=== UNDERSTANDING THE TEMPLATE STRUCTURE ===\n")

print("Header Rows (1-12):")
for r_idx in range(1, 13):
    for c_idx in range(1, 12):
        val = sheet.cell(r_idx, c_idx).value
        if val is not None:
            print(f"  Row {r_idx}, Col {c_idx}: {repr(val)}")

print("\n--- FIRST 25 DATA ROWS (13-37) ---")
for r_idx in range(13, 38):
    sr    = sheet.cell(r_idx, 1).value   # Col A = SR NO
    dwg   = sheet.cell(r_idx, 2).value   # Col B = Drawing Size
    tol_p = sheet.cell(r_idx, 3).value   # Col C = +Tol band
    tol_n = sheet.cell(r_idx, 4).value   # Col D = -Tol band
    meas  = sheet.cell(r_idx, 5).value   # Col E = Component Identification (MEAS value goes here)
    inst  = sheet.cell(r_idx, 10).value  # Col J = INST NO

    if any(v is not None for v in [sr, dwg, meas, inst]):
        print(f"  Row {r_idx} | SR={sr!r} | DWG={str(dwg)[:30]!r} | +TOL={tol_p} | -TOL={tol_n} | COL_E={meas!r} | INST={inst!r}")
