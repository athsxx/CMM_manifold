import openpyxl

def inspect_file(filename):
    print(f"\n--- Inspecting {filename} ---")
    wb = openpyxl.load_workbook(filename, read_only=True)
    print("Sheets:", wb.sheetnames)
    for sheetname in wb.sheetnames:
        sheet = wb[sheetname]
        print(f"\nSheet: {sheetname}")
        # Print first 10 rows and 10 columns
        rows = list(sheet.iter_rows(max_row=15, max_col=15, values_only=True))
        for r_idx, row in enumerate(rows):
            print(f"Row {r_idx+1}: {row}")

inspect_file("CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH_508.xlsx")
inspect_file("CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH508.xlsx")
inspect_file("0020-0 (GH-508) (Final-Rev-7) FAIR.xlsx")
