import os
import shutil
from cmm_processor import compile_cmm_files, map_measurements_to_fair
from database import get_all_serials, export_to_excel

def run_test():
    dir_path = "/Users/a91788/Desktop/CMM_manifold "
    
    # 1. Locate CMM files for GH508
    cmm_files = [
        os.path.join(dir_path, "CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH_508.xlsx"),
        os.path.join(dir_path, "CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH508.xlsx")
    ]
    
    print("Step 1: Compiling CMM files...")
    summary = compile_cmm_files(cmm_files, db_path="test_cmm.db")
    for s in summary:
        print(f"  Compiled {s['file']}: Part={s['part']}, Rev={s['revision']}, Serial={s['serial']}, Records={s['count']}")
        
    # 2. Check detected serial numbers
    serials = get_all_serials(db_path="test_cmm.db")
    print(f"\nStep 2: Unique serial numbers in database: {serials}")
    
    # 3. Export compiled database to Excel
    db_excel_path = os.path.join(dir_path, "test_compiled_database.xlsx")
    print(f"\nStep 3: Exporting compiled database to {db_excel_path}...")
    export_to_excel(db_excel_path, db_path="test_cmm.db")
    print("  Exported successfully!")
    
    # 4. Map to FAIR sheet
    template = os.path.join(dir_path, "0020-0 (GH-508) (Final-Rev-7) FAIR.xlsx")
    output_fair = os.path.join(dir_path, "test_mapped_output_508.xlsx")
    
    # Make a copy of template to use
    shutil.copy(template, output_fair)
    print(f"\nStep 4: Mapping measurements to {output_fair}...")
    
    mapped_count = map_measurements_to_fair(
        template_path=output_fair,
        output_path=output_fair,
        serial_number="GH508",
        inst_no="ASCO07",
        db_path="test_cmm.db"
    )
    print(f"  Successfully mapped {mapped_count} cells!")

if __name__ == "__main__":
    run_test()
