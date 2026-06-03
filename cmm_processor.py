import openpyxl
import os
import re
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
from copy import copy as _copy
from xml_row_inserter import insert_rows_into_xlsx
from database import init_db, clear_db, insert_measurements, get_measurements_by_serial, get_all_serials

# ── Asset preservation helpers ────────────────────────────────────────────────
# openpyxl silently drops embedded images, drawings and their relationships
# when it loads → saves an xlsx.  These helpers snapshot everything that
# could be lost BEFORE openpyxl touches the file, then restore it afterwards.

_MEDIA_PREFIXES  = ('xl/media/', 'xl/drawings/', 'xl/charts/')
_RELS_SUBSTRINGS = ('worksheets/_rels/', '_rels/sheet')


def _snapshot_assets(xlsx_path):
    """
    Extract all image/drawing assets and their rels from an xlsx (ZIP) file.
    Returns a dict {zip_entry_name: bytes}.
    """
    preserved = {}
    with zipfile.ZipFile(xlsx_path, 'r') as z:
        for name in z.namelist():
            if (any(name.startswith(p) for p in _MEDIA_PREFIXES) or
                    any(k in name for k in _RELS_SUBSTRINGS) or
                    name == '[Content_Types].xml'):
                preserved[name] = z.read(name)
    return preserved


def _merge_content_types(orig_bytes, saved_bytes, final_zip_filenames):
    """
    Merge content type declarations from the original [Content_Types].xml
    into the saved one, but only for files that actually exist in the final ZIP.
    This prevents corruption errors in strict online editors (e.g. OneDrive / Excel Online).
    """
    try:
        ET.register_namespace('', 'http://schemas.openxmlformats.org/package/2006/content-types')
        orig_root = ET.fromstring(orig_bytes)
        saved_root = ET.fromstring(saved_bytes)
        
        saved_defaults = {}
        for elem in saved_root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Default'):
            ext = elem.attrib.get('Extension', '').lower()
            saved_defaults[ext] = elem
            
        saved_overrides = {}
        for elem in saved_root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Override'):
            pn = elem.attrib.get('PartName', '').lower()
            saved_overrides[pn] = elem
            
        existing_parts = {f"/{f}".lower() for f in final_zip_filenames}
        existing_exts = {os.path.splitext(f)[1].strip('.').lower() for f in final_zip_filenames}
        
        # 1. Add Default elements if missing
        for elem in orig_root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Default'):
            ext = elem.attrib.get('Extension', '').lower()
            if ext in existing_exts and ext not in saved_defaults:
                new_elem = ET.Element('{http://schemas.openxmlformats.org/package/2006/content-types}Default', elem.attrib)
                saved_root.append(new_elem)
                saved_defaults[ext] = new_elem
                
        # 2. Add Override elements if missing and the part exists in the final ZIP
        for elem in orig_root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Override'):
            pn = elem.attrib.get('PartName', '')
            pn_lower = pn.lower()
            if pn_lower in existing_parts and pn_lower not in saved_overrides:
                new_elem = ET.Element('{http://schemas.openxmlformats.org/package/2006/content-types}Override', elem.attrib)
                saved_root.append(new_elem)
                saved_overrides[pn_lower] = new_elem
                
        return ET.tostring(saved_root, encoding='utf-8', xml_declaration=True)
    except Exception:
        # Fallback to saved bytes if merging fails
        return saved_bytes


def _restore_assets(output_path, preserved):
    """
    Restore any image/drawing assets that openpyxl dropped during its save.
    Strategy:
      • Completely missing entries  → add them back.
      • Relationship (_rels) files  → always use the original so the
        sheet→drawing link is not lost when openpyxl regenerates rels.
      • Fix drawing r:id inside worksheets/sheet1.xml to point to the correct
        restored relationship ID.
      • Merge Content Types dynamically so drawings and images are declared.
    """
    if not preserved:
        return

    with zipfile.ZipFile(output_path, 'r') as z:
        saved = {info.filename for info in z.infolist()}

    changes = {}
    for name, data in preserved.items():
        if name == '[Content_Types].xml':
            continue
        if name not in saved:
            changes[name] = data                      # completely missing
        elif any(k in name for k in _RELS_SUBSTRINGS):
            with zipfile.ZipFile(output_path, 'r') as z:
                current = z.read(name)
            if current != data:
                changes[name] = data                  # rels were altered

    # Unify drawing ID in sheet1.xml with restored sheet1.xml.rels
    sheet_rels_key = "xl/worksheets/_rels/sheet1.xml.rels"
    sheet_xml_key = "xl/worksheets/sheet1.xml"
    if sheet_rels_key in preserved:
        orig_rels = preserved[sheet_rels_key].decode('utf-8')
        match = re.search(r'<Relationship\s+Id="([^"]+)"\s+Type="[^"]*/drawing"', orig_rels)
        if match:
            correct_drawing_id = match.group(1)
            sheet_xml_data = None
            with zipfile.ZipFile(output_path, 'r') as z:
                if sheet_xml_key in z.namelist():
                    sheet_xml_data = z.read(sheet_xml_key).decode('utf-8')
            if sheet_xml_data:
                new_sheet_xml_data = re.sub(
                    r'(<drawing[^>]+(?:\w+:)?id=")[^"]+(")',
                    rf'\g<1>{correct_drawing_id}\g<2>',
                    sheet_xml_data
                )
                if new_sheet_xml_data != sheet_xml_data:
                    changes[sheet_xml_key] = new_sheet_xml_data.encode('utf-8')

    # Merge [Content_Types].xml
    content_types_key = '[Content_Types].xml'
    if content_types_key in preserved and content_types_key in saved:
        with zipfile.ZipFile(output_path, 'r') as z:
            saved_content_types = z.read(content_types_key)
        final_filenames = set(saved)
        for name in preserved:
            if name != content_types_key:
                final_filenames.add(name)
        merged_content_types = _merge_content_types(
            preserved[content_types_key],
            saved_content_types,
            final_filenames
        )
        if merged_content_types != saved_content_types:
            changes[content_types_key] = merged_content_types

    if not changes:
        return

    tmp = output_path + '.__imgfix__'
    with zipfile.ZipFile(output_path, 'r') as zin, \
         zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = changes.get(info.filename)
            if raw is not None:
                # Write by name so CRC & size are correctly recalculated
                zout.writestr(info.filename, raw)
            else:
                zout.writestr(info, zin.read(info.filename))
        # Add files that were completely absent from the saved workbook
        for name, data in changes.items():
            if name not in saved:
                zout.writestr(name, data)
    os.replace(tmp, output_path)

def clean_sr_no(sr_str):
    """
    Clean the SR NO string to get a standard identifier.
    e.g., 'SR NO -1' -> '-1', 'SR NO 241-1' -> '241-1'
    """
    if not sr_str:
        return ""
    # Remove 'SR NO', spaces, colons, dashes at the start
    s = str(sr_str).strip()
    s = re.sub(r"^SR\s+NO\s*[:-]?\s*", "", s, flags=re.IGNORECASE)
    return s.strip()

def normalize_sr(sr_val):
    """
    Clean and normalize an SR NO string to a standard dot-separated representation.
    e.g., 'SR NO -491-1' -> '491.1', 'SR NO 7-2' -> '7.2', 241.0 -> '241'
    """
    if sr_val is None:
        return ""
    if isinstance(sr_val, float) and sr_val == int(sr_val):
        sr_val = int(sr_val)
    s = str(sr_val).strip()
    # Remove leading 'SR NO' patterns
    s = re.sub(r"^SR\s+NO\s*[:-]?\s*", "", s, flags=re.IGNORECASE)
    # Strip leading/trailing dashes/dots
    s = s.strip("-.")
    # Replace all dashes and underscores with dots, and lowercase
    s = re.sub(r"[-_]", ".", s).lower()
    return s

def parse_cmm_file(filepath):
    """
    Parse a CMM setup Excel file to extract metadata and measurement rows.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    if "Sheet1" in wb.sheetnames:
        sheet = wb["Sheet1"]
    else:
        sheet = wb.active
    rows = list(sheet.iter_rows(values_only=True))
    
    # 1. Try to find serial number in the filename first (e.g. GH-484, GH484, GH508)
    # since operators often copy-paste templates and leave old serials (like 508) in the cell
    fname = os.path.basename(filepath)
    match = re.search(r"GH[-_]?\s*(\d+)", fname, re.IGNORECASE)
    if match:
        serial_number = f"GH{match.group(1)}"
    else:
        serial_number = None

    part_name = None
    revision = None
    
    for r in rows[:15]:
        if r[0] is not None:
            lbl = str(r[0]).strip().lower()
            if "part name" in lbl:
                part_name = str(r[1]).strip() if r[1] is not None else None
            elif "revision number" in lbl:
                revision = str(r[1]).strip() if r[1] is not None else None
            elif "serial number" in lbl and not serial_number:
                serial_number = str(r[1]).strip() if r[1] is not None else None

    # Fallback if still not found
    if not serial_number:
        serial_number = "UNKNOWN"
            
    if not part_name:
        part_name = "MANIFOLD"
    if not revision:
        revision = "07"

    # Standardize serial number formatting (e.g. GH508)
    serial_number = re.sub(r"GH[-_]?\s*(\d+)", r"GH\1", serial_number, flags=re.IGNORECASE)

    measurements = []
    
    # 2. Extract measurements
    # We look for rows starting with 'SR NO'
    i = 0
    while i < len(rows):
        r = rows[i]
        if r[0] and str(r[0]).strip().upper().startswith("SR NO"):
            raw_sr = str(r[0]).strip()
            clean_sr = clean_sr_no(raw_sr)
            
            # Look at subsequent rows for measurement details
            j = i + 1
            while j < len(rows):
                sub_r = rows[j]
                if sub_r[0] == raw_sr:
                    # Found the measurement row!
                    # Layout: SR NO | DESCRIPTION | FEATURE | AXIS | SEGMENT | NOMINAL | MEAS | +TOL | -TOL | BONUS | DEV | OUTTOL | ...
                    desc = sub_r[1]
                    feature = sub_r[2]
                    axis = sub_r[3]
                    nominal = sub_r[5]
                    meas = sub_r[6]
                    dev = sub_r[10]
                    
                    # Convert types
                    try:
                        nominal = float(nominal) if nominal is not None else None
                    except ValueError:
                        pass
                    try:
                        meas = float(meas) if meas is not None else None
                    except ValueError:
                        pass
                    try:
                        dev = float(dev) if dev is not None else None
                    except ValueError:
                        pass
                        
                    measurements.append({
                        "part_name": part_name,
                        "revision": revision,
                        "serial_number": serial_number,
                        "sr_no": clean_sr,
                        "axis": axis,
                        "nominal": nominal,
                        "meas": meas,
                        "deviation": dev,
                        "feature": feature,
                        "description": desc,
                        "source_file": os.path.basename(filepath)
                    })
                elif sub_r[0] and str(sub_r[0]).strip().upper().startswith("SR NO"):
                    # Hit the next measurement routine block, stop searching
                    break
                j += 1
            i = j - 1
        i += 1
        
    return part_name, revision, serial_number, measurements

def compile_cmm_files(filepaths, db_path="cmm_database.db"):
    """
    Compile multiple CMM setup files, store in database, and return metadata summary.
    """
    init_db(db_path)
    clear_db(db_path)
    
    summary = []
    for fp in filepaths:
        if not os.path.exists(fp):
            continue
        part, rev, serial, meas_list = parse_cmm_file(fp)
        insert_measurements(meas_list, db_path)
        summary.append({
            "file": os.path.basename(fp),
            "part": part,
            "revision": rev,
            "serial": serial,
            "count": len(meas_list)
        })
    return summary

def map_measurements_to_fair(template_path, output_path, serial_number, inst_no="ASCO07", db_path="cmm_database.db"):
    """
    Load the FAIR template, map compiled CMM measurements, update headers, and save output.
    """
    # 1. Load ALL CMM measurements from database (ignore metadata serial typos in this session)
    # Since the DB is cleared at compile time, it contains only the relevant files.
    import sqlite3
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM cmm_measurements")
    db_rows = [dict(row) for row in cursor.fetchall()]
    conn.close()
                
    if not db_rows:
        raise ValueError("No CMM measurements found in database.")
        
    # Group CMM measurements by their normalized sr_no
    cmm_map = {}
    for r in db_rows:
        norm = normalize_sr(r['sr_no'])
        if norm:
            cmm_map.setdefault(norm, []).append(r)
        
    # 2. Snapshot ALL image / drawing assets from the template BEFORE openpyxl
    #    loads it – we will restore anything openpyxl drops after wb.save().
    _preserved_assets = _snapshot_assets(template_path)

    # 3. Load template (with styling intact)
    wb = openpyxl.load_workbook(template_path)
    if "Sheet1" in wb.sheetnames:
        sheet = wb["Sheet1"]
    else:
        sheet = wb.active  # FAIR sheet
    
    # 4. Update header serial numbers (rows 1-12 only, two specific patterns)
    std_serial = re.sub(r"GH[-_]?\s*(\d+)", r"GH\1", serial_number, flags=re.IGNORECASE)
    raw_digits = re.sub(r"[^\d]", "", std_serial)
    for r_idx in range(1, 13):
        for c_idx in range(1, sheet.max_column + 1):
            cell = sheet.cell(row=r_idx, column=c_idx)
            if type(cell).__name__ == "MergedCell":
                continue
            val = cell.value
            if not isinstance(val, str):
                continue

            # Pattern A: standalone column-header cell "GH/508"  →  "GH/508"
            # Only replace when the ENTIRE cell value is just GH/<digits>
            if re.fullmatch(r"GH/\d+", val.strip()):
                cell.value = f"GH/{raw_digits}"

            # Pattern B: "Identification Nos: GH / 0020-0 / 508."
            # Replace ONLY the trailing serial digits (last /NNN block)
            elif "Identification Nos" in val:
                cell.value = re.sub(
                    r"(/\s*)\d+(\s*\.?)$",
                    rf"\g<1>{raw_digits}\g<2>",
                    val,
                )

    # Helper function to read INST.NO handling merged cells
    def _read_inst(sheet, row, col=10):
        cell = sheet.cell(row, col)
        if type(cell).__name__ != "MergedCell":
            return str(cell.value or "").strip()
        for mr in sheet.merged_cells.ranges:
            if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
                return str(sheet.cell(mr.min_row, mr.min_col).value or "").strip()
        return ""

    # 5. Pre-scan template rows to find all matching instrument entries
    template_entries = [] # list of dicts: {row_idx, raw_sr, norm_sr}
    for r in range(13, sheet.max_row + 1):
        # Skip if Col 5 (MEAS) is a merge slave
        c5 = sheet.cell(row=r, column=5)
        if type(c5).__name__ == "MergedCell":
            continue
            
        row_inst = _read_inst(sheet, r)
        if row_inst.upper() == inst_no.strip().upper():
            sr_val = sheet.cell(row=r, column=1).value
            norm_sr = normalize_sr(sr_val)
            if norm_sr:
                template_entries.append({
                    "row_idx": r,
                    "raw_sr": sr_val,
                    "norm_sr": norm_sr
                })

    # Group template entries by normalized SR
    template_by_sr = {}
    for entry in template_entries:
        template_by_sr.setdefault(entry['norm_sr'], []).append(entry)

    mapped_count = 0

    # 6. Map measurements to the template rows
    for norm_sr, entries in template_by_sr.items():
        # Find candidate CMM measurements:
        # - Direct matches: cmm_norm == norm_sr
        # - Child matches: cmm_norm starts with norm_sr + "."
        direct_matches = []
        child_matches = {} # cmm_norm -> list of measurements
        
        for cmm_norm, measurements in cmm_map.items():
            if cmm_norm == norm_sr:
                direct_matches.extend(measurements)
            elif cmm_norm.startswith(f"{norm_sr}."):
                child_matches[cmm_norm] = measurements
                
        num_template_rows = len(entries)
        
        if len(child_matches) > 0:
            # We have sub-measurements in CMM (e.g. 7.1 to 7.8, or 241.1 to 241.19)
            # Sort child match keys numerically by suffix if possible
            def get_suffix_num(k):
                suffix = k[len(norm_sr)+1:]
                try:
                    return float(suffix)
                except ValueError:
                    return suffix
            sorted_child_keys = sorted(child_matches.keys(), key=get_suffix_num)
            num_children = len(sorted_child_keys)
            
            if num_template_rows == num_children:
                # Scenario 1: One-to-One mapping
                for i, entry in enumerate(entries):
                    cmm_key = sorted_child_keys[i]
                    meas_list = child_matches[cmm_key]
                    
                    val = None
                    for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
                        for c in meas_list:
                            if (axis is None or c['axis'] == axis) and c['meas'] is not None:
                                val = c['meas']
                                break
                        if val is not None:
                            break
                            
                    if val is not None:
                        rounded_val = round(float(val), 3)
                        sheet.cell(row=entry['row_idx'], column=5, value=rounded_val)
                        mapped_count += 1
            else:
                # Scenario 2: Multiple sub-measurements mapped as min/max in a single row
                # Collect measurement values for each child key
                all_vals = []
                for cmm_key in sorted_child_keys:
                    meas_list = child_matches[cmm_key]
                    val = None
                    for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
                        for c in meas_list:
                            if (axis is None or c['axis'] == axis) and c['meas'] is not None:
                                val = c['meas']
                                break
                        if val is not None:
                            break
                    if val is not None:
                        all_vals.append(val)
                        
                if all_vals:
                    min_v = round(float(min(all_vals)), 3)
                    max_v = round(float(max(all_vals)), 3)
                    val_str = f"{min_v} / {max_v}"
                    # Write to first template row matching this SR
                    sheet.cell(row=entries[0]['row_idx'], column=5, value=val_str)
                    mapped_count += 1
                    
        elif len(direct_matches) > 0:
            # Scenario 3: Single direct measurement match
            val = None
            for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
                for c in direct_matches:
                    if (axis is None or c['axis'] == axis) and c['meas'] is not None:
                        val = c['meas']
                        break
                if val is not None:
                    break
                    
            if val is not None:
                rounded_val = round(float(val), 3)
                # Map to all matching template rows
                for entry in entries:
                    sheet.cell(row=entry['row_idx'], column=5, value=rounded_val)
                    mapped_count += 1

    wb.save(output_path)

    # Restore images, drawings, and rels that openpyxl may have dropped.
    _restore_assets(output_path, _preserved_assets)

    return mapped_count
