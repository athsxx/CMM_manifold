"""
cmm_engine.py — Core Metrology & Template Filling Engine
────────────────────────────────────────────────────────
Godrej Aerospace (Shop 4B)
- Pure SR Number normalization and parent-child matching
- Strict conditional filtering on INST. NO. == "ASCO07"
- Preserves all template formulas, formatting, drawings, and images
- Supports partial serial uploads (unmatched serials remain untouched)
"""

import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
import openpyxl

# ── XML Asset Preservation Helpers ────────────────────────────────────────────
_MEDIA_PREFIXES  = ('xl/media/', 'xl/drawings/', 'xl/charts/')
_RELS_SUBSTRINGS = ('worksheets/_rels/', '_rels/sheet')

def _snapshot_assets(xlsx_path):
    """Extract all image/drawing assets and rels from an xlsx (ZIP) file."""
    preserved = {}
    if not os.path.exists(xlsx_path):
        return preserved
    with zipfile.ZipFile(xlsx_path, 'r') as z:
        for name in z.namelist():
            if (any(name.startswith(p) for p in _MEDIA_PREFIXES) or
                    any(k in name for k in _RELS_SUBSTRINGS) or
                    name == '[Content_Types].xml'):
                preserved[name] = z.read(name)
    return preserved

def _restore_assets(output_path, preserved):
    """Restore images/drawings dropped during openpyxl save operations."""
    if not preserved or not os.path.exists(output_path):
        return

    with zipfile.ZipFile(output_path, 'r') as z:
        saved = {info.filename for info in z.infolist()}

    changes = {}
    for name, data in preserved.items():
        if name == '[Content_Types].xml':
            continue
        if name not in saved:
            changes[name] = data
        elif any(k in name for k in _RELS_SUBSTRINGS):
            with zipfile.ZipFile(output_path, 'r') as z:
                current = z.read(name)
            if current != data:
                changes[name] = data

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

    if not changes:
        return

    tmp = output_path + '.__imgfix__'
    with zipfile.ZipFile(output_path, 'r') as zin, \
         zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = changes.get(info.filename)
            if raw is not None:
                zout.writestr(info.filename, raw)
            else:
                zout.writestr(info, zin.read(info.filename))
        for name, data in changes.items():
            if name not in saved:
                zout.writestr(name, data)
    os.replace(tmp, output_path)

# ── SR Normalization & Matching Logic ─────────────────────────────────────────

def extract_serial_from_filename(filename):
    """
    Extract GH serial number from filename (e.g. GH0602 -> GH602, GH602 -> GH602).
    """
    if not filename:
        return None
    m = re.search(r"GH[-_]?\s*0*(\d+)", filename, re.IGNORECASE)
    if m:
        return f"GH{m.group(1)}"
    return None

def normalize_sr(sr_val):
    """
    Normalize any SR value to a clean dot-separated string representation.
    Handles:
      - 'SR NO 241-1' -> '241.1'
      - 'SR NO -1'    -> '1' (negative prefix stripped)
      - 'SR NO -7-1'  -> '7.1'
      - 'SR NO-141'   -> '141'
      - 1 (integer)   -> '1'
      - 7.0           -> '7'
    """
    if sr_val is None:
        return ""
    if isinstance(sr_val, float) and sr_val == int(sr_val):
        sr_val = int(sr_val)
    s = str(sr_val).strip()
    s = re.sub(r"^SR\s+NO\s*", "", s, flags=re.IGNORECASE).strip()
    if s.startswith("-"):
        s = s[1:].strip()
    s = re.sub(r"[-_]", ".", s).lower().strip(".")
    return s

def parent_key(norm_sr):
    """Extract parent SR number (e.g. '7.1' -> '7', '16.2' -> '16', '1' -> '1')."""
    return norm_sr.split(".")[0] if "." in norm_sr else norm_sr

# ── CMM Excel Parser ──────────────────────────────────────────────────────────

def parse_cmm_file(filepath):
    """
    Parse PC-DMIS setup Excel file into structured measurement records.
    Returns: (serial_number, list_of_measurements)
    """
    fname = os.path.basename(filepath)
    serial = extract_serial_from_filename(fname)
    
    wb = openpyxl.load_workbook(filepath, data_only=True)
    sheet = wb["PCDmisExcel1"] if "PCDmisExcel1" in wb.sheetnames else wb.active
    rows = list(sheet.iter_rows(values_only=True))
    wb.close()

    measurements = []

    def is_measurement_row(row, col_offset):
        if not row or len(row) <= col_offset + 6:
            return False
        axis = row[col_offset + 3]
        nom  = row[col_offset + 5]
        meas = row[col_offset + 6]
        return axis is not None and (nom is not None or meas is not None)

    for i, r in enumerate(rows):
        if not r or not any(r):
            continue

        # Detect column offset (col 0 or col 1)
        col_offset = -1
        sr_label = None

        c0 = str(r[0]).strip() if r[0] is not None else ""
        c1 = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""

        if c0.upper().startswith("SR NO"):
            col_offset = 0
            sr_label = c0
        elif c1.upper().startswith("SR NO"):
            col_offset = 1
            sr_label = c1

        if col_offset < 0 or not sr_label:
            continue

        # Check if current row is already a measurement data row
        if is_measurement_row(r, col_offset):
            meas_val = r[col_offset + 6]
            nom_val  = r[col_offset + 5]
            dev_val  = r[col_offset + 10] if len(r) > col_offset + 10 else None
            try: meas_val = float(meas_val) if meas_val is not None else None
            except (ValueError, TypeError): pass
            try: nom_val = float(nom_val) if nom_val is not None else None
            except (ValueError, TypeError): pass
            try: dev_val = float(dev_val) if dev_val is not None else None
            except (ValueError, TypeError): pass

            measurements.append({
                "sr_label": sr_label,
                "norm_sr": normalize_sr(sr_label),
                "axis": str(r[col_offset + 3]).strip() if r[col_offset + 3] is not None else None,
                "nominal": nom_val,
                "meas": meas_val,
                "deviation": dev_val,
                "source_file": fname
            })
            continue

        # Look ahead for the data row
        for j in range(i + 1, min(i + 6, len(rows))):
            sub = rows[j]
            if not sub:
                continue
            sub_label = str(sub[col_offset]).strip() if len(sub) > col_offset and sub[col_offset] is not None else ""
            if is_measurement_row(sub, col_offset) and (sub_label == sr_label or not sub_label):
                meas_val = sub[col_offset + 6]
                nom_val  = sub[col_offset + 5]
                dev_val  = sub[col_offset + 10] if len(sub) > col_offset + 10 else None
                try: meas_val = float(meas_val) if meas_val is not None else None
                except (ValueError, TypeError): pass
                try: nom_val = float(nom_val) if nom_val is not None else None
                except (ValueError, TypeError): pass
                try: dev_val = float(dev_val) if dev_val is not None else None
                except (ValueError, TypeError): pass

                measurements.append({
                    "sr_label": sr_label,
                    "norm_sr": normalize_sr(sr_label),
                    "axis": str(sub[col_offset + 3]).strip() if sub[col_offset + 3] is not None else None,
                    "nominal": nom_val,
                    "meas": meas_val,
                    "deviation": dev_val,
                    "source_file": fname
                })
                break
            if sub_label.upper().startswith("SR NO") and sub_label != sr_label:
                break

    return serial, measurements

def compile_cmm_files(filepaths):
    """
    Compile multiple CMM setup files into a merged serial -> cmm_map dict.
    """
    compiled_data = {}  # serial -> list of measurements
    summary = []

    for fp in filepaths:
        if not os.path.exists(fp):
            continue
        serial, meas_list = parse_cmm_file(fp)
        if not serial:
            continue
        compiled_data.setdefault(serial, []).extend(meas_list)
        summary.append({
            "file": os.path.basename(fp),
            "serial": serial,
            "count": len(meas_list)
        })

    return compiled_data, summary

# ── Best Measurement Selection Helper ─────────────────────────────────────────

def pick_best_meas(meas_list, drw_nom=None):
    """Pick best measurement value following axis priority M -> X -> Y -> Z -> TP -> DF."""
    if not meas_list:
        return None

    # Nominal tolerance check (within 1.5mm)
    compatible = meas_list
    if drw_nom is not None:
        filtered = [
            m for m in meas_list
            if m.get("nominal") is None or abs(float(m["nominal"]) - drw_nom) <= 1.5
        ]
        if filtered:
            compatible = filtered

    for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
        for m in compatible:
            if (axis is None or m.get("axis") == axis) and m.get("meas") is not None:
                return float(m["meas"])
    return None

# ── Main Template Mapping Logic ───────────────────────────────────────────────

def generate_cmm_report(template_path, output_path, cmm_filepaths, log_callback=None):
    """
    Fills target DIP inspection template with compiled CMM measurement data.
    Strictly filters for INST. NO. == 'ASCO07'.
    Preserves all original non-ASCO07 content.
    Returns: dict with statistics and report details.
    """
    def _log(msg):
        if log_callback:
            log_callback(msg)

    _log("Starting CMM Report Generation...")
    
    # 1. Compile CMM Setup Files
    compiled_data, summaries = compile_cmm_files(cmm_filepaths)
    if not compiled_data:
        raise ValueError("No valid PC-DMIS CMM measurement data found in the provided setup files.")

    _log(f"Parsed {len(cmm_filepaths)} setup files across {len(compiled_data)} serials: {', '.join(sorted(compiled_data.keys()))}")

    # Build fast lookup map: serial -> norm_sr -> [measurements]
    cmm_map = {}
    for serial, meas_list in compiled_data.items():
        grouped = {}
        for m in meas_list:
            norm = m["norm_sr"]
            if norm:
                grouped.setdefault(norm, []).append(m)
        cmm_map[serial] = grouped

    # 2. Snapshot Assets & Copy Template
    _preserved_assets = _snapshot_assets(template_path)
    shutil.copy(template_path, output_path)

    # 3. Load Output Workbook with openpyxl
    wb = openpyxl.load_workbook(output_path)
    sheet = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active

    # Locate Header Row & INST. NO. column
    header_row_idx = None
    inst_col_idx = None

    for r in range(1, min(35, sheet.max_row + 1)):
        for c in range(1, min(25, sheet.max_column + 1)):
            v = sheet.cell(r, c).value
            if v is not None and "INST" in str(v).upper() and "NO" in str(v).upper():
                header_row_idx = r
                inst_col_idx = c
                break
        if header_row_idx:
            break

    if not header_row_idx or not inst_col_idx:
        wb.close()
        raise ValueError("Could not locate the 'INST. NO.' header row in the inspection template.")

    _log(f"Header row located at Row {header_row_idx}, INST. NO. column at Col {inst_col_idx}")

    # Locate Serial Columns in Header Row (e.g. GH/602, GH/603...)
    serial_cols = {}
    for c in range(1, inst_col_idx):
        v = sheet.cell(header_row_idx, c).value
        if v is not None:
            m = re.search(r"GH[\/\-_]?\s*0*(\d+)", str(v), re.IGNORECASE)
            if m:
                serial_key = f"GH{m.group(1)}"
                serial_cols[serial_key] = c
                _log(f"  • Col {c}: '{v}' mapped to serial {serial_key}")

    if not serial_cols:
        wb.close()
        raise ValueError("No GH serial columns found in the header row of the template.")

    # 4. Helper to read instrument text supporting merged cells
    def _read_inst(row, col):
        cell = sheet.cell(row, col)
        if type(cell).__name__ != "MergedCell":
            return str(cell.value or "").strip()
        for mr in sheet.merged_cells.ranges:
            if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
                return str(sheet.cell(mr.min_row, mr.min_col).value or "").strip()
        return ""

    # 5. Extract ASCO07 Template Rows
    def parse_tol_val(v):
        if v is None or v == "":
            return None
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip()
        m = re.match(r"(\d+)\s*°\s*(\d+)?", s)
        if m:
            deg = float(m.group(1))
            mins = float(m.group(2)) if m.group(2) else 0.0
            return deg + mins / 60.0
        try:
            return float(s)
        except ValueError:
            return None

    def check_oot(val, tmin, tmax, drw_str=""):
        drw_str = str(drw_str or "")
        is_sym = (tmin == 0 or tmin == 0.0) and ("=" in drw_str or "SYM" in drw_str.upper())

        if is_sym and tmax is not None:
            if isinstance(val, str) and "/" in val:
                parts = [p.strip() for p in val.split("/")]
                try:
                    nums = [float(p) for p in parts if p]
                    if len(nums) == 2:
                        spread = abs(abs(nums[1]) - abs(nums[0]))
                        return spread > (tmax + 1e-9)
                except ValueError:
                    return False
            elif isinstance(val, (int, float)):
                if val > tmax and val > 1.0:
                    return False
                return abs(val) > (tmax + 1e-9)
            return False

        is_angle = "°" in drw_str or "DEG" in drw_str.upper()
        if isinstance(val, str) and "/" in val:
            parts = [p.strip() for p in val.split("/")]
            try:
                nums = [float(p) for p in parts if p]
                for n in nums:
                    n_eval = abs(n) if is_angle else n
                    if tmin is not None and n_eval < tmin - 1e-9: return True
                    if tmax is not None and n_eval > tmax + 1e-9: return True
                return False
            except ValueError:
                return False
        elif isinstance(val, (int, float)):
            v_eval = abs(val) if is_angle else val
            if tmin is not None and v_eval < tmin - 1e-9: return True
            if tmax is not None and v_eval > tmax + 1e-9: return True
            return False

        return False

    # 5. Extract ASCO07 Template Rows (including multi-row merged typical entries)
    merged_parent_map = {}
    for m in sheet.merged_cells.ranges:
        if m.min_col == 1 and m.min_row != m.max_row:
            for r in range(m.min_row, m.max_row + 1):
                merged_parent_map[r] = m.min_row

    asco07_entries = []
    for r in range(header_row_idx + 1, sheet.max_row + 1):
        parent_r = merged_parent_map.get(r, r)
        inst_val = _read_inst(parent_r, inst_col_idx).upper()
        if inst_val == "ASCO07":
            sr_val = sheet.cell(parent_r, 1).value
            norm_sr = normalize_sr(sr_val)
            if norm_sr:
                drw_val = sheet.cell(parent_r, 2).value
                drw_str = str(drw_val or "")
                min_v = sheet.cell(parent_r, 3).value
                max_v = sheet.cell(parent_r, 4).value
                t_min = parse_tol_val(min_v)
                t_max = parse_tol_val(max_v)
                drg_nom = None
                if t_min is not None and t_max is not None:
                    drg_nom = (t_min + t_max) / 2.0
                asco07_entries.append({
                    "row": r,
                    "parent_row": parent_r,
                    "is_child_row": (r != parent_r),
                    "raw_sr": sr_val,
                    "norm_sr": norm_sr,
                    "parent_sr": parent_key(norm_sr),
                    "drg_nom": drg_nom,
                    "drw_str": drw_str,
                    "t_min": t_min,
                    "t_max": t_max
                })

    _log(f"Found {len(asco07_entries)} inspection rows with INST. NO. == 'ASCO07'")

    # Group ASCO07 entries by parent SR
    by_parent = {}
    for e in asco07_entries:
        by_parent.setdefault(e["parent_sr"], []).append(e)

    # 6. Fill Measurements for Active Serials
    from openpyxl.styles import PatternFill
    red_fill = PatternFill(start_color="FFFFC7CE", end_color="FFFFC7CE", fill_type="solid")

    def _write_cell(row, col, value, t_min, t_max, drw_str=""):
        cell = sheet.cell(row, col)
        cell.value = value
        if isinstance(value, (int, float)):
            cell.number_format = "0.000"
        if check_oot(value, t_min, t_max, drw_str):
            cell.fill = red_fill

    stats_by_serial = {}
    total_filled = 0

    for serial_name, col_idx in serial_cols.items():
        if serial_name not in cmm_map:
            _log(f"  ⬜ {serial_name}: No CMM setup files loaded — column left untouched.")
            continue

        serial_cmm = cmm_map[serial_name]
        filled_count = 0

        for pk, entries in by_parent.items():
            primary_entry = entries[0]
            is_symmetry = "=" in primary_entry["drw_str"] or "SYM" in primary_entry["drw_str"].upper()

            # Rule 1: Symmetry (= =) -> Apply (MAX - MIN) / 2 rule
            if is_symmetry:
                child_keys = sorted(
                    [k for k in serial_cmm.keys() if k.startswith(f"{pk}.")],
                    key=lambda x: [int(c) if c.isdigit() else c for c in re.split(r'(\d+)', x)]
                )
                direct_meas = serial_cmm.get(pk, [])

                all_vals = []
                if child_keys:
                    for ck in child_keys:
                        v = pick_best_meas(serial_cmm[ck], primary_entry["drg_nom"])
                        if v is not None:
                            all_vals.append(v)
                elif direct_meas:
                    for m in direct_meas:
                        v = m.get("meas")
                        if v is not None:
                            try: all_vals.append(float(v))
                            except (ValueError, TypeError): pass

                if all_vals:
                    abs_vals = [abs(v) for v in all_vals]
                    max_v = max(abs_vals)
                    min_v = min(abs_vals)
                    sym_val = round((max_v - min_v) / 2.0, 3)
                    _write_cell(primary_entry["row"], col_idx, sym_val, primary_entry["t_min"], primary_entry["t_max"], primary_entry["drw_str"])
                    filled_count += 1

            # Rule 2: Multi-row entries (e.g. 2 rows for (TYP)) -> Populate 1 child per row
            elif len(entries) > 1:
                child_keys = sorted(
                    [k for k in serial_cmm.keys() if k.startswith(f"{pk}.")],
                    key=lambda x: [int(c) if c.isdigit() else c for c in re.split(r'(\d+)', x)]
                )
                direct_meas = serial_cmm.get(pk, [])

                if child_keys:
                    for i, entry in enumerate(entries):
                        if i < len(child_keys):
                            ck = child_keys[i]
                            v = pick_best_meas(serial_cmm[ck], entry["drg_nom"])
                            if v is not None:
                                _write_cell(entry["row"], col_idx, round(v, 3), entry["t_min"], entry["t_max"], entry["drw_str"])
                                filled_count += 1
                elif direct_meas:
                    for entry in entries:
                        v = pick_best_meas(direct_meas, entry["drg_nom"])
                        if v is not None:
                            _write_cell(entry["row"], col_idx, round(v, 3), entry["t_min"], entry["t_max"], entry["drw_str"])
                            filled_count += 1

            # Rule 3: Single row entry
            else:
                entry = primary_entry
                child_keys = sorted(
                    [k for k in serial_cmm.keys() if k.startswith(f"{pk}.")],
                    key=lambda x: [int(c) if c.isdigit() else c for c in re.split(r'(\d+)', x)]
                )
                direct_meas = serial_cmm.get(pk, [])

                if child_keys:
                    all_vals = []
                    for ck in child_keys:
                        v = pick_best_meas(serial_cmm[ck], entry["drg_nom"])
                        if v is not None:
                            all_vals.append(v)
                    if all_vals:
                        min_v = round(min(all_vals), 3)
                        max_v = round(max(all_vals), 3)
                        val_str = f"{min_v} / {max_v}" if min_v != max_v else min_v
                        _write_cell(entry["row"], col_idx, val_str, entry["t_min"], entry["t_max"], entry["drw_str"])
                        filled_count += 1
                elif direct_meas:
                    v = pick_best_meas(direct_meas, entry["drg_nom"])
                    if v is not None:
                        _write_cell(entry["row"], col_idx, round(v, 3), entry["t_min"], entry["t_max"], entry["drw_str"])
                        filled_count += 1

        stats_by_serial[serial_name] = filled_count
        total_filled += filled_count
        _log(f"  ✓ {serial_name}: Filled {filled_count} / {len(asco07_entries)} ASCO07 cells")



    # 7. Save Workbook and Restore Assets
    wb.save(output_path)
    wb.close()
    _restore_assets(output_path, _preserved_assets)

    _log(f"✓ Report Generation Complete! Total cells mapped: {total_filled}")

    return {
        "total_asco07": len(asco07_entries),
        "total_filled": total_filled,
        "stats_by_serial": stats_by_serial,
        "output_file": output_path
    }
