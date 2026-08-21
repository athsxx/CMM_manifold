import openpyxl
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from copy import copy as _copy

# ── Asset preservation helpers ────────────────────────────────────────────────
_MEDIA_PREFIXES  = ('xl/media/', 'xl/drawings/', 'xl/charts/')
_RELS_SUBSTRINGS = ('worksheets/_rels/', '_rels/sheet')

def _snapshot_assets(xlsx_path):
    """Extract all image/drawing assets and their rels from an xlsx (ZIP) file."""
    preserved = {}
    with zipfile.ZipFile(xlsx_path, 'r') as z:
        for name in z.namelist():
            if (any(name.startswith(p) for p in _MEDIA_PREFIXES) or
                    any(k in name for k in _RELS_SUBSTRINGS) or
                    name == '[Content_Types].xml'):
                preserved[name] = z.read(name)
    return preserved

def _merge_content_types(orig_bytes, saved_bytes, final_zip_filenames):
    """Merge content type declarations from original [Content_Types].xml into the saved one."""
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
        
        for elem in orig_root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Default'):
            ext = elem.attrib.get('Extension', '').lower()
            if ext in existing_exts and ext not in saved_defaults:
                new_elem = ET.Element('{http://schemas.openxmlformats.org/package/2006/content-types}Default', elem.attrib)
                saved_root.append(new_elem)
                saved_defaults[ext] = new_elem
                
        for elem in orig_root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Override'):
            pn = elem.attrib.get('PartName', '')
            pn_lower = pn.lower()
            if pn_lower in existing_parts and pn_lower not in saved_overrides:
                new_elem = ET.Element('{http://schemas.openxmlformats.org/package/2006/content-types}Override', elem.attrib)
                saved_root.append(new_elem)
                saved_overrides[pn_lower] = new_elem
                
        return ET.tostring(saved_root, encoding='utf-8', xml_declaration=True)
    except Exception:
        return saved_bytes

def _restore_assets(output_path, preserved):
    """Restore images/drawings dropped during openpyxl save operations."""
    if not preserved:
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
                zout.writestr(info.filename, raw)
            else:
                zout.writestr(info, zin.read(info.filename))
        for name, data in changes.items():
            if name not in saved:
                zout.writestr(name, data)
    os.replace(tmp, output_path)

# ── Parser Logic ──────────────────────────────────────────────────────────────

def clean_sr_no(sr_str):
    """Clean the SR NO string to get a standard identifier."""
    if not sr_str:
        return ""
    s = str(sr_str).strip()
    s = re.sub(r"^SR\s+NO\s*[:-]?\s*", "", s, flags=re.IGNORECASE)
    return s.strip()

def normalize_sr(sr_val):
    """Normalize SR value to dot-separated lower representation for routing."""
    if sr_val is None:
        return ""
    if isinstance(sr_val, float) and sr_val == int(sr_val):
        sr_val = int(sr_val)
    s = str(sr_val).strip()
    s = re.sub(r"^SR\s+NO\s*[:-]?\s*", "", s, flags=re.IGNORECASE)
    s = s.strip("-.")
    s = re.sub(r"[-_]", ".", s).lower()
    return s

def parse_cmm_file(filepath):
    """Parse flat or layout-grouped CMM setup Excel files into dictionary objects."""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    sheet = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
    rows = list(sheet.iter_rows(values_only=True))
    
    fname = os.path.basename(filepath)
    match = re.search(r"GH[-_]?\s*(\d+)", fname, re.IGNORECASE)
    serial_number = f"GH{match.group(1)}" if match else None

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

    if not serial_number:
        serial_number = "UNKNOWN"
    if not part_name:
        part_name = "MANIFOLD"
    if not revision:
        revision = "07"

    serial_number = re.sub(r"GH[-_]?\s*(\d+)", r"GH\1", serial_number, flags=re.IGNORECASE)
    measurements = []
    
    def is_measurement_row(row):
        axis = row[3]
        nominal = row[5]
        meas = row[6]
        return axis is not None and (nominal is not None or meas is not None)

    for i, r in enumerate(rows):
        if r[0] and str(r[0]).strip().upper().startswith("SR NO"):
            raw_sr = str(r[0]).strip()
            clean_sr = clean_sr_no(raw_sr)
            
            # Direct data row checks (Flat Layouts)
            if is_measurement_row(r):
                desc = r[1]
                feature = r[2]
                axis = r[3]
                nominal = r[5]
                meas = r[6]
                dev = r[10]
                
                try: nominal = float(nominal) if nominal is not None else None
                except ValueError: pass
                try: meas = float(meas) if meas is not None else None
                except ValueError: pass
                try: dev = float(dev) if dev is not None else None
                except ValueError: pass
                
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
                    "source_file": fname
                })
            else:
                # Subsequent block data row searches (Header block Layouts)
                j = i + 1
                while j < len(rows):
                    sub_r = rows[j]
                    if sub_r[0] == raw_sr:
                        if is_measurement_row(sub_r):
                            desc = sub_r[1]
                            feature = sub_r[2]
                            axis = sub_r[3]
                            nominal = sub_r[5]
                            meas = sub_r[6]
                            dev = sub_r[10]
                            
                            try: nominal = float(nominal) if nominal is not None else None
                            except ValueError: pass
                            try: meas = float(meas) if meas is not None else None
                            except ValueError: pass
                            try: dev = float(dev) if dev is not None else None
                            except ValueError: pass
                            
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
                                "source_file": fname
                            })
                    elif sub_r[0] and str(sub_r[0]).strip().upper().startswith("SR NO"):
                        break
                    j += 1
                    
    return part_name, revision, serial_number, measurements

# ── Styled Column Insertion Helper ────────────────────────────────────────────

def insert_styled_column(sheet, col_idx, copy_from_col_idx):
    """
    Insert a blank column at col_idx, copy cell formatting from copy_from_col_idx,
    and expand merged cell ranges that span across the insertion point.
    """
    sheet.insert_cols(col_idx)
    
    # Copy formatting row-by-row
    for row in range(1, sheet.max_row + 1):
        src_cell = sheet.cell(row=row, column=copy_from_col_idx)
        dst_cell = sheet.cell(row=row, column=col_idx)
        
        if src_cell.has_style:
            dst_cell.font = _copy(src_cell.font)
            dst_cell.border = _copy(src_cell.border)
            dst_cell.fill = _copy(src_cell.fill)
            dst_cell.number_format = src_cell.number_format
            dst_cell.alignment = _copy(src_cell.alignment)
            
    # Adjust merged ranges crossing the inserted column
    merged_ranges = list(sheet.merged_cells.ranges)
    for mr in merged_ranges:
        if mr.min_col < col_idx and mr.max_col >= col_idx:
            sheet.unmerge_cells(start_row=mr.min_row, start_column=mr.min_col,
                                end_row=mr.max_row, end_column=mr.max_col)
            sheet.merge_cells(start_row=mr.min_row, start_column=mr.min_col,
                              end_row=mr.max_row, end_column=mr.max_col + 1)

# ── Dynamic Mapping Logic ─────────────────────────────────────────────────────

def compile_cmm_files(filepaths):
    """Compile multiple CMM file outputs into a unified in-memory dataset."""
    compiled_data = {}
    summary = []
    
    for fp in filepaths:
        if not os.path.exists(fp):
            continue
        part, rev, serial, meas_list = parse_cmm_file(fp)
        compiled_data.setdefault(serial, []).extend(meas_list)
        
        summary.append({
            "file": os.path.basename(fp),
            "part": part,
            "revision": rev,
            "serial": serial,
            "count": len(meas_list)
        })
        
    return compiled_data, summary

def map_measurements_to_fair(template_path, output_path, compiled_data, inst_no="AS", layout=None):
    """
    Load FAIR/DIP template, fill in CMM measurement values using a config-driven layout.

    Parameters:
        template_path: path to the template xlsx file (or output copy)
        output_path:   path to write the filled output xlsx
        compiled_data: dict mapping serial_number -> list of measurement dicts
        inst_no:       instrument prefix for row filtering (e.g. "AS")
        layout:        optional dict from config.json with column positions and rules
    """
    # ── Resolve layout config (with defaults for backward compatibility) ──
    if layout is None:
        layout = {}
    sr_col        = layout.get("sr_column", 1)
    serial_start  = layout.get("serial_columns_start", 5)
    cfg_inst_col  = layout.get("inst_column", None)          # None = auto-detect
    header_kw     = layout.get("header_keyword", "INST. NO.")
    value_field   = layout.get("value_field", "meas")
    skip_inst     = [s.upper() for s in layout.get("skip_instruments", [])]

    # 1. Snapshot drawings and layout structures
    _preserved_assets = _snapshot_assets(template_path)

    # 2. Load the template using openpyxl
    wb = openpyxl.load_workbook(template_path)
    sheet = wb.active

    # 3. Locate the header row and instrument column
    header_row_idx = None
    inst_col_idx = cfg_inst_col  # may already be set from config

    # Tokenise the header keyword for flexible matching
    kw_tokens = [t.strip().upper() for t in header_kw.replace(".", ". ").split() if t.strip()]

    for r in range(1, 26):
        for c in range(1, sheet.max_column + 1):
            val = sheet.cell(r, c).value
            if val is not None:
                val_str = str(val).strip().upper()
                if all(tok in val_str for tok in kw_tokens):
                    header_row_idx = r
                    if inst_col_idx is None:
                        inst_col_idx = c
                    break
        if header_row_idx:
            break

    # Fallback: if config gave inst_column but we couldn't find the header row,
    # scan using the config column directly
    if not header_row_idx and cfg_inst_col:
        for r in range(1, 26):
            val = sheet.cell(r, cfg_inst_col).value
            if val is not None and any(tok in str(val).strip().upper() for tok in kw_tokens):
                header_row_idx = r
                inst_col_idx = cfg_inst_col
                break

    if not header_row_idx:
        raise ValueError(f"Could not locate header row containing '{header_kw}'.")
    if not inst_col_idx:
        raise ValueError("Could not determine instrument column index.")

    # Build serial prefix pattern from inst_no (e.g. "GH" from config serial_prefix)
    serial_prefix = layout.get("_serial_prefix", "GH")
    serial_re = re.compile(
        rf"^{re.escape(serial_prefix)}[-_:/]?\s*(\d+)", re.IGNORECASE
    )

    # 4. Map serial numbers to column indices with safety checks
    serial_cols = {}       # maps serial_number (e.g. GH131) -> column index
    blank_columns = []     # indices of blank columns in template
    
    for c in range(serial_start, inst_col_idx):
        val = sheet.cell(header_row_idx, c).value
        if val is not None:
            val_str = str(val).strip()
            match = serial_re.match(val_str)
            if match:
                serial_name = f"{serial_prefix.upper()}{match.group(1)}"
                if serial_name in compiled_data:
                    serial_cols[serial_name] = c
                else:
                    print(f"Skipping pre-filled column {val_str}: no loaded CMM data matches this serial.")
            else:
                blank_columns.append(c)
        else:
            blank_columns.append(c)

    # 5. Route unassigned loaded serials to blank columns or dynamically insert new columns
    unassigned_serials = sorted([s for s in compiled_data.keys() if s not in serial_cols])
    
    for serial in unassigned_serials:
        if blank_columns:
            target_col = blank_columns.pop(0)
            serial_cols[serial] = target_col
            digits = re.sub(r"[^\d]", "", serial)
            sheet.cell(row=header_row_idx, column=target_col, value=f"{serial_prefix.upper()}/{digits}")
        else:
            inserted_col_idx = inst_col_idx
            insert_styled_column(sheet, inserted_col_idx, inserted_col_idx - 1)
            
            serial_cols[serial] = inserted_col_idx
            digits = re.sub(r"[^\d]", "", serial)
            sheet.cell(row=header_row_idx, column=inserted_col_idx, value=f"{serial_prefix.upper()}/{digits}")
            inst_col_idx += 1

    # 6. Group compiled measurements for fast routing
    cmm_map = {}
    for serial, measurements in compiled_data.items():
        grouped = {}
        for m in measurements:
            norm = normalize_sr(m['sr_no'])
            if norm:
                grouped.setdefault(norm, []).append(m)
        cmm_map[serial] = grouped

    # 7. Update general header items in rows 1-12 (Identification Nos)
    all_serials = sorted(list(compiled_data.keys()))
    raw_digits = [re.sub(r"[^\d]", "", s) for s in all_serials]
    prefix_upper = serial_prefix.upper()
    
    for r_idx in range(1, 13):
        for c_idx in range(1, sheet.max_column + 1):
            cell = sheet.cell(row=r_idx, column=c_idx)
            if type(cell).__name__ == "MergedCell":
                continue
            val = cell.value
            if not isinstance(val, str):
                continue

            if re.fullmatch(rf"{re.escape(prefix_upper)}/\d+", val.strip()):
                cell.value = f"{prefix_upper}/{raw_digits[0]}"
            elif "Identification Nos" in val:
                cell.value = re.sub(
                    r"(/\s*)[0-9\s,-]+(\s*\.?)$",
                    rf"\g<1>{','.join(raw_digits)}\g<2>",
                    val,
                )

    # Helper: read instrument text supporting merged cells
    def _read_inst(sheet, row, col):
        cell = sheet.cell(row, col)
        if type(cell).__name__ != "MergedCell":
            return str(cell.value or "").strip()
        for mr in sheet.merged_cells.ranges:
            if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
                return str(sheet.cell(mr.min_row, mr.min_col).value or "").strip()
        return ""

    # Helper: decide whether a row should be filled based on its instrument value
    def _should_fill_row(inst_text):
        upper = inst_text.upper()
        return upper == "ASCO07"

    # Helper: extract the target value from a measurement dict
    def _extract_value(m):
        return m.get(value_field)

    mapped_count = 0

    # 8. Map measurements to rows for each active serial column
    for serial_name, col_idx in serial_cols.items():
        if serial_name not in cmm_map:
            continue
        
        serial_cmm = cmm_map[serial_name]
        
        template_entries = []
        for r in range(header_row_idx + 1, sheet.max_row + 1):
            c_val = sheet.cell(row=r, column=col_idx)
            if type(c_val).__name__ == "MergedCell":
                continue
            
            row_inst = _read_inst(sheet, r, inst_col_idx)
            if _should_fill_row(row_inst):
                sr_val = sheet.cell(row=r, column=sr_col).value
                norm_sr = normalize_sr(sr_val)
                if norm_sr:
                    template_entries.append({
                        "row_idx": r,
                        "raw_sr": sr_val,
                        "norm_sr": norm_sr
                    })

        template_by_sr = {}
        for entry in template_entries:
            template_by_sr.setdefault(entry['norm_sr'], []).append(entry)

        for norm_sr, entries in template_by_sr.items():
            direct_matches = []
            child_matches = {}
            
            for cmm_norm, measurements in serial_cmm.items():
                if cmm_norm == norm_sr:
                    direct_matches.extend(measurements)
                elif cmm_norm.startswith(f"{norm_sr}."):
                    child_matches[cmm_norm] = measurements

            num_template_rows = len(entries)

            if len(child_matches) > 0:
                def get_suffix_num(k):
                    suffix = k[len(norm_sr)+1:]
                    try: return float(suffix)
                    except ValueError: return suffix
                sorted_child_keys = sorted(child_matches.keys(), key=get_suffix_num)
                num_children = len(sorted_child_keys)

                if num_template_rows == num_children:
                    for i, entry in enumerate(entries):
                        # Extract drawing nominal
                        r_idx = entry['row_idx']
                        min_val = sheet.cell(row=r_idx, column=3).value
                        max_val = sheet.cell(row=r_idx, column=4).value
                        drg_size = sheet.cell(row=r_idx, column=2).value
                        
                        drg_nom = None
                        if min_val is not None and max_val is not None:
                            try:
                                drg_nom = (float(min_val) + float(max_val)) / 2.0
                            except (ValueError, TypeError):
                                pass
                        if drg_nom is None and drg_size:
                            match = re.search(r'([-+]?\d*\.\d+|\d+)', str(drg_size))
                            if match:
                                drg_nom = float(match.group(1))

                        cmm_key = sorted_child_keys[i]
                        meas_list = child_matches[cmm_key]
                        
                        # Filter by nominal compatibility
                        compatible_meas = []
                        for c in meas_list:
                            cmm_nom = c.get('nominal')
                            if cmm_nom is not None and drg_nom is not None:
                                if abs(float(cmm_nom) - float(drg_nom)) > 1.5:
                                    continue
                            compatible_meas.append(c)

                        val = None
                        for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
                            for c in compatible_meas:
                                if (axis is None or c['axis'] == axis) and _extract_value(c) is not None:
                                    val = _extract_value(c)
                                    break
                            if val is not None: break
                        if val is not None:
                            rounded_val = round(float(val), 3)
                            sheet.cell(row=entry['row_idx'], column=col_idx, value=rounded_val)
                            mapped_count += 1
                else:
                    all_vals = []
                    # Extract drawing nominal from first entry
                    r_idx = entries[0]['row_idx']
                    min_val = sheet.cell(row=r_idx, column=3).value
                    max_val = sheet.cell(row=r_idx, column=4).value
                    drg_size = sheet.cell(row=r_idx, column=2).value
                    
                    drg_nom = None
                    if min_val is not None and max_val is not None:
                        try:
                            drg_nom = (float(min_val) + float(max_val)) / 2.0
                        except (ValueError, TypeError):
                            pass
                    if drg_nom is None and drg_size:
                        match = re.search(r'([-+]?\d*\.\d+|\d+)', str(drg_size))
                        if match:
                            drg_nom = float(match.group(1))

                    for cmm_key in sorted_child_keys:
                        meas_list = child_matches[cmm_key]
                        
                        # Filter by nominal compatibility
                        compatible_meas = []
                        for c in meas_list:
                            cmm_nom = c.get('nominal')
                            if cmm_nom is not None and drg_nom is not None:
                                if abs(float(cmm_nom) - float(drg_nom)) > 1.5:
                                    continue
                            compatible_meas.append(c)

                        val = None
                        for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
                            for c in compatible_meas:
                                if (axis is None or c['axis'] == axis) and _extract_value(c) is not None:
                                    val = _extract_value(c)
                                    break
                            if val is not None: break
                        if val is not None:
                            all_vals.append(val)
                    if all_vals:
                        min_v = round(float(min(all_vals)), 3)
                        max_v = round(float(max(all_vals)), 3)
                        sheet.cell(row=entries[0]['row_idx'], column=col_idx, value=f"{min_v} / {max_v}")
                        mapped_count += 1

            elif len(direct_matches) > 0:
                for entry in entries:
                    # Extract drawing nominal
                    r_idx = entry['row_idx']
                    min_val = sheet.cell(row=r_idx, column=3).value
                    max_val = sheet.cell(row=r_idx, column=4).value
                    drg_size = sheet.cell(row=r_idx, column=2).value
                    
                    drg_nom = None
                    if min_val is not None and max_val is not None:
                        try:
                            drg_nom = (float(min_val) + float(max_val)) / 2.0
                        except (ValueError, TypeError):
                            pass
                    if drg_nom is None and drg_size:
                        match = re.search(r'([-+]?\d*\.\d+|\d+)', str(drg_size))
                        if match:
                            drg_nom = float(match.group(1))

                    # Filter by nominal compatibility
                    compatible_meas = []
                    for c in direct_matches:
                        cmm_nom = c.get('nominal')
                        if cmm_nom is not None and drg_nom is not None:
                            if abs(float(cmm_nom) - float(drg_nom)) > 1.5:
                                continue
                        compatible_meas.append(c)

                    val = None
                    for axis in ["M", "X", "Y", "Z", "TP", "DF", None]:
                        for c in compatible_meas:
                            if (axis is None or c['axis'] == axis) and _extract_value(c) is not None:
                                val = _extract_value(c)
                                break
                        if val is not None: break
                    if val is not None:
                        rounded_val = round(float(val), 3)
                        sheet.cell(row=entry['row_idx'], column=col_idx, value=rounded_val)
                        mapped_count += 1

    # Save to path
    wb.save(output_path)
    _restore_assets(output_path, _preserved_assets)
    return mapped_count
