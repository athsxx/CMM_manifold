"""
xml_row_inserter.py
───────────────────
Inserts rows into an xlsx file by editing sheet1.xml directly inside the ZIP.
Uses only Python stdlib (no lxml needed).

Preserves ALL template content:
  • images / drawings  (separate ZIP entries — never touched)
  • page breaks        (updated correctly in <rowBreaks>)
  • merged cells       (updated correctly in <mergeCells>)
  • print areas, named ranges, styles, shared strings  (all untouched)
"""

from __future__ import annotations
import os
import re
import zipfile
import xml.etree.ElementTree as ET

# ── Register every Excel namespace so ET preserves them on round-trip ─────────
_NSMAP = {
    "":      "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r":     "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc":    "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "xr":    "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "xr2":   "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
    "xr3":   "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
}
for _prefix, _uri in _NSMAP.items():
    ET.register_namespace(_prefix, _uri)

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

def _tag(name: str) -> str:
    return f"{{{_NS}}}{name}"


# ── Cell address helpers ──────────────────────────────────────────────────────
_COL_RE = re.compile(r"([A-Z]+)(\d+)")

def _col_letter(n: int) -> str:
    """1-based column index → Excel column letter (1→A, 26→Z, 27→AA …)."""
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s

def _col_index(letters: str) -> int:
    """Excel column letter → 1-based index (A→1, Z→26, AA→27 …)."""
    result = 0
    for ch in letters.upper():
        result = result * 26 + (ord(ch) - 64)
    return result

def _bump_cell_ref(ref: str, delta: int) -> str:
    """Increase the row number in a cell ref by delta.  'E14' → 'E22'."""
    m = _COL_RE.fullmatch(ref)
    if not m:
        return ref
    return f"{m.group(1)}{int(m.group(2)) + delta}"

def _bump_range_ref(rng: str, at_row: int, delta: int) -> str:
    """
    Bump row numbers in a range like 'A14:J14'.
    Only addresses whose row >= at_row are incremented.
    """
    parts = rng.split(":")
    bumped = []
    for part in parts:
        m = _COL_RE.fullmatch(part.strip())
        if m and int(m.group(2)) >= at_row:
            bumped.append(f"{m.group(1)}{int(m.group(2)) + delta}")
        else:
            bumped.append(part)
    return ":".join(bumped)


# ── Build a child <row> element ───────────────────────────────────────────────
def _build_child_row(row_num: int, sr_label: str, meas_val: float,
                     inst_no: str, style_ids: dict) -> ET.Element:
    """
    Build a minimal <row> element for one child measurement row.
    Writes:  Col A = SR label,  Col E = measured value,  Col J = INST.NO
    """
    row_el = ET.Element(_tag("row"))
    row_el.set("r", str(row_num))

    def _cell(col_idx: int, value, is_str: bool, style_id=None):
        ref = f"{_col_letter(col_idx)}{row_num}"
        c = ET.SubElement(row_el, _tag("c"))
        c.set("r", ref)
        if style_id:
            c.set("s", str(style_id))
        if is_str:
            c.set("t", "inlineStr")
            is_el = ET.SubElement(c, _tag("is"))
            t_el  = ET.SubElement(is_el, _tag("t"))
            t_el.text = str(value)
        else:
            v_el = ET.SubElement(c, _tag("v"))
            v_el.text = str(value)

    _cell(1,  sr_label,                   is_str=True,  style_id=style_ids.get("A"))
    _cell(5,  round(float(meas_val), 3),  is_str=False, style_id=style_ids.get("E"))
    _cell(10, inst_no,                    is_str=True,  style_id=style_ids.get("J"))

    return row_el


def _get_style_ids(parent_row_el: ET.Element) -> dict:
    """Return s= attribute values for columns A(1), E(5), J(10)."""
    ids: dict = {}
    col_map = {1: "A", 5: "E", 10: "J"}
    for c in parent_row_el.findall(_tag("c")):
        ref = c.get("r", "")
        m   = _COL_RE.match(ref)
        if m:
            col_i = _col_index(m.group(1))
            if col_i in col_map:
                s = c.get("s")
                if s:
                    ids[col_map[col_i]] = s
    return ids


# ── Main public function ──────────────────────────────────────────────────────
def insert_rows_into_xlsx(
    xlsx_path: str,
    insertions: list[dict],
    sheet_name: str = "sheet1",
) -> None:
    """
    Surgically insert rows inside the xlsx ZIP by editing only sheet1.xml.
    All other ZIP entries (images, drawings, rels, styles …) are copied as-is.

    insertions — list of dicts, each:
        {
          "after_row":  <int>,       # insert AFTER this 1-based row number
          "child_rows": [            # rows to insert
            {"sr": "7.1", "meas": 9.504, "inst_no": "ASCO07"},
            ...
          ]
        }
    """
    if not insertions:
        return

    sheet_key = f"xl/worksheets/{sheet_name}.xml"

    # 1. Read sheet XML
    with zipfile.ZipFile(xlsx_path, "r") as z:
        raw_xml = z.read(sheet_key)

    root = ET.fromstring(raw_xml)
    sheet_data = root.find(_tag("sheetData"))
    if sheet_data is None:
        return

    # 2. Build row-number → element map
    def _build_row_map():
        return {int(r.get("r", 0)): r
                for r in sheet_data.findall(_tag("row"))}

    row_map = _build_row_map()

    # 3. Sort insertions ascending; process in REVERSE so lower rows don't
    #    invalidate the indices of higher rows.
    all_sorted = sorted(insertions, key=lambda x: x["after_row"])

    for spec in reversed(all_sorted):
        after_row   = spec["after_row"]
        child_specs = spec["child_rows"]
        delta       = len(child_specs)
        if delta == 0:
            continue

        parent_el = row_map.get(after_row)
        style_ids = _get_style_ids(parent_el) if parent_el is not None else {}

        # a) Bump all rows AFTER insertion point
        for row_el in sheet_data.findall(_tag("row")):
            rnum = int(row_el.get("r", 0))
            if rnum > after_row:
                row_el.set("r", str(rnum + delta))
                for c in row_el.findall(_tag("c")):
                    c.set("r", _bump_cell_ref(c.get("r", ""), delta))

        # b) Find insertion index in sheet_data children
        children = list(sheet_data)
        insert_idx = len(children)
        for i, child in enumerate(children):
            if child.get("r") == str(after_row):
                insert_idx = i + 1
                break

        # c) Insert child row elements
        for i, child_spec in enumerate(child_specs):
            child_el = _build_child_row(
                row_num   = after_row + 1 + i,
                sr_label  = child_spec["sr"],
                meas_val  = child_spec["meas"],
                inst_no   = child_spec["inst_no"],
                style_ids = style_ids,
            )
            sheet_data.insert(insert_idx + i, child_el)

        row_map = _build_row_map()   # refresh after changes

    # 4. Update <mergeCells>
    merge_cells_el = root.find(_tag("mergeCells"))
    if merge_cells_el is not None:
        for mc in merge_cells_el.findall(_tag("mergeCell")):
            ref = mc.get("ref", "")
            new_ref = ref
            cumulative = 0
            for spec in all_sorted:
                at = spec["after_row"] + cumulative
                d  = len(spec["child_rows"])
                new_ref = _bump_range_ref(new_ref, at + 1, d)
                cumulative += d
            mc.set("ref", new_ref)

    # 5. Update <rowBreaks> (page breaks)
    row_breaks_el = root.find(_tag("rowBreaks"))
    if row_breaks_el is not None:
        for brk in row_breaks_el.findall(_tag("brk")):
            brk_row = int(brk.get("id", 0))
            cumulative = 0
            for spec in all_sorted:
                at = spec["after_row"] + cumulative
                d  = len(spec["child_rows"])
                if brk_row > at:
                    brk_row += d
                cumulative += d
            brk.set("id", str(brk_row))

    # 6. Write modified XML back into a new ZIP (only sheet1.xml replaced)
    new_xml = ET.tostring(root, encoding="unicode")
    # Prepend XML declaration that Excel expects
    new_xml_bytes = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                     + new_xml).encode("utf-8")

    tmp_path = xlsx_path + ".__xmlfix__"
    with zipfile.ZipFile(xlsx_path, "r") as zin, \
         zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            if info.filename == sheet_key:
                zout.writestr(info, new_xml_bytes)
            else:
                zout.writestr(info, zin.read(info.filename))

    os.replace(tmp_path, xlsx_path)
