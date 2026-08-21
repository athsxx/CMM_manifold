"""
Template Analyzer — Auto-detects layout of inspection report templates.

Tier 1: Heuristic detection (always available, zero dependencies)
Tier 2: Local LLM refinement via Ollama (optional, if installed)
"""
import openpyxl
import re
import json
import urllib.request
import urllib.error
from collections import Counter


# ═══════════════════════════════════════════════════════════════════════
#  GRID EXTRACTION
# ═══════════════════════════════════════════════════════════════════════

def extract_template_grid(xlsx_path, max_rows=35):
    """
    Read the first `max_rows` rows of an xlsx template into a structured grid.
    Returns a list of dicts: [{row: int, col: int, value: str}, ...]
    and a plain-text representation for display/LLM input.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    sheet = wb.active
    
    max_col = min(sheet.max_column or 14, 14)  # cap at 14 columns
    
    grid = []
    text_lines = []
    
    for r in range(1, min(max_rows + 1, (sheet.max_row or 0) + 1)):
        row_cells = []
        for c in range(1, max_col + 1):
            cell = sheet.cell(r, c)
            val = cell.value
            if val is not None:
                val_str = str(val).replace('\n', ' ').replace('\r', '').strip()
                if val_str:
                    grid.append({"row": r, "col": c, "value": val_str})
                    row_cells.append(f"C{c}={val_str}")
        if row_cells:
            text_lines.append(f"R{r}: {' | '.join(row_cells)}")
    
    wb.close()
    
    text_repr = "\n".join(text_lines)
    return grid, text_repr


# ═══════════════════════════════════════════════════════════════════════
#  TIER 1: HEURISTIC DETECTION
# ═══════════════════════════════════════════════════════════════════════

# Known instrument ID patterns
_INSTRUMENT_PATTERNS = re.compile(
    r'^(AS[A-Z]{2,}[\d]*|VISUAL|VI|NA|INST\.?\s*NO\.?)$',
    re.IGNORECASE
)

# Known instrument keywords that appear in header cells
_INST_HEADER_KEYWORDS = [
    ("INST", "NO"),
    ("INSTRUMENT", "NO"),
    ("INSTRUMENT",),
]

# Patterns that are clearly NOT instrument values
_SKIP_INSTRUMENT_VALUES = {"VISUAL", "NA", "VI"}


def detect_layout_heuristic(xlsx_path):
    """
    Analyze a template using pattern matching to detect:
    - sr_column: column with sequential SR numbers
    - inst_column: column with instrument IDs
    - serial_columns_start: first column where serial data goes
    - header_keyword: text in the header row for the instrument column
    - skip_instruments: non-measurement instrument values
    
    Returns a layout dict matching the config.json schema.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    sheet = wb.active
    
    max_scan_row = min(sheet.max_row or 50, 50)
    max_col = min(sheet.max_column or 14, 14)
    
    # ── Step 1: Find the instrument header cell ──
    inst_col = None
    header_row = None
    header_keyword = "INST. NO."
    
    for r in range(1, min(26, max_scan_row + 1)):
        for c in range(1, max_col + 1):
            val = sheet.cell(r, c).value
            if val is None:
                continue
            val_upper = str(val).strip().upper().replace('\n', ' ')
            
            for kw_tuple in _INST_HEADER_KEYWORDS:
                if all(kw in val_upper for kw in kw_tuple):
                    inst_col = c
                    header_row = r
                    header_keyword = str(val).strip().replace('\n', ' ')
                    break
            if inst_col:
                break
        if inst_col:
            break
    
    # ── Step 2: Find the SR column ──
    # Look for the column that has sequential integers starting from 0 or 1
    sr_col = None
    if header_row:
        col_scores = {}
        for c in range(1, min(5, max_col + 1)):  # SR is usually in first 4 cols
            values = []
            for r in range(header_row + 1, min(header_row + 20, max_scan_row + 1)):
                val = sheet.cell(r, c).value
                if val is not None:
                    try:
                        values.append(int(float(val)))
                    except (ValueError, TypeError):
                        pass
            
            if len(values) >= 3:
                # Check if values are roughly sequential
                sorted_vals = sorted(values)
                diffs = [sorted_vals[i+1] - sorted_vals[i] for i in range(len(sorted_vals)-1)]
                avg_diff = sum(diffs) / len(diffs) if diffs else 999
                if 0.5 <= avg_diff <= 2.0:
                    col_scores[c] = len(values)
        
        if col_scores:
            sr_col = max(col_scores, key=col_scores.get)
    
    if sr_col is None:
        sr_col = 1  # default fallback
    
    # ── Step 3: Find serial columns ──
    # Look for columns in the header row with serial patterns (GH/xxx, or similar)
    serial_start = None
    serial_prefix = "GH"
    
    if header_row:
        for c in range(sr_col + 1, inst_col or max_col + 1):
            val = sheet.cell(header_row, c).value
            if val is not None:
                val_str = str(val).strip()
                # Check for serial patterns like "GH/131", "SL/001", etc.
                match = re.match(r'^([A-Z]{2,4})[-_:/]\s*\d+', val_str, re.IGNORECASE)
                if match:
                    if serial_start is None:
                        serial_start = c
                        serial_prefix = match.group(1).upper()
                    continue
                # Also check for "COMPONENT IDENTIFICATION" which precedes serials
                if "COMPONENT" in val_str.upper() or "IDENTIFICATION" in val_str.upper():
                    serial_start = c
    
    if serial_start is None:
        # Fallback: serials typically start after tolerance columns
        serial_start = 5
    
    # ── Step 4: Detect skip instruments ──
    skip_instruments = set()
    instrument_prefix = None
    
    if inst_col and header_row:
        inst_values = Counter()
        for r in range(header_row + 1, max_scan_row + 1):
            cell = sheet.cell(r, inst_col)
            if cell.value is not None and str(type(cell).__name__) != "MergedCell":
                val_str = str(cell.value).strip().upper().replace('\n', ' ')
                if val_str and len(val_str) < 30:  # skip long text
                    inst_values[val_str] += 1
        
        # Find the most common instrument prefix
        # Count all 2-letter and 3-letter alphabetic prefixes
        prefix_counts = Counter()
        for val in inst_values:
            match_2 = re.match(r'^([A-Z]{2})', val)
            if match_2:
                prefix_counts[match_2.group(1)] += inst_values[val]
            match_3 = re.match(r'^([A-Z]{3})', val)
            if match_3:
                prefix_counts[match_3.group(1)] += inst_values[val]
        
        if prefix_counts:
            p2_candidates = Counter({k: v for k, v in prefix_counts.items() if len(k) == 2})
            if p2_candidates:
                p2, p2_count = p2_candidates.most_common(1)[0]
                p3_candidates = Counter({k: v for k, v in prefix_counts.items() if len(k) == 3 and k.startswith(p2)})
                if p3_candidates:
                    p3, p3_count = p3_candidates.most_common(1)[0]
                    if p3_count >= 0.8 * p2_count:
                        instrument_prefix = p3
                    else:
                        instrument_prefix = p2
                else:
                    instrument_prefix = p2
            else:
                instrument_prefix = prefix_counts.most_common(1)[0][0]
        
        # Everything that doesn't start with the dominant prefix is a skip
        for val in inst_values:
            if instrument_prefix and not val.startswith(instrument_prefix):
                # Only add clean, short values
                clean = val.split('\\')[0].split('\n')[0].strip()
                if clean and len(clean) < 15:
                    skip_instruments.add(clean)
    
    if instrument_prefix is None:
        instrument_prefix = "AS"
    
    wb.close()
    
    layout = {
        "sr_column": sr_col,
        "serial_columns_start": serial_start,
        "inst_column": inst_col or 10,
        "header_keyword": header_keyword,
        "value_field": "meas",
        "skip_instruments": sorted(list(skip_instruments))
    }
    
    detected = {
        "instrument_prefix": instrument_prefix,
        "serial_prefix": serial_prefix,
        "layout": layout,
        "_confidence": "heuristic",
        "_header_row_found": header_row
    }
    
    return detected


# ═══════════════════════════════════════════════════════════════════════
#  TIER 2: LOCAL LLM VIA OLLAMA
# ═══════════════════════════════════════════════════════════════════════

OLLAMA_URL = "http://localhost:11434"
DEFAULT_MODEL = "gemma3:4b"


def is_ollama_available(timeout=2):
    """Check if Ollama is running on localhost."""
    try:
        req = urllib.request.Request(f"{OLLAMA_URL}/api/tags", method="GET")
        resp = urllib.request.urlopen(req, timeout=timeout)
        data = json.loads(resp.read())
        models = [m.get("name", "") for m in data.get("models", [])]
        return True, models
    except (urllib.error.URLError, ConnectionRefusedError, OSError, Exception):
        return False, []


def detect_layout_ollama(xlsx_path, model=DEFAULT_MODEL, timeout=60):
    """
    Use a local Ollama LLM to analyze template layout.
    Returns the same layout dict format as heuristic, or None on failure.
    """
    available, models = is_ollama_available()
    if not available:
        return None, "Ollama is not running. Start it with: ollama serve"
    
    # Check if the requested model is available
    model_found = any(model in m for m in models)
    if not model_found:
        return None, f"Model '{model}' not found. Available: {', '.join(models)}"
    
    # Extract grid
    grid, text_repr = extract_template_grid(xlsx_path, max_rows=35)
    
    # Build prompt
    prompt = f"""You are analyzing an industrial inspection report template (Excel spreadsheet).
Given this text grid of the first 35 rows, identify the column layout.

TEMPLATE GRID:
{text_repr}

Analyze the grid and return ONLY a JSON object with these fields:
- "sr_column": integer, which column number contains sequential SR/dimension numbers (usually 1)
- "serial_columns_start": integer, which column number is the FIRST serial/component data column (e.g. where "GH/131" appears)
- "inst_column": integer, which column contains instrument IDs (like ASCO07, VISUAL, etc.)
- "header_keyword": string, the exact text in the header cell for the instrument column
- "value_field": string, always "meas"
- "skip_instruments": array of strings, instrument values that are NOT actual measurement instruments (like "VISUAL", "NA", "VI")
- "instrument_prefix": string, the common 2-3 letter prefix shared by most instrument IDs (e.g. "AS")
- "serial_prefix": string, the prefix used for serial numbers (e.g. "GH")

Return ONLY valid JSON, no markdown, no explanation."""

    # Call Ollama
    payload = json.dumps({
        "model": model,
        "prompt": prompt,
        "stream": False,
        "options": {"temperature": 0.1, "num_predict": 500}
    }).encode("utf-8")
    
    try:
        req = urllib.request.Request(
            f"{OLLAMA_URL}/api/generate",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        resp = urllib.request.urlopen(req, timeout=timeout)
        result = json.loads(resp.read())
        response_text = result.get("response", "")
        
        # Extract JSON from response (handle markdown wrapping)
        json_match = re.search(r'\{[^{}]*\}', response_text, re.DOTALL)
        if not json_match:
            return None, f"LLM did not return valid JSON. Response: {response_text[:200]}"
        
        parsed = json.loads(json_match.group())
        
        # Validate required fields
        required = ["sr_column", "serial_columns_start", "inst_column"]
        for field in required:
            if field not in parsed:
                return None, f"LLM response missing required field: {field}"
            if not isinstance(parsed[field], int):
                return None, f"Field '{field}' must be an integer, got: {parsed[field]}"
        
        # Build the layout dict
        layout = {
            "sr_column": parsed["sr_column"],
            "serial_columns_start": parsed["serial_columns_start"],
            "inst_column": parsed["inst_column"],
            "header_keyword": parsed.get("header_keyword", "INST. NO."),
            "value_field": parsed.get("value_field", "meas"),
            "skip_instruments": parsed.get("skip_instruments", [])
        }
        
        detected = {
            "instrument_prefix": parsed.get("instrument_prefix", "AS"),
            "serial_prefix": parsed.get("serial_prefix", "GH"),
            "layout": layout,
            "_confidence": "ollama",
            "_model": model
        }
        
        return detected, None
        
    except json.JSONDecodeError as e:
        return None, f"Failed to parse LLM JSON: {e}"
    except urllib.error.URLError as e:
        return None, f"Ollama connection error: {e}"
    except Exception as e:
        return None, f"Ollama error: {e}"


# ═══════════════════════════════════════════════════════════════════════
#  COMBINED ANALYSIS
# ═══════════════════════════════════════════════════════════════════════

def analyze_template(xlsx_path, use_ollama=True, ollama_model=DEFAULT_MODEL):
    """
    Run combined template analysis:
    1. Always run heuristic detection (Tier 1)
    2. Optionally refine with Ollama (Tier 2)
    
    Returns: (result_dict, tier_used: str, error_msg: str or None)
    """
    # Tier 1: Heuristic (always)
    heuristic_result = detect_layout_heuristic(xlsx_path)
    tier_used = "heuristic"
    error_msg = None
    
    if not use_ollama:
        return heuristic_result, tier_used, None
    
    # Tier 2: Ollama (optional)
    ollama_result, ollama_error = detect_layout_ollama(xlsx_path, model=ollama_model)
    
    if ollama_result is not None:
        tier_used = "ollama"
        # Merge: prefer Ollama values but keep heuristic as fallback
        merged = {**heuristic_result}
        merged["instrument_prefix"] = ollama_result.get("instrument_prefix", merged["instrument_prefix"])
        merged["serial_prefix"] = ollama_result.get("serial_prefix", merged["serial_prefix"])
        merged["layout"] = ollama_result.get("layout", merged["layout"])
        merged["_confidence"] = "ollama_enhanced"
        merged["_model"] = ollama_result.get("_model", ollama_model)
        return merged, tier_used, None
    else:
        error_msg = ollama_error
        # Ollama failed, return heuristic result
        return heuristic_result, "heuristic", f"Ollama unavailable ({ollama_error}), using heuristic"


def build_config_json(customer_name, detected_result):
    """
    Build a complete config.json dict from analysis results.
    """
    return {
        "customer_name": customer_name,
        "instrument_prefix": detected_result.get("instrument_prefix", "AS"),
        "serial_prefix": detected_result.get("serial_prefix", "GH"),
        "layout": detected_result.get("layout", {})
    }
