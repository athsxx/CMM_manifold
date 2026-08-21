/**
 * sr-matcher.js
 * ─────────────
 * Normalizes SR numbers from both CMM SETUP files and the DIP output template
 * into a common dot-separated key for reliable matching.
 *
 * Observed patterns:
 *   CMM:      "SR NO 241-1"  → "241.1"    (child SR)
 *             "SR NO -1"     → "1"         (leading dash = negative indicator, stripped)
 *             "SR NO -7-3"   → "7.3"       (parent 7, child 3)
 *             "SR NO -16-2"  → "16.2"
 *             "SR NO 6"      → "6"
 *             "SR NO-141"    → "141"        (SETUP 2 format, no space before dash)
 *             "SR NO-174"    → "174"
 *   Template: 1  (integer)   → "1"
 *             7              → "7"
 *             16             → "16"
 */

/**
 * Normalize any SR value to a dot-separated lowercase string key.
 * @param {any} srVal - raw SR value from CMM or template
 * @returns {string}
 */
function normalizeSR(srVal) {
  if (srVal === null || srVal === undefined) return '';

  // If it's a number (from template column A), just stringify directly
  if (typeof srVal === 'number') {
    // Integer → "7", float → "7.3" (unlikely in template but handle anyway)
    const s = srVal === Math.floor(srVal) ? String(Math.floor(srVal)) : String(srVal);
    return s.toLowerCase();
  }

  let s = String(srVal).trim();

  // Remove "SR NO" prefix (with optional space and optional leading dash)
  // Handles: "SR NO 241-1", "SR NO-141", "SR NO -7-3", "SR NO -1"
  s = s.replace(/^SR\s*NO\s*/i, '');

  // Strip any remaining leading whitespace or dots
  s = s.trim();

  // Now s might look like: "241-1", "-1", "-7-3", "6", "-141"
  // A leading dash is NOT a negative sign — it's part of the SR numbering convention.
  // Strip it.
  if (s.startsWith('-')) {
    s = s.slice(1);
  }
  s = s.trim();

  // Replace remaining hyphens with dots (child separator)
  // "7-3" → "7.3", "16-2" → "16.2", "45-1" → "45.1"
  s = s.replace(/-/g, '.');

  // Remove any trailing dots
  s = s.replace(/\.+$/, '');

  return s.toLowerCase();
}

/**
 * Extract the parent SR key from a normalized key.
 * "7.3" → "7"
 * "16.2" → "16"
 * "241.1" → "241"
 * "6" → "6"
 */
function parentKey(normKey) {
  const dot = normKey.indexOf('.');
  return dot >= 0 ? normKey.slice(0, dot) : normKey;
}

/**
 * Given a normalized template SR key, find all matching CMM measurements.
 *
 * Matching rules (in priority order):
 *  1. Direct match: cmm key === template key
 *  2. Child match:  cmm key starts with "<template_key>."
 *     → if ONE template row, collapse all children to min/max range string
 *     → if multiple template rows (same parent), assign in sorted child order
 *
 * @param {string} tmplKey   - normalized template SR key
 * @param {Map<string, Array>} cmmMap - map of normKey → [{meas, nominal, axis, label}]
 * @returns {{ type: 'direct'|'children'|'none', matches: Array, childKeys: string[] }}
 */
function findMatches(tmplKey, cmmMap) {
  // 1. Direct match
  if (cmmMap.has(tmplKey)) {
    return { type: 'direct', matches: cmmMap.get(tmplKey), childKeys: [] };
  }

  // 2. Child match — find all CMM keys that start with "<tmplKey>."
  const prefix = tmplKey + '.';
  const childKeys = [];
  for (const k of cmmMap.keys()) {
    if (k.startsWith(prefix)) childKeys.push(k);
  }

  if (childKeys.length > 0) {
    // Sort children numerically by suffix
    childKeys.sort((a, b) => {
      const sa = a.slice(prefix.length);
      const sb = b.slice(prefix.length);
      const na = parseFloat(sa);
      const nb = parseFloat(sb);
      if (!isNaN(na) && !isNaN(nb)) return na - nb;
      return sa.localeCompare(sb);
    });
    return { type: 'children', matches: [], childKeys };
  }

  return { type: 'none', matches: [], childKeys: [] };
}

/**
 * Pick the best measured value from a list of measurement entries.
 * Priority: axis M → X → Y → Z → TP → DF → any
 * Also filters by nominal proximity if drawing nominal is available.
 *
 * @param {Array} measurements  - [{meas, nominal, axis}]
 * @param {number|null} drwNom  - drawing nominal (from template tmin+tmax / 2)
 * @returns {number|null}
 */
function pickBestMeas(measurements, drwNom = null) {
  const AXIS_PRIORITY = ['M', 'X', 'Y', 'Z', 'TP', 'DF'];

  // Filter by nominal compatibility (±1.5mm tolerance)
  let compatible = measurements;
  if (drwNom !== null && !isNaN(drwNom)) {
    const filtered = measurements.filter(m => {
      if (m.nominal === null || m.nominal === undefined) return true;
      const nom = parseFloat(m.nominal);
      if (isNaN(nom)) return true;
      return Math.abs(nom - drwNom) <= 1.5;
    });
    if (filtered.length > 0) compatible = filtered;
  }

  // Try preferred axes first
  for (const axis of AXIS_PRIORITY) {
    for (const m of compatible) {
      if (m.axis === axis && m.meas !== null && m.meas !== undefined) {
        return parseFloat(m.meas);
      }
    }
  }
  // Fallback: any measurement
  for (const m of compatible) {
    if (m.meas !== null && m.meas !== undefined) return parseFloat(m.meas);
  }
  return null;
}

if (typeof module !== 'undefined') {
  module.exports = { normalizeSR, parentKey, findMatches, pickBestMeas };
}
