/**
 * cmm-parser.js
 * ─────────────
 * Parses CMM SETUP Excel files (PC-DMIS export format) using SheetJS.
 *
 * File structure in SheetJS (0-indexed):
 *   Header/Unit row:  ["SR NO -1", "UNITS", "MM", ...]
 *   Columns row:      ["DIMENSION", "DESCRIPTION", "FEATURE", "AXIS", "SEGMENT", " NOMINAL ", "MEAS", "+TOL", "-TOL", "BONUS", " DEV "]
 *   Data row:         ["SR NO -1", "Dimension Location...", "CIR 25", "X", null, 144.5, 144.4848, 0.2, 0.2, null, -0.0152]
 *
 * Dynamic column detection handles both 0-offset and 1-offset (if col A is blank):
 *   col_offset = 0: col 0 = SR NO, col 3 = AXIS, col 5 = NOMINAL, col 6 = MEAS, col 10 = DEV
 *   col_offset = 1: col 1 = SR NO, col 4 = AXIS, col 6 = NOMINAL, col 7 = MEAS, col 11 = DEV
 */

/**
 * Extract the GH serial number from a filename.
 * Strips leading zeros: GH0602 → GH602, GH602 → GH602.
 * @param {string} filename
 * @returns {string|null}
 */
function extractSerial(filename) {
  if (!filename) return null;
  const m = filename.match(/GH[-_]?\s*0*(\d+)/i);
  if (m) return 'GH' + m[1];
  return null;
}

/**
 * Determine the sheet to parse. PC-DMIS exports as "PCDmisExcel1" or falls back to active.
 */
function getSheet(workbook) {
  const preferred = 'PCDmisExcel1';
  if (workbook.SheetNames.includes(preferred)) return workbook.Sheets[preferred];
  if (workbook.SheetNames.length > 0) return workbook.Sheets[workbook.SheetNames[0]];
  return null;
}

/**
 * Main parse function.
 * @param {ArrayBuffer} arrayBuffer  - raw file bytes
 * @param {string} filename          - original filename (for serial extraction)
 * @returns {{ serial: string|null, measurements: Array }}
 */
function parseCMMFile(arrayBuffer, filename) {
  const XLSX = (typeof window !== 'undefined' && window.XLSX) || (typeof global !== 'undefined' && global.window && global.window.XLSX) || require('xlsx');

  const workbook = XLSX.read(arrayBuffer, { type: 'array' });
  const sheet = getSheet(workbook);
  if (!sheet) return { serial: extractSerial(filename), measurements: [] };

  const data = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null,
  });

  const serial = extractSerial(filename);
  const measurements = [];

  const toNum = (v) => {
    if (v === null || v === undefined || v === '') return null;
    const n = parseFloat(v);
    return isNaN(n) ? null : n;
  };

  // Helper to test if a string starts with "SR NO"
  const isSR = (val) => typeof val === 'string' && /^SR\s*NO/i.test(val.trim());

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length === 0) continue;

    // Detect column offset (col 0 or col 1)
    let colOffset = -1;
    let srLabel = null;

    if (isSR(row[0])) {
      colOffset = 0;
      srLabel = String(row[0]).trim();
    } else if (isSR(row[1])) {
      colOffset = 1;
      srLabel = String(row[1]).trim();
    }

    if (colOffset < 0 || !srLabel) continue;

    const colAxis = colOffset + 3;
    const colNom  = colOffset + 5;
    const colMeas = colOffset + 6;
    const colDev  = colOffset + 10;
    const colDesc = colOffset + 1;
    const colFeat = colOffset + 2;

    const isMeasurementRow = (r) => {
      if (!r) return false;
      const axis = r[colAxis];
      const meas = r[colMeas];
      const nom  = r[colNom];
      return axis !== null && axis !== undefined && (meas !== null || nom !== null);
    };

    // Case 1: Current row is already a measurement row
    if (isMeasurementRow(row)) {
      measurements.push({
        srLabel,
        axis: row[colAxis] ? String(row[colAxis]).trim() : null,
        nominal: toNum(row[colNom]),
        meas: toNum(row[colMeas]),
        deviation: toNum(row[colDev]),
        description: row[colDesc] ? String(row[colDesc]).trim() : null,
        feature: row[colFeat] ? String(row[colFeat]).trim() : null,
      });
      continue;
    }

    // Case 2: Scan subsequent rows for the data row under this SR header
    for (let j = i + 1; j < Math.min(i + 6, data.length); j++) {
      const sub = data[j];
      if (!sub) continue;

      const subLabel = sub[colOffset];
      if (isMeasurementRow(sub) && (subLabel === srLabel || String(subLabel || '').trim() === srLabel)) {
        measurements.push({
          srLabel,
          axis: sub[colAxis] ? String(sub[colAxis]).trim() : null,
          nominal: toNum(sub[colNom]),
          meas: toNum(sub[colMeas]),
          deviation: toNum(sub[colDev]),
          description: sub[colDesc] ? String(sub[colDesc]).trim() : null,
          feature: sub[colFeat] ? String(sub[colFeat]).trim() : null,
        });
        break;
      }

      // If we hit another new SR label, stop searching
      if (subLabel && isSR(subLabel) && String(subLabel).trim() !== srLabel) {
        break;
      }
    }
  }

  return { serial, measurements };
}

/**
 * Build a Map<normalizedSRKey, Array<measurement>> from parsed measurements.
 */
function buildCMMMap(measurements) {
  const normFunc = (typeof normalizeSR !== 'undefined') ? normalizeSR : (typeof require !== 'undefined' ? require('./sr-matcher').normalizeSR : null);
  const map = new Map();
  for (const m of measurements) {
    const key = normFunc ? normFunc(m.srLabel) : String(m.srLabel).toLowerCase().replace(/^sr\s*no\s*/i, '').replace(/[-]/g, '.').trim();
    if (!key) continue;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(m);
  }
  return map;
}

/**
 * Parse multiple CMM files and return a Map<serial, cmmMap>.
 * @param {Array<{arrayBuffer, filename}>} files
 * @returns {{ serialMap: Map<string, Map<string, Array>>, log: string[] }}
 */
function parseAllCMMFiles(files) {
  const result = new Map(); // serial → cmmMap
  const log = [];

  for (const { arrayBuffer, filename } of files) {
    try {
      const { serial, measurements } = parseCMMFile(arrayBuffer, filename);
      if (!serial) {
        log.push(`⚠ Could not extract GH serial from: ${filename}`);
        continue;
      }
      if (measurements.length === 0) {
        log.push(`⚠ No measurements found in: ${filename}`);
        continue;
      }
      const cmmMap = buildCMMMap(measurements);
      // Merge if same serial appears in multiple files (SETUP 1 + SETUP 2)
      if (result.has(serial)) {
        const existing = result.get(serial);
        for (const [k, v] of cmmMap.entries()) {
          if (existing.has(k)) {
            existing.get(k).push(...v);
          } else {
            existing.set(k, v);
          }
        }
      } else {
        result.set(serial, cmmMap);
      }
      log.push(`✓ ${filename} → ${serial} (${measurements.length} measurements)`);
    } catch (err) {
      log.push(`✗ Error parsing ${filename}: ${err.message}`);
    }
  }

  return { serialMap: result, log };
}

if (typeof module !== 'undefined') {
  module.exports = { parseCMMFile, buildCMMMap, parseAllCMMFiles, extractSerial };
}
