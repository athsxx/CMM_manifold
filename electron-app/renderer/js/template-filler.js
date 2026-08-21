/**
 * template-filler.js
 * ──────────────────
 * Phase 1 ONLY: READ the template to locate which (row, col) cells to fill.
 *
 * Phase 2 (writing output) is done entirely in the main process via the
 * 'fill-template' IPC handler, which does surgical ZIP surgery so that:
 *   - Every image / logo / drawing is preserved byte-for-byte
 *   - Every cell style, merged cell, border, font is untouched
 *   - ONLY the specific measurement <v> nodes are updated in the sheet XML
 *
 * Returns: { fills, stats, log }
 *   fills  = array of { sheetEntry, row, col, value, isText }
 *   stats  = summary object
 *   log    = string[] of diagnostic messages
 */

const _norm       = (typeof normalizeSR   !== 'undefined') ? normalizeSR   : require('./sr-matcher').normalizeSR;
const _parentKey  = (typeof parentKey     !== 'undefined') ? parentKey     : require('./sr-matcher').parentKey;
const _findMatches= (typeof findMatches   !== 'undefined') ? findMatches   : require('./sr-matcher').findMatches;
const _pickBestMeas=(typeof pickBestMeas  !== 'undefined') ? pickBestMeas  : require('./sr-matcher').pickBestMeas;

const INST_FILTER = 'ASCO07';

/**
 * Compute the fills array from the template and CMM data.
 * Does NOT write any file — returns only the fills list.
 *
 * @param {ArrayBuffer} templateBuffer
 * @param {Map<string, Map>} serialMap
 * @returns {{ fills: Array, stats: Object, log: string[] }}
 */
function computeFills(templateBuffer, serialMap) {
  const XLSX = window.XLSX;
  const log = [];
  const stats = { totalASCO07: 0, filled: 0, skipped: 0, serialsFilled: [] };
  const fills = [];

  // Read workbook structure (read-only — no write back via SheetJS)
  const wb = XLSX.read(templateBuffer, { type: 'array', cellStyles: true, cellNF: true });

  const sheet1Name = wb.SheetNames.includes('Sheet1') ? 'Sheet1' : wb.SheetNames[0];
  const ws = wb.Sheets[sheet1Name];

  // Determine which xl/worksheets/sheetN.xml this corresponds to
  // wb.Workbook.Sheets[i].name === sheet1Name → sheet index (1-based) → sheetN.xml
  let sheetFileEntry = 'xl/worksheets/sheet1.xml'; // safe default
  if (wb.Workbook && wb.Workbook.Sheets) {
    const idx = wb.Workbook.Sheets.findIndex(s => s.name === sheet1Name);
    if (idx >= 0) sheetFileEntry = `xl/worksheets/sheet${idx + 1}.xml`;
  }

  const range = XLSX.utils.decode_range(ws['!ref'] || 'A1:K1000');
  const maxRow = range.e.r + 1;
  const maxCol = range.e.c + 1;

  // ── Step 1: Locate header row (INST. NO.) and GH/NNN column positions ────────
  let headerRowIdx = -1;
  let instColIdx   = -1;
  const serialCols = new Map(); // "GH602" → 1-based col index

  for (let r = 1; r <= Math.min(30, maxRow); r++) {
    for (let c = 1; c <= maxCol; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })];
      if (!cell || cell.v == null) continue;
      const val = String(cell.v).trim().toUpperCase();
      if (val.includes('INST') && val.includes('NO')) {
        headerRowIdx = r;
        instColIdx   = c;
        break;
      }
    }
    if (headerRowIdx > 0) break;
  }

  if (headerRowIdx < 0) {
    return { fills: null, stats, log: ['✗ Could not find INST. NO. header row in template.'] };
  }

  log.push(`✓ Header row: ${headerRowIdx}, INST. NO. column: ${instColIdx}`);

  for (let c = 1; c <= maxCol; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: headerRowIdx - 1, c: c - 1 })];
    if (!cell || cell.v == null) continue;
    const val = String(cell.v).trim();
    const m = val.match(/^GH[\\/\-_]?\s*0*(\d+)/i);
    if (m) {
      const serial = 'GH' + m[1];
      serialCols.set(serial, c);
      log.push(`  Column ${c}: ${val} → serial ${serial}`);
    }
  }

  if (serialCols.size === 0) {
    return { fills: null, stats, log: [...log, '✗ No GH/NNN serial columns found in template header row.'] };
  }

  // ── Step 2: Collect ASCO07 rows (including multi-row merged typical entries) ──
  const mergedParentMap = new Map();
  if (ws['!merges']) {
    for (const m of ws['!merges']) {
      if (m.s.c === 0 && m.s.r !== m.e.r) {
        const parentRow = m.s.r + 1;
        for (let r = m.s.r + 1; r <= m.e.r; r++) {
          mergedParentMap.set(r + 1, parentRow);
        }
      }
    }
  }

  const asco07Rows = [];

  for (let r = headerRowIdx + 1; r <= maxRow; r++) {
    const parentRow = mergedParentMap.get(r) || r;
    const isMergedChild = (parentRow !== r);

    const instCell = ws[XLSX.utils.encode_cell({ r: parentRow - 1, c: instColIdx - 1 })];
    if (!instCell || !instCell.v) continue;
    if (String(instCell.v).trim().toUpperCase() !== INST_FILTER) continue;

    const srCell = ws[XLSX.utils.encode_cell({ r: parentRow - 1, c: 0 })];
    const srRaw  = srCell ? srCell.v : null;
    const srKey  = _norm(srRaw);
    if (!srKey) continue;

    const drwCell = ws[XLSX.utils.encode_cell({ r: parentRow - 1, c: 1 })];
    const drwText = drwCell ? String(drwCell.v || '') : '';

    const tMinCell = ws[XLSX.utils.encode_cell({ r: parentRow - 1, c: 2 })];
    const tMaxCell = ws[XLSX.utils.encode_cell({ r: parentRow - 1, c: 3 })];
    const tMin = tMinCell ? parseTolVal(tMinCell.v) : null;
    const tMax = tMaxCell ? parseTolVal(tMaxCell.v) : null;
    const drwNom = (tMin !== null && tMax !== null && !isNaN(tMin) && !isNaN(tMax)) ? (tMin + tMax) / 2.0 : null;

    asco07Rows.push({ rowIdx: r, srKey, srRaw, tMin, tMax, drwNom, drwText, isMergedChild });
    stats.totalASCO07++;
  }

  // Group by parent SR
  const parentGroups = new Map();
  for (const entry of asco07Rows) {
    const pk = _parentKey(entry.srKey);
    if (!parentGroups.has(pk)) parentGroups.set(pk, []);
    parentGroups.get(pk).push(entry);
  }

  // ── Step 3: Resolve values and build fills list ───────────────────────────────
  for (const [serial, colIdx] of serialCols.entries()) {
    const cmmMap = serialMap.get(serial);

    if (!cmmMap) {
      log.push(`  ⬜ ${serial}: no CMM data loaded — column left untouched`);
      continue;
    }

    let filledCount = 0;

    for (const [pk, entries] of parentGroups.entries()) {
      const primaryEntry = entries[0];
      const isSymmetry = primaryEntry.drwText && (primaryEntry.drwText.includes('=') || /SYM/i.test(primaryEntry.drwText));

      // Rule 1: Symmetry (= =) -> Apply (MAX - MIN) / 2 rule
      if (isSymmetry) {
        const { matches, childKeys } = _findMatches(pk, cmmMap);
        let allVals = [];
        if (childKeys.length > 0) {
          for (const ck of childKeys) {
            const v = _pickBestMeas(cmmMap.get(ck), primaryEntry.drwNom);
            if (v !== null) allVals.push(v);
          }
        } else if (matches && matches.length > 0) {
          for (const m of matches) {
            if (m.meas !== null && m.meas !== undefined) {
              const v = parseFloat(m.meas);
              if (!isNaN(v)) allVals.push(v);
            }
          }
        }

        if (allVals.length > 0) {
          const absVals = allVals.map(v => Math.abs(v));
          const maxV = Math.max(...absVals);
          const minV = Math.min(...absVals);
          const symVal = round3((maxV - minV) / 2.0);
          const isOOT = checkOutOfTolerance(symVal, null, primaryEntry.tMin, primaryEntry.tMax, primaryEntry.drwText);
          fills.push({
            sheetEntry: sheetFileEntry,
            row: primaryEntry.rowIdx,
            col: colIdx,
            value: symVal,
            isText: false,
            isOutOfTolerance: isOOT
          });
          filledCount++;
        }
      }
      // Rule 2: Multi-row entries (e.g. 2 rows for (TYP)) -> Populate 1 child per row
      else if (entries.length > 1) {
        const { childKeys } = _findMatches(pk, cmmMap);
        if (childKeys.length > 0) {
          for (let i = 0; i < entries.length && i < childKeys.length; i++) {
            const val = _pickBestMeas(cmmMap.get(childKeys[i]), entries[i].drwNom);
            if (val !== null) {
              const vRounded = round3(val);
              const isOOT = checkOutOfTolerance(vRounded, null, entries[i].tMin, entries[i].tMax, entries[i].drwText);
              fills.push({
                sheetEntry: sheetFileEntry,
                row: entries[i].rowIdx,
                col: colIdx,
                value: vRounded,
                isText: false,
                isOutOfTolerance: isOOT
              });
              filledCount++;
            }
          }
        } else {
          for (const entry of entries) {
            const { type: t, matches: m } = _findMatches(entry.srKey, cmmMap);
            if (t === 'direct') {
              const val = _pickBestMeas(m, entry.drwNom);
              if (val !== null) {
                const vRounded = round3(val);
                const isOOT = checkOutOfTolerance(vRounded, null, entry.tMin, entry.tMax, entry.drwText);
                fills.push({
                  sheetEntry: sheetFileEntry,
                  row: entry.rowIdx,
                  col: colIdx,
                  value: vRounded,
                  isText: false,
                  isOutOfTolerance: isOOT
                });
                filledCount++;
              }
            }
          }
        }
      }
      // Rule 3: Single row entry
      else {
        const entry = primaryEntry;
        const { type, matches, childKeys } = _findMatches(entry.srKey, cmmMap);

        if (type === 'direct') {
          const val = _pickBestMeas(matches, entry.drwNom);
          if (val !== null) {
            const vRounded = round3(val);
            const isOOT = checkOutOfTolerance(vRounded, null, entry.tMin, entry.tMax, entry.drwText);
            fills.push({
              sheetEntry: sheetFileEntry,
              row: entry.rowIdx,
              col: colIdx,
              value: vRounded,
              isText: false,
              isOutOfTolerance: isOOT
            });
            filledCount++;
          }
        } else if (type === 'children') {
          const allVals = [];
          for (const ck of childKeys) {
            const v = _pickBestMeas(cmmMap.get(ck), entry.drwNom);
            if (v !== null) allVals.push(v);
          }
          if (allVals.length > 0) {
            const minV = round3(Math.min(...allVals));
            const maxV = round3(Math.max(...allVals));
            const cellVal = minV === maxV ? minV : `${minV} / ${maxV}`;
            const isText  = typeof cellVal === 'string' && cellVal.includes('/');
            const isOOT = checkOutOfTolerance(minV, maxV, entry.tMin, entry.tMax, entry.drwText);
            fills.push({
              sheetEntry: sheetFileEntry,
              row: entry.rowIdx,
              col: colIdx,
              value: cellVal,
              isText,
              isOutOfTolerance: isOOT
            });
            filledCount++;
          }
        }
      }
    }

    stats.filled += filledCount;
    stats.serialsFilled.push({ serial, filled: filledCount, total: stats.totalASCO07 });
    log.push(`  ✓ ${serial}: ${filledCount} / ${stats.totalASCO07} ASCO07 cells queued`);
  }

  stats.skipped = (stats.totalASCO07 * serialCols.size) - stats.filled;
  return { fills, stats, log };
}

/** Kept for backwards-compat in test-runner.js */
function fillTemplate(templateBuffer, serialMap) {
  return computeFills(templateBuffer, serialMap);
}

function round3(n) { return Math.round(n * 1000) / 1000; }

function parseTolVal(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return v;
  const s = String(v).trim();
  const m = s.match(/(\d+)\s*°\s*(\d+)?/);
  if (m) {
    const deg = parseFloat(m[1]);
    const mins = m[2] ? parseFloat(m[2]) : 0.0;
    return deg + mins / 60.0;
  }
  const n = parseFloat(s);
  return isNaN(n) ? null : n;
}

function checkOutOfTolerance(valOrMin, maxIfRange, tMinRaw, tMaxRaw, drwText) {
  const tMin = parseTolVal(tMinRaw);
  const tMax = parseTolVal(tMaxRaw);
  const drwStr = String(drwText || '');
  const isSymmetry = (tMin === 0 || tMin === 0.0) && (drwStr.includes('=') || /SYM/i.test(drwStr));

  if (isSymmetry && tMax !== null && !isNaN(tMax)) {
    if (maxIfRange !== null && maxIfRange !== undefined && !isNaN(maxIfRange)) {
      const spread = Math.abs(Math.abs(maxIfRange) - Math.abs(valOrMin));
      return spread > (tMax + 1e-9);
    }
    if (typeof valOrMin === 'number') {
      if (valOrMin > tMax && valOrMin > 1.0) {
        return false;
      }
      return Math.abs(valOrMin) > (tMax + 1e-9);
    }
    return false;
  }

  // Standard check
  const isAngle = drwStr.includes('°') || /DEG/i.test(drwStr);
  const v1 = (typeof valOrMin === 'number' && isAngle) ? Math.abs(valOrMin) : valOrMin;
  if (tMin !== null && !isNaN(tMin) && v1 < tMin - 1e-9) return true;
  if (tMax !== null && !isNaN(tMax) && v1 > tMax + 1e-9) return true;

  if (maxIfRange !== null && maxIfRange !== undefined && !isNaN(maxIfRange)) {
    const v2 = (typeof maxIfRange === 'number' && isAngle) ? Math.abs(maxIfRange) : maxIfRange;
    if (tMin !== null && !isNaN(tMin) && v2 < tMin - 1e-9) return true;
    if (tMax !== null && !isNaN(tMax) && v2 > tMax + 1e-9) return true;
  }

  return false;
}

if (typeof module !== 'undefined') {
  module.exports = { computeFills, fillTemplate, checkOutOfTolerance, parseTolVal };
}

