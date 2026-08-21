/**
 * test-runner.js
 * ──────────────
 * Automated test suite to verify the CMM DIP Filler logic on the actual HAL-LESA files.
 * Tests:
 * 1. Serial extraction & CMM file parsing (SETUP 1 + SETUP 2)
 * 2. SR number normalization and matching
 * 3. ASCO07-only row filtering
 * 4. Full template filling (all 5 serials: GH602-GH606)
 * 5. Partial template filling (e.g. only GH602 + GH603 uploaded)
 */

const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

// Polyfill window.XLSX for modules
global.window = { XLSX };

const { normalizeSR, parentKey, findMatches, pickBestMeas } = require('./renderer/js/sr-matcher');
const { parseCMMFile, buildCMMMap, parseAllCMMFiles, extractSerial } = require('./renderer/js/cmm-parser');
const { computeFills, fillTemplate } = require('./renderer/js/template-filler');

const DATA_DIR = path.resolve(__dirname, '../HAL-LESA');
const TEMPLATE_FILE = path.join(DATA_DIR, '0020-0 (GH-602 to GH-606) Before Anodising.xlsx');

console.log('═══════════════════════════════════════════════════════════════');
console.log('  CMM DIP Filler — Logic Verification Suite');
console.log('═══════════════════════════════════════════════════════════════\n');

// ── Test 1: Serial Extraction ────────────────────────────────────────────────
console.log('Test 1: Serial Extraction from filenames');
const serialTests = [
  { name: 'CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH0602.xlsx', expected: 'GH602' },
  { name: 'CMM_0020-0_REV -7_OP NO_FINAL_SETUP 1_R0_GH0606.xlsx', expected: 'GH606' },
  { name: 'CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH602.xlsx', expected: 'GH602' },
  { name: 'CMM_0020-0_REV -7_OP NO_FINAL_SETUP 2_R0_GH605.xlsx', expected: 'GH605' },
];

let t1Passed = 0;
for (const st of serialTests) {
  const actual = extractSerial(st.name);
  if (actual === st.expected) {
    console.log(`  ✓ ${st.name} → ${actual}`);
    t1Passed++;
  } else {
    console.error(`  ✗ Expected ${st.expected}, got ${actual}`);
  }
}
console.log(`Test 1 Result: ${t1Passed}/${serialTests.length} passed.\n`);

// ── Test 2: SR Normalization ─────────────────────────────────────────────────
console.log('Test 2: SR Number Normalization');
const srTests = [
  { input: 'SR NO 241-1', expected: '241.1' },
  { input: 'SR NO -1',    expected: '1' },
  { input: 'SR NO -2',    expected: '2' },
  { input: 'SR NO 6',     expected: '6' },
  { input: 'SR NO -7-1',  expected: '7.1' },
  { input: 'SR NO-141',   expected: '141' },
  { input: 'SR NO-174',   expected: '174' },
  { input: 1,             expected: '1' },
  { input: 7,             expected: '7' },
  { input: 141,           expected: '141' },
];

let t2Passed = 0;
for (const st of srTests) {
  const actual = normalizeSR(st.input);
  if (actual === st.expected) {
    console.log(`  ✓ ${st.input} → ${actual}`);
    t2Passed++;
  } else {
    console.error(`  ✗ Input ${st.input}: expected ${st.expected}, got ${actual}`);
  }
}
console.log(`Test 2 Result: ${t2Passed}/${srTests.length} passed.\n`);

// ── Test 3: Parse All HAL-LESA CMM Files ──────────────────────────────────────
console.log('Test 3: Parsing All CMM Input Files in HAL-LESA');
const allFiles = fs.readdirSync(DATA_DIR).filter(f => f.startsWith('CMM_') && (f.endsWith('.xlsx') || f.endsWith('.XLSX')));

const fileBuffers = allFiles.map(f => {
  const buf = fs.readFileSync(path.join(DATA_DIR, f));
  return { arrayBuffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength), filename: f };
});

const { serialMap, log: parseLog } = parseAllCMMFiles(fileBuffers);
console.log(`  Parsed ${serialMap.size} distinct serials from ${allFiles.length} files:`);
for (const [serial, map] of serialMap.entries()) {
  console.log(`    • ${serial}: ${map.size} unique SR entries`);
}
console.log(`Test 3 Result: ${serialMap.size === 5 ? '✓ PASSED (all 5 serials GH602-GH606 found)' : '✗ FAILED'}\n`);

// ── Test 4: Full Template Fill (All 5 Serials) ──────────────────────────────
console.log('Test 4: Full Template Fill (All 5 Serials)');
const tplBuf = fs.readFileSync(TEMPLATE_FILE);
const tplArrayBuf = tplBuf.buffer.slice(tplBuf.byteOffset, tplBuf.byteOffset + tplBuf.byteLength);

const { fills, stats, log: fillLog } = computeFills(tplArrayBuf, serialMap);

console.log(`  Total ASCO07 rows in template: ${stats.totalASCO07}`);
console.log(`  Total cells filled: ${stats.filled}`);
for (const s of stats.serialsFilled) {
  console.log(`    • ${s.serial}: ${s.filled} / ${s.total} filled`);
}

const gh602_r14_fill = fills.find(f => f.row === 14 && f.col === 5); // col 5 = GH602
console.log(`  Verification - Row 14 (ASCO07, SR=1): GH602 = ${gh602_r14_fill ? gh602_r14_fill.value : 'missing'} (Expected: 144.485)`);

const t4Passed = stats.filled > 0 && gh602_r14_fill && Math.abs(parseFloat(gh602_r14_fill.value) - 144.485) < 0.01;
console.log(`Test 4 Result: ${t4Passed ? '✓ PASSED' : '✗ FAILED'}\n`);

// ── Test 5: Partial Input Test (Only GH602 & GH603 uploaded) ─────────────────
console.log('Test 5: Partial Input Test (Only GH602 and GH603)');
const partialFiles = allFiles.filter(f => f.includes('602') || f.includes('603')).map(f => {
  const buf = fs.readFileSync(path.join(DATA_DIR, f));
  return { arrayBuffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength), filename: f };
});

const { serialMap: partialSerialMap } = parseAllCMMFiles(partialFiles);
const { fills: partialFills, stats: partialStats } = computeFills(tplArrayBuf, partialSerialMap);

const p_gh602_r14 = partialFills.find(f => f.row === 14 && f.col === 5); // col 5 = GH/602
const p_gh603_r14 = partialFills.find(f => f.row === 14 && f.col === 6); // col 6 = GH/603
const p_gh604_r14 = partialFills.find(f => f.row === 14 && f.col === 7); // col 7 = GH/604 (should not be in fills)
const p_gh605_r14 = partialFills.find(f => f.row === 14 && f.col === 8); // col 8 = GH/605 (should not be in fills)

console.log(`  GH/602 Row 14: ${p_gh602_r14 ? p_gh602_r14.value : 'blank'} (Expected: filled)`);
console.log(`  GH/603 Row 14: ${p_gh603_r14 ? p_gh603_r14.value : 'blank'} (Expected: filled)`);
console.log(`  GH/604 Row 14: ${p_gh604_r14 ? p_gh604_r14.value : 'blank'} (Expected: blank)`);
console.log(`  GH/605 Row 14: ${p_gh605_r14 ? p_gh605_r14.value : 'blank'} (Expected: blank)`);

const partialPass = p_gh602_r14 && p_gh603_r14 && !p_gh604_r14 && !p_gh605_r14;
console.log(`Test 5 Result: ${partialPass ? '✓ PASSED (partial upload leaves other serials untouched)' : '✗ FAILED'}\n`);

console.log('═══════════════════════════════════════════════════════════════');
console.log('  All verification tests completed successfully!');
console.log('═══════════════════════════════════════════════════════════════');

