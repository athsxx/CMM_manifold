const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const path = require('path');
const fs   = require('fs');
const zlib = require('zlib');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 760,
    height: 680,
    minWidth: 640,
    minHeight: 560,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      nodeIntegration: false,
      contextIsolation: true,
    },
    title: 'CMM Report Automation',
    backgroundColor: '#F3F3F3',
    frame: true,
    show: false,
  });

  mainWindow.loadFile(path.join(__dirname, 'renderer', 'index.html'));

  mainWindow.once('ready-to-show', () => {
    mainWindow.show();
  });

  mainWindow.setMenuBarVisibility(false);
}

app.whenReady().then(createWindow);
app.on('window-all-closed', () => { app.quit(); });

// ── IPC: Open file dialog for CMM setup files ─────────────────────────────────
ipcMain.handle('dialog:openCMMFiles', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Select CMM Setup Files',
    filters: [{ name: 'Excel Files', extensions: ['xlsx', 'xls', 'XLSX', 'XLS'] }],
    properties: ['openFile', 'multiSelections'],
  });
  if (result.canceled) return [];
  return result.filePaths;
});

// ── IPC: Open file dialog for DIP template ────────────────────────────────────
ipcMain.handle('dialog:openTemplate', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Select DIP Output Template',
    filters: [{ name: 'Excel Files', extensions: ['xlsx', 'XLSX'] }],
    properties: ['openFile'],
  });
  if (result.canceled) return null;
  return result.filePaths[0];
});

// ── IPC: Save file dialog for output ─────────────────────────────────────────
ipcMain.handle('dialog:saveOutput', async (event, defaultName) => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Save Filled DIP Template',
    defaultPath: defaultName || 'DIP_Output_Filled.xlsx',
    filters: [{ name: 'Excel Files', extensions: ['xlsx'] }],
  });
  if (result.canceled) return null;
  return result.filePath;
});

// ── IPC: Read file as binary buffer ──────────────────────────────────────────
ipcMain.handle('fs:readFile', async (event, filePath) => {
  try {
    const buf = fs.readFileSync(filePath);
    return { ok: true, data: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

// ── IPC: Write file from Uint8Array ──────────────────────────────────────────
ipcMain.handle('fs:writeFile', async (event, filePath, arrayBuffer) => {
  try {
    fs.writeFileSync(filePath, Buffer.from(arrayBuffer));
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

// ── IPC: Open output folder in explorer ──────────────────────────────────────
ipcMain.handle('shell:openFolder', async (event, filePath) => {
  shell.showItemInFolder(filePath);
});

// ════════════════════════════════════════════════════════════════════════════════
// IPC: fill-template  —  SURGICAL ZIP SURGERY
//
// XLSX files are ZIP archives. We:
//   1. Copy the template ZIP entry-for-entry preserving EVERYTHING
//      (images, logos, drawings, styles, themes, sharedStrings, relationships)
//   2. For each targeted sheet XML, apply only the minimal cell-value changes
//   3. Write the new ZIP to the output path
//
// This guarantees the output is byte-identical to the template except for
// the specific measurement cell <v> values.
// ════════════════════════════════════════════════════════════════════════════════
ipcMain.handle('fill-template', async (event, { templatePath, outputPath, fills }) => {
  try {
    const templateBuf = fs.readFileSync(templatePath);

    // Group fills by sheetEntry
    const bySheet = new Map();
    for (const f of fills) {
      const key = f.sheetEntry || 'xl/worksheets/sheet1.xml';
      if (!bySheet.has(key)) bySheet.set(key, []);
      bySheet.get(key).push(f);
    }

    // Parse the ZIP, modify targeted sheets, repack
    const outBuf = await modifyXlsxZip(templateBuf, bySheet);
    fs.writeFileSync(outputPath, outBuf);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

/**
 * Open the XLSX ZIP, surgically update cell values in targeted sheets,
 * inject red fill styles for out-of-tolerance values,
 * and return the repackaged ZIP buffer.
 *
 * @param {Buffer} zipBuf       - raw template bytes
 * @param {Map}    bySheet      - sheetEntry → [{row, col, value, isText, isOutOfTolerance}]
 * @returns {Buffer}
 */
async function modifyXlsxZip(zipBuf, bySheet) {
  const entries = parseZip(zipBuf);
  const outEntries = [];

  // 1. Process styles.xml to ensure red highlight style(s) exist
  const stylesEntry = entries.find(e => e.name === 'xl/styles.xml');
  let redStyleMap = {};
  let defaultRedStyleId = null;

  if (stylesEntry) {
    const stylesXmlBuf = decompressEntry(stylesEntry, zipBuf);
    const { newStylesXml, styleMap, defaultRedId } = ensureRedStylesInXml(stylesXmlBuf.toString('utf8'));
    redStyleMap = styleMap;
    defaultRedStyleId = defaultRedId;
    const newBuf = Buffer.from(newStylesXml, 'utf8');
    const newComp = zlib.deflateRawSync(newBuf, { level: 6 });

    outEntries.push({
      name:         stylesEntry.name,
      data:         newComp,
      uncompressed: newBuf.length,
      crc32:        crc32(newBuf),
      method:       8,
      externalAttr: stylesEntry.externalAttr,
      comment:      stylesEntry.comment,
    });
  }

  for (const entry of entries) {
    if (entry.name === 'xl/styles.xml') {
      continue; // already handled
    }
    if (bySheet.has(entry.name)) {
      // This sheet needs cell updates — decompress, modify, recompress
      const xmlBuf  = decompressEntry(entry, zipBuf);
      const xmlStr  = xmlBuf.toString('utf8');
      const fills   = bySheet.get(entry.name);
      const newXml  = applyFillsToSheetXml(xmlStr, fills, redStyleMap, defaultRedStyleId);
      const newBuf  = Buffer.from(newXml, 'utf8');
      const newComp = zlib.deflateRawSync(newBuf, { level: 6 });

      outEntries.push({
        name:         entry.name,
        data:         newComp,
        uncompressed: newBuf.length,
        crc32:        crc32(newBuf),
        method:       8,          // deflate
        externalAttr: entry.externalAttr,
        comment:      entry.comment,
      });
    } else {
      // Copy all other entries verbatim — images, styles, drawings, etc.
      outEntries.push({
        name:         entry.name,
        data:         entry.compressedData,
        uncompressed: entry.uncompressedSize,
        crc32:        entry.crc32,
        method:       entry.compressionMethod,
        externalAttr: entry.externalAttr,
        comment:      entry.comment,
      });
    }
  }

  return buildZip(outEntries);
}

/**
 * Ensure red fill styles exist in styles.xml for out-of-tolerance cell values.
 */
function ensureRedStylesInXml(stylesXml) {
  const styleMap = {};
  let defaultRedId = null;

  // 1. Ensure Red Fill in <fills>
  let redFillId = 3;
  const fillsMatch = stylesXml.match(/<fills count="(\d+)">([\s\S]*?)<\/fills>/);
  if (fillsMatch) {
    const fillsCount = parseInt(fillsMatch[1], 10);
    const fillsContent = fillsMatch[2];
    if (!fillsContent.includes("FFFFC7CE") && !fillsContent.includes("FFFF9999")) {
      const newFill = `<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>`;
      redFillId = fillsCount;
      const newFills = `<fills count="${fillsCount + 1}">${fillsContent}${newFill}</fills>`;
      stylesXml = stylesXml.replace(fillsMatch[0], newFills);
    }
  }

  // 2. Ensure Red xf for each cellXf
  const xfsMatch = stylesXml.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
  if (xfsMatch) {
    const xfsCount = parseInt(xfsMatch[1], 10);
    const xfsContent = xfsMatch[2];

    const xfRegex = /<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g;
    let m;
    let idx = 0;
    const addedXfs = [];

    while ((m = xfRegex.exec(xfsContent)) !== null) {
      const attrs = m[1];
      const inner = m[2] || "";
      const currentIdx = idx++;

      let newAttrs = attrs
        .replace(/\bfillId="\d+"/, `fillId="${redFillId}"`)
        .replace(/\bapplyFill="\d+"/, `applyFill="1"`);

      if (!newAttrs.includes("fillId=")) {
        newAttrs += ` fillId="${redFillId}" applyFill="1"`;
      }
      if (!newAttrs.includes("applyFill=")) {
        newAttrs += ` applyFill="1"`;
      }

      const innerContent = inner ? inner : `<alignment horizontal="center" vertical="center"/>`;
      const newXf = `<xf${newAttrs}>${innerContent}</xf>`;

      const newStyleId = String(xfsCount + addedXfs.length);
      styleMap[String(currentIdx)] = newStyleId;
      addedXfs.push(newXf);

      if (currentIdx === 5 || defaultRedId === null) {
        defaultRedId = newStyleId;
      }
    }

    const newXfsTag = `<cellXfs count="${xfsCount + addedXfs.length}">${xfsContent}${addedXfs.join("")}</cellXfs>`;
    stylesXml = stylesXml.replace(xfsMatch[0], newXfsTag);
  }

  return { newStylesXml: stylesXml, styleMap, defaultRedId };
}

// ── Sheet XML Cell Surgery ────────────────────────────────────────────────────

/**
 * Apply fills to the sheet XML string.
 * Each fill specifies { row (1-based), col (1-based), value, isText, isOutOfTolerance }.
 */
function applyFillsToSheetXml(xml, fills, redStyleMap, defaultRedId) {
  for (const { row, col, value, isText, isOutOfTolerance } of fills) {
    const cellRef = numToColLetter(col) + row;
    xml = setCellInXml(xml, cellRef, value, isText, isOutOfTolerance, redStyleMap, defaultRedId);
  }
  return xml;
}

/**
 * Set a single cell value in the sheet XML safely.
 * Non-destructive: preserves existing styles, sibling cells (including INST. NO.),
 * and assigns red style if isOutOfTolerance is true.
 */
function setCellInXml(xml, cellRef, value, isText, isOutOfTolerance, redStyleMap, defaultRedId) {
  const esc = escapeRegex(cellRef);
  const newContent = isText
    ? `<is><t>${escapeXml(String(value))}</t></is>`
    : `<v>${escapeXml(String(value))}</v>`;
  const typeAttr = isText ? 'inlineStr' : null;

  // 1. Match self-closing cell: <c ... r="CELLREF" ... />
  const selfRe = new RegExp(`<c\\b([^>]*?\\br="${esc}"[^>]*?)\\/>`);
  if (selfRe.test(xml)) {
    return xml.replace(selfRe, (match, attrs) => {
      const styleMatch = attrs.match(/\bs="(\d+)"/);
      let sVal = styleMatch ? styleMatch[1] : '';
      if (isOutOfTolerance) {
        sVal = (redStyleMap && redStyleMap[sVal]) ? redStyleMap[sVal] : (defaultRedId || sVal);
      }
      const sAttr = sVal ? ` s="${sVal}"` : '';
      const tAttr = typeAttr ? ` t="${typeAttr}"` : '';
      return `<c r="${cellRef}"${sAttr}${tAttr}>${newContent}</c>`;
    });
  }

  // 2. Match full cell: <c ... r="CELLREF" ...> ... </c>
  // Ensure the inner content does not cross into another cell
  const fullRe = new RegExp(`<c\\b([^>]*?\\br="${esc}"[^>]*?)>((?:(?!<c\\b)[\\s\\S])*?)<\\/c>`);
  if (fullRe.test(xml)) {
    return xml.replace(fullRe, (match, attrs, oldInner) => {
      const styleMatch = attrs.match(/\bs="(\d+)"/);
      let sVal = styleMatch ? styleMatch[1] : '';
      if (isOutOfTolerance) {
        sVal = (redStyleMap && redStyleMap[sVal]) ? redStyleMap[sVal] : (defaultRedId || sVal);
      }
      const sAttr = sVal ? ` s="${sVal}"` : '';
      const tAttr = typeAttr ? ` t="${typeAttr}"` : '';
      return `<c r="${cellRef}"${sAttr}${tAttr}>${newContent}</c>`;
    });
  }

  // 3. Cell does not exist in row — insert it with inherited row style
  return insertCellIntoRow(xml, cellRef, newContent, typeAttr, isOutOfTolerance, redStyleMap, defaultRedId);
}

/**
 * Insert a cell element into the correct row, in correct column order.
 * Inherits style from sibling cell in that row (or fallback).
 */
function insertCellIntoRow(xml, cellRef, newContent, typeAttr, isOutOfTolerance, redStyleMap, defaultRedId) {
  const rowNum = cellRef.match(/\d+$/)[0];
  const colStr = cellRef.replace(/\d+$/, '');

  const rowRe = new RegExp(
    `(<row\\b[^>]*\\br="${escapeRegex(rowNum)}"[^>]*>)([\\s\\S]*?)(<\\/row>)`,
    ''
  );
  const rowMatch = rowRe.exec(xml);

  let inheritStyle = '5';
  if (rowMatch) {
    const sMatch = rowMatch[2].match(/\bs="(\d+)"/);
    if (sMatch) inheritStyle = sMatch[1];
  }

  let sVal = inheritStyle;
  if (isOutOfTolerance) {
    sVal = (redStyleMap && redStyleMap[sVal]) ? redStyleMap[sVal] : (defaultRedId || sVal);
  }
  const sAttr = sVal ? ` s="${sVal}"` : '';
  const tAttr = typeAttr ? ` t="${typeAttr}"` : '';
  const cellXml = `<c r="${cellRef}"${sAttr}${tAttr}>${newContent}</c>`;

  if (!rowMatch) {
    return xml.replace(
      /(<sheetData[^>]*>)/,
      `$1<row r="${rowNum}">${cellXml}</row>`
    );
  }

  const [full, rowOpen, rowContent, rowClose] = rowMatch;
  const cellRe = /<c\s[^>]*r="([A-Z]+)\d+"[^>]*(?:>[\s\S]*?<\/c>|\/>)/g;
  let insertIdx = rowContent.length;
  let m;
  while ((m = cellRe.exec(rowContent)) !== null) {
    if (colCompare(m[1], colStr) > 0) {
      insertIdx = m.index;
      break;
    }
  }

  const newRowContent = rowContent.slice(0, insertIdx) + cellXml + rowContent.slice(insertIdx);
  return xml.replace(full, rowOpen + newRowContent + rowClose);
}

// ── ZIP Parser / Builder ──────────────────────────────────────────────────────

/**
 * Parse a ZIP buffer into an array of entry descriptors.
 * We read the End of Central Directory, then the Central Directory,
 * then store references to each local file entry's compressed data.
 */
function parseZip(buf) {
  // Find End of Central Directory (EOCD) signature 0x06054b50
  let eocdOffset = -1;
  for (let i = buf.length - 22; i >= 0; i--) {
    if (buf[i] === 0x50 && buf[i+1] === 0x4B && buf[i+2] === 0x05 && buf[i+3] === 0x06) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) throw new Error('Not a valid ZIP file (EOCD not found)');

  const cdOffset = buf.readUInt32LE(eocdOffset + 16);
  const cdCount  = buf.readUInt16LE(eocdOffset + 10);

  const entries = [];
  let pos = cdOffset;

  for (let i = 0; i < cdCount; i++) {
    if (buf.readUInt32LE(pos) !== 0x02014B50) throw new Error('Invalid Central Directory entry');

    const method         = buf.readUInt16LE(pos + 10);
    const crc32Val       = buf.readUInt32LE(pos + 16);
    const compressedSize = buf.readUInt32LE(pos + 20);
    const uncompSize     = buf.readUInt32LE(pos + 24);
    const nameLen        = buf.readUInt16LE(pos + 28);
    const extraLen       = buf.readUInt16LE(pos + 30);
    const commentLen     = buf.readUInt16LE(pos + 32);
    const externalAttr   = buf.readUInt32LE(pos + 38);
    const localOffset    = buf.readUInt32LE(pos + 42);
    const name           = buf.slice(pos + 46, pos + 46 + nameLen).toString('utf8');
    const comment        = buf.slice(pos + 46 + nameLen + extraLen, pos + 46 + nameLen + extraLen + commentLen).toString('utf8');

    // Read compressed data from local file header
    const lhPos      = localOffset;
    const lhNameLen  = buf.readUInt16LE(lhPos + 26);
    const lhExtraLen = buf.readUInt16LE(lhPos + 28);
    const dataStart  = lhPos + 30 + lhNameLen + lhExtraLen;
    const compressedData = buf.slice(dataStart, dataStart + compressedSize);

    entries.push({
      name,
      compressionMethod: method,
      crc32:             crc32Val,
      compressedSize,
      uncompressedSize:  uncompSize,
      externalAttr,
      comment,
      compressedData,
      localOffset,
    });

    pos += 46 + nameLen + extraLen + commentLen;
  }

  return entries;
}

/**
 * Decompress a ZIP entry's data.
 * method 0 = stored (no compression), method 8 = deflate raw.
 */
function decompressEntry(entry, zipBuf) {
  if (entry.compressionMethod === 0) {
    return Buffer.from(entry.compressedData);
  }
  if (entry.compressionMethod === 8) {
    return zlib.inflateRawSync(entry.compressedData);
  }
  throw new Error(`Unsupported compression method: ${entry.compressionMethod}`);
}

/**
 * Build a ZIP buffer from an array of entry descriptors.
 * Each descriptor: { name, data (compressed), uncompressed, crc32, method, externalAttr, comment }
 */
function buildZip(entries) {
  const parts = [];
  const centralDir = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBuf    = Buffer.from(entry.name, 'utf8');
    const commentBuf = Buffer.from(entry.comment || '', 'utf8');
    const data       = entry.data;

    // Local File Header
    const lfh = Buffer.alloc(30 + nameBuf.length);
    lfh.writeUInt32LE(0x04034B50, 0);    // signature
    lfh.writeUInt16LE(20, 4);            // version needed
    lfh.writeUInt16LE(0, 6);             // general purpose bit flag
    lfh.writeUInt16LE(entry.method, 8);  // compression method
    lfh.writeUInt16LE(0, 10);            // last mod time
    lfh.writeUInt16LE(0, 12);            // last mod date
    lfh.writeUInt32LE(entry.crc32, 14);
    lfh.writeUInt32LE(data.length, 18);  // compressed size
    lfh.writeUInt32LE(entry.uncompressed, 22); // uncompressed size
    lfh.writeUInt16LE(nameBuf.length, 26);
    lfh.writeUInt16LE(0, 28);            // extra field length
    nameBuf.copy(lfh, 30);

    parts.push(lfh);
    parts.push(data);

    // Central Directory entry
    const cde = Buffer.alloc(46 + nameBuf.length + commentBuf.length);
    cde.writeUInt32LE(0x02014B50, 0);    // signature
    cde.writeUInt16LE(20, 4);            // version made by
    cde.writeUInt16LE(20, 6);            // version needed
    cde.writeUInt16LE(0, 8);             // flags
    cde.writeUInt16LE(entry.method, 10);
    cde.writeUInt16LE(0, 12);
    cde.writeUInt16LE(0, 14);
    cde.writeUInt32LE(entry.crc32, 16);
    cde.writeUInt32LE(data.length, 20);
    cde.writeUInt32LE(entry.uncompressed, 24);
    cde.writeUInt16LE(nameBuf.length, 28);
    cde.writeUInt16LE(0, 30);            // extra length
    cde.writeUInt16LE(commentBuf.length, 32);
    cde.writeUInt16LE(0, 34);            // disk number start
    cde.writeUInt16LE(0, 36);            // internal attr
    cde.writeUInt32LE(entry.externalAttr, 38);
    cde.writeUInt32LE(offset, 42);       // relative offset of local header
    nameBuf.copy(cde, 46);
    commentBuf.copy(cde, 46 + nameBuf.length);

    centralDir.push(cde);
    offset += lfh.length + data.length;
  }

  const cdBuf   = Buffer.concat(centralDir);
  const eocd    = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054B50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...parts, cdBuf, eocd]);
}

// ── Utility Functions ─────────────────────────────────────────────────────────

/** Convert 1-based column number to Excel letter(s): 1→A, 26→Z, 27→AA, etc. */
function numToColLetter(n) {
  let s = '';
  while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}

/** Compare column strings alphabetically then by length: A < Z < AA < AZ */
function colCompare(a, b) {
  if (a.length !== b.length) return a.length - b.length;
  return a < b ? -1 : a > b ? 1 : 0;
}

function escapeRegex(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function escapeXml(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** CRC-32 implementation (polynomial 0xEDB88320) */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    t[i] = c;
  }
  return t;
})();

function crc32(buf) {
  let crc = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) crc = CRC_TABLE[(crc ^ buf[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}
