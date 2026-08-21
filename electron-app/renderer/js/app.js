/**
 * app.js — CMM Report Automation UI Controller
 * Godrej Aerospace, Shop 4B
 */

const $ = (id) => document.getElementById(id);

const state = {
  cmmFiles:     [],
  templatePath: null,
  outputPath:   null,
};

// ── DOM Refs ──────────────────────────────────────────────────────────────────
const elTemplateBrowse  = $('template-browse');
const elTemplateInput   = $('template-input');
const elCmmAddBtn       = $('cmm-add-btn');
const elCmmClearBtn     = $('cmm-clear-btn');
const elDropZone        = $('drop-zone');
const elFileList        = $('file-list');
const elFileEmpty       = $('file-empty');
const elOutputInput     = $('output-input');
const elOutputBrowse    = $('output-browse');
const elGenerateBtn     = $('generate-btn');
const elOpenFolderBtn   = $('open-folder-btn');
const elStatusDot       = $('status-dot');
const elStatusText      = $('status-text');
const elProgressWrap    = $('progress-wrap');
const elProgressBar     = $('progress-bar');
const elProgressLabel   = $('progress-label-text');
const elProgressPct     = $('progress-pct');
const elLogBox          = $('log-box');
const elLogContent      = $('log-content');
const elResultsRow      = $('results-row');

// ── Template Browse ───────────────────────────────────────────────────────────
elTemplateBrowse.addEventListener('click', async () => {
  const p = await window.electronAPI.openTemplate();
  if (!p) return;
  state.templatePath = p;
  elTemplateInput.value = p;
  const dir   = p.split(/[\\/]/).slice(0, -1).join('\\');
  const base  = p.split(/[\\/]/).pop().replace(/\.[^.]+$/, '');
  state.outputPath    = `${dir}\\${base}_FILLED.xlsx`;
  elOutputInput.value = state.outputPath;
  setStatus('Template selected. Add CMM setup files.', 'info');
});

// ── CMM Files ─────────────────────────────────────────────────────────────────
elCmmAddBtn.addEventListener('click', async () => {
  const paths = await window.electronAPI.openCMMFiles();
  if (!paths || !paths.length) return;
  let added = 0;
  for (const p of paths) {
    if (!state.cmmFiles.find(f => f.path === p)) {
      state.cmmFiles.push({ path: p, filename: p.split(/[\\/]/).pop() });
      added++;
    }
  }
  renderFileList();
  setStatus(`${added} file(s) added. Total: ${state.cmmFiles.length}`, 'info');
});

elCmmClearBtn.addEventListener('click', () => {
  state.cmmFiles = [];
  renderFileList();
  setStatus('File list cleared.', 'info');
});

// Drag & Drop
elDropZone.addEventListener('dragover', (e) => { e.preventDefault(); elDropZone.classList.add('drag-over'); });
elDropZone.addEventListener('dragleave', () => elDropZone.classList.remove('drag-over'));
elDropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  elDropZone.classList.remove('drag-over');
  let added = 0;
  for (const f of Array.from(e.dataTransfer.files)) {
    if (!/\.xlsx?$/i.test(f.name)) continue;
    if (!state.cmmFiles.find(x => x.path === f.path)) {
      state.cmmFiles.push({ path: f.path, filename: f.name });
      added++;
    }
  }
  if (added) { renderFileList(); setStatus(`${added} file(s) added.`, 'info'); }
});

// ── Output Path ───────────────────────────────────────────────────────────────
elOutputBrowse.addEventListener('click', async () => {
  const p = await window.electronAPI.saveOutput(state.outputPath || 'CMM_Report_Filled.xlsx');
  if (p) { state.outputPath = p; elOutputInput.value = p; }
});

// ── Open Folder ───────────────────────────────────────────────────────────────
elOpenFolderBtn.addEventListener('click', () => {
  if (state.outputPath) window.electronAPI.openFolder(state.outputPath);
});

// ── Generate Report ───────────────────────────────────────────────────────────
elGenerateBtn.addEventListener('click', async () => {
  if (!state.templatePath) { setStatus('Please select a DIP template first.', 'error'); return; }
  if (!state.cmmFiles.length) { setStatus('Please add at least one CMM setup file.', 'error'); return; }
  if (!state.outputPath) { setStatus('Please specify an output file path.', 'error'); return; }

  setBusy(true);
  clearLog();
  elResultsRow.style.display = 'none';
  elOpenFolderBtn.style.display = 'none';
  setProgress('Reading CMM setup files...', 10);

  try {
    // 1. Read all CMM files
    const bufs = [];
    for (const f of state.cmmFiles) {
      const res = await window.electronAPI.readFile(f.path);
      if (!res.ok) throw new Error(`Cannot read ${f.filename}: ${res.error}`);
      bufs.push({ arrayBuffer: res.data, filename: f.filename });
    }

    setProgress('Parsing PC-DMIS measurement data...', 30);
    const { serialMap, log: parseLog } = parseAllCMMFiles(bufs);
    appendLog(parseLog);

    if (!serialMap.size) throw new Error('No valid CMM measurement data found. Ensure files are PC-DMIS Setup exports.');

    setProgress(`Parsed ${serialMap.size} serial(s). Reading template structure...`, 50);

    // 2. Read template bytes (for structure parsing only — SheetJS read, never write)
    const tpl = await window.electronAPI.readFile(state.templatePath);
    if (!tpl.ok) throw new Error(`Cannot read template: ${tpl.error}`);

    setProgress('Locating ASCO07 rows and GH serial columns...', 65);

    // 3. Compute fills list (renderer side — read-only, no write via SheetJS)
    //    computeFills returns { fills, stats, log }  where fills = [{sheetEntry, row, col, value}]
    const { fills, stats, log: fillLog } = computeFills(tpl.data, serialMap);
    appendLog(fillLog);
    if (!fills) throw new Error('Template structure analysis failed. Check log for details.');
    if (fills.length === 0) throw new Error('No ASCO07 rows matched. Nothing to fill.');

    setProgress(`Writing ${fills.length} cells via ZIP surgery (preserves logos & styles)...`, 80);

    // 4. Main-process ZIP surgery: copy template byte-for-byte, update only cell <v> nodes
    //    All images, logos, drawings, styles, merged cells → preserved exactly
    const result = await window.electronAPI.fillTemplate({
      templatePath: state.templatePath,
      outputPath:   state.outputPath,
      fills,
    });
    if (!result.ok) throw new Error(`Save failed: ${result.error}`);

    setProgress('Complete', 100);
    showResults(stats);
    setStatus(`Done — ${stats.filled} cells filled across ${stats.serialsFilled.length} serial(s).`, 'success');
    elOpenFolderBtn.style.display = 'inline-flex';

  } catch (err) {
    setStatus(err.message, 'error');
    appendLog([`✗ ${err.message}`]);
    setProgress('', 0);
  } finally {
    setBusy(false);
  }
});

// ── Render Helpers ────────────────────────────────────────────────────────────
function renderFileList() {
  // Remove all rows except the empty placeholder
  const existingRows = elFileList.querySelectorAll('.file-row');
  existingRows.forEach(r => r.remove());

  if (!state.cmmFiles.length) {
    elFileEmpty.style.display = 'block';
    return;
  }
  elFileEmpty.style.display = 'none';

  for (let i = 0; i < state.cmmFiles.length; i++) {
    const { filename } = state.cmmFiles[i];
    const serial = extractSerial(filename);
    const setup  = /SETUP\s*2/i.test(filename) ? 'SETUP 2' : /SETUP\s*1/i.test(filename) ? 'SETUP 1' : '';

    const row = document.createElement('div');
    row.className = 'file-row';
    row.innerHTML = `
      ${serial ? `<span class="serial-badge">${serial}</span>` : ''}
      ${setup  ? `<span class="setup-badge">${setup}</span>` : ''}
      <span class="file-name">${filename}</span>
      <button class="remove-btn" data-idx="${i}" title="Remove">✕</button>
    `;
    elFileList.appendChild(row);
  }

  elFileList.querySelectorAll('.remove-btn').forEach(btn => {
    btn.addEventListener('click', e => {
      const idx = parseInt(e.currentTarget.dataset.idx);
      state.cmmFiles.splice(idx, 1);
      renderFileList();
    });
  });
}

function setStatus(text, type = 'info') {
  elStatusText.textContent = text;
  elStatusText.className = `status-text ${type === 'error' ? 'error' : type === 'success' ? 'success' : ''}`;
  if (elStatusDot) {
    elStatusDot.style.background = type === 'error' ? '#C42B1C' : type === 'success' ? '#107C10' : '#0078D4';
  }
}

function setProgress(label, pct) {
  if (pct > 0) {
    elProgressWrap.style.display = 'flex';
    elProgressBar.style.width = pct + '%';
    if (elProgressLabel) elProgressLabel.textContent = label;
    if (elProgressPct)   elProgressPct.textContent   = pct + '%';
  } else {
    elProgressWrap.style.display = 'none';
  }
}

function setBusy(on) {
  elGenerateBtn.disabled   = on;
  elGenerateBtn.textContent = on ? 'Generating...' : 'Generate Report';
}

function appendLog(lines) {
  elLogBox.style.display = 'block';
  for (const line of lines) {
    const el = document.createElement('div');
    el.className = 'log-line' + (line.startsWith('✓') ? ' ok' : line.startsWith('✗') ? ' err' : line.startsWith('⚠') ? ' warn' : '');
    el.textContent = line;
    elLogContent.appendChild(el);
  }
  elLogBox.scrollTop = elLogBox.scrollHeight;
}

function clearLog() {
  elLogContent.innerHTML = '';
  elLogBox.style.display = 'none';
}

function showResults(stats) {
  elResultsRow.style.display = 'flex';
  elResultsRow.innerHTML = stats.serialsFilled.map(s =>
    `<div class="result-chip"><span class="result-serial">${s.serial}</span><span class="result-val">${s.filled} cells</span></div>`
  ).join('') + `<div class="result-chip"><span class="result-serial">Total</span><span class="result-val">${stats.filled} cells</span></div>`;
}
