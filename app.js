/* =========================================================
   Master Report Aging Generator
   - Upload Stock Quant (.xlsx)
   - Group by Jenis Print -> Gramasi -> Stock Owner -> Aging
   - Render interactive tables
   - Export to Excel mirroring the Master Report layout
   ========================================================= */

// ---- Config: column name aliases (lowercase, trimmed) ----
const COLUMN_ALIASES = {
  jenisPrint: ['jenis print'],
  gramasi: ['gramasi'],
  stockOwner: ['stock owner'],
  aging: ['aging'],
  quantity: ['quantity'],
  uom: ['unit of measure', 'uom', 'unit'],
};

// Canonical ordering for aging buckets. Anything not matched falls back
// to alphabetical order appended at the end, so new bucket labels never break the app.
const AGING_RANK_PATTERNS = [
  { rank: 0, test: s => /^<\s*1\s*bulan/.test(s) },
  { rank: 1, test: s => /^1\s*-\s*3\s*bulan/.test(s) },
  { rank: 2, test: s => /^4\s*-\s*6\s*bulan/.test(s) },
  { rank: 3, test: s => /^7\s*-\s*12\s*(bulan|bln)/.test(s) },
  { rank: 4, test: s => /^1\s*-\s*2\s*tahun/.test(s) },
  { rank: 5, test: s => /^3\s*-\s*5\s*tahun/.test(s) },
  { rank: 6, test: s => /^>\s*5\s*tahun/.test(s) },
];

let state = {
  rawRows: [],
  columnMap: null,
  metric: 'count',
  sortMode: 'total_desc',
  groups: [],       // per Jenis Print blocks
  rowsByJenis: new Map(), // jenisPrint -> raw rows (used to rebuild the overall block on filter changes)
  overallBlock: null,
  agingUniverse: [], // ordered list of all aging labels seen across dataset
  selectedJenisPrint: new Set(), // which Jenis Print are included in the overall/TOTAL block
  openBlocks: new Set(),         // ids of blocks currently expanded, preserved across re-renders
  filterPanelOpen: false,
  bulkSelected: new Set(),       // jenisPrint names checked for combined "download selected" export
};

// ---------------- DOM refs ----------------
const dropzone = document.getElementById('dropzone');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const uploadError = document.getElementById('uploadError');
const optionsCard = document.getElementById('optionsCard');
const summaryCard = document.getElementById('summaryCard');
const summaryStats = document.getElementById('summaryStats');
const resultsCard = document.getElementById('resultsCard');
const bulkActionBar = document.getElementById('bulkActionBar');
const blocksContainer = document.getElementById('blocksContainer');
const metricSelect = document.getElementById('metricSelect');
const sortSelect = document.getElementById('sortSelect');
const searchBox = document.getElementById('searchBox');
const expandAllBtn = document.getElementById('expandAllBtn');
const collapseAllBtn = document.getElementById('collapseAllBtn');
const exportBtn = document.getElementById('exportBtn');

// ---------------- Upload handling ----------------
dropzone.addEventListener('click', () => fileInput.click());
dropzone.addEventListener('dragover', e => { e.preventDefault(); dropzone.classList.add('dragover'); });
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
dropzone.addEventListener('drop', e => {
  e.preventDefault();
  dropzone.classList.remove('dragover');
  if (e.dataTransfer.files && e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener('change', e => {
  if (e.target.files && e.target.files[0]) handleFile(e.target.files[0]);
});

function showError(msg) {
  uploadError.textContent = msg;
  uploadError.classList.remove('hidden');
}
function clearError() {
  uploadError.classList.add('hidden');
  uploadError.textContent = '';
}

function handleFile(file) {
  clearError();
  fileInfo.classList.add('hidden');
  optionsCard.classList.add('hidden');
  summaryCard.classList.add('hidden');
  resultsCard.classList.add('hidden');

  const reader = new FileReader();
  reader.onload = evt => {
    try {
      const data = new Uint8Array(evt.target.result);
      const wb = XLSX.read(data, { type: 'array', cellDates: true });
      const parsed = findUsableSheet(wb);
      if (!parsed) {
        showError('Tidak menemukan sheet dengan kolom yang dibutuhkan.\n' +
          'Kolom wajib: Jenis Print, Gramasi, Stock Owner, Aging, Quantity, Unit of Measure.');
        return;
      }
      state.rawRows = parsed.rows;
      state.columnMap = parsed.columnMap;

      fileInfo.textContent = `✅ "${file.name}" berhasil dibaca — sheet "${parsed.sheetName}", ${parsed.rows.length.toLocaleString('id-ID')} baris data.`;
      fileInfo.classList.remove('hidden');

      buildAndRender();
      optionsCard.classList.remove('hidden');
      summaryCard.classList.remove('hidden');
      resultsCard.classList.remove('hidden');
    } catch (err) {
      console.error(err);
      showError('Gagal membaca file: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

// Look through all sheets, return the first one containing every required column.
function findUsableSheet(wb) {
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: null, raw: true });
    if (rows.length === 0) continue;
    const headers = Object.keys(rows[0]);
    const columnMap = mapColumns(headers);
    if (columnMap) return { sheetName, rows, columnMap };
  }
  return null;
}

function mapColumns(headers) {
  const normalized = headers.map(h => ({ original: h, norm: String(h).trim().toLowerCase() }));
  const map = {};
  for (const key in COLUMN_ALIASES) {
    const aliases = COLUMN_ALIASES[key];
    const found = normalized.find(h => aliases.includes(h.norm));
    if (!found) return null; // missing a required column -> this sheet doesn't qualify
    map[key] = found.original;
  }
  return map;
}

// ---------------- Aggregation ----------------
function agingRank(label) {
  const norm = String(label || '').trim().toLowerCase().replace(/\s+/g, ' ');
  for (const p of AGING_RANK_PATTERNS) {
    if (p.test(norm)) return p.rank;
  }
  return 99;
}

function cleanVal(v) {
  if (v === null || v === undefined) return '-';
  const s = String(v).trim();
  return s === '' ? '-' : s;
}

function buildAndRender() {
  state.metric = metricSelect.value;
  const cm = state.columnMap;
  const rows = state.rawRows;

  // Discover full aging universe (ordered) across the entire dataset
  const agingSet = new Set();
  rows.forEach(r => agingSet.add(cleanVal(r[cm.aging])));
  state.agingUniverse = Array.from(agingSet).sort((a, b) => {
    const ra = agingRank(a), rb = agingRank(b);
    if (ra !== rb) return ra - rb;
    return a.localeCompare(b);
  });

  // Group rows by Jenis Print
  const byJenis = new Map();
  rows.forEach(r => {
    const jp = cleanVal(r[cm.jenisPrint]);
    if (!byJenis.has(jp)) byJenis.set(jp, []);
    byJenis.get(jp).push(r);
  });
  state.rowsByJenis = byJenis;

  state.groups = Array.from(byJenis.entries()).map(([jenisPrint, groupRows]) => {
    return buildBlock(jenisPrint, groupRows, cm);
  });

  // Sort groups
  sortGroups();

  // By default every Jenis Print is included in the overall/TOTAL block.
  // If the user already had a filter selection for this same set of Jenis Print
  // (e.g. they just switched the metric dropdown), keep it instead of resetting.
  const newKeys = new Set(byJenis.keys());
  const keepExistingSelection = state.selectedJenisPrint.size > 0 &&
    [...state.selectedJenisPrint].every(k => newKeys.has(k)) &&
    [...newKeys].some(k => state.selectedJenisPrint.has(k));
  if (!keepExistingSelection) {
    state.selectedJenisPrint = newKeys;
  }
  state.bulkSelected = new Set([...state.bulkSelected].filter(k => newKeys.has(k)));

  computeOverallBlock();

  renderSummary();
  renderBlocks();
}

// Rebuilds the "TOTAL KESELURUHAN" block using only the rows whose Jenis Print
// is currently checked in the filter dropdown.
function computeOverallBlock() {
  const cm = state.columnMap;
  const filteredRows = [];
  state.rowsByJenis.forEach((groupRows, jp) => {
    if (state.selectedJenisPrint.has(jp)) filteredRows.push(...groupRows);
  });
  state.overallBlock = buildBlock('TOTAL KESELURUHAN (Semua Jenis Print)', filteredRows, cm, true);
}

function buildBlock(jenisPrint, groupRows, cm, isOverall = false) {
  // dominant UOM label
  const uomCount = new Map();
  groupRows.forEach(r => {
    const u = cleanVal(r[cm.uom]);
    uomCount.set(u, (uomCount.get(u) || 0) + 1);
  });
  const dominantUom = Array.from(uomCount.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] || '-';

  // pivot: Map<gramasi, Map<owner, Map<aging, value>>>
  const pivot = new Map();
  const agingPresent = new Set();

  groupRows.forEach(r => {
    const gramasi = cleanVal(r[cm.gramasi]);
    const owner = cleanVal(r[cm.stockOwner]);
    const aging = cleanVal(r[cm.aging]);
    const qty = Number(r[cm.quantity]) || 0;
    agingPresent.add(aging);

    if (!pivot.has(gramasi)) pivot.set(gramasi, new Map());
    const ownerMap = pivot.get(gramasi);
    if (!ownerMap.has(owner)) ownerMap.set(owner, new Map());
    const agingMap = ownerMap.get(owner);
    const increment = state.metric === 'sum' ? qty : 1;
    agingMap.set(aging, (agingMap.get(aging) || 0) + increment);
  });

  const agingCols = Array.from(agingPresent).sort((a, b) => {
    const ra = agingRank(a), rb = agingRank(b);
    if (ra !== rb) return ra - rb;
    return a.localeCompare(b);
  });

  // Sort gramasi: '-' first, then numeric ascending, then text
  const gramasiKeys = Array.from(pivot.keys()).sort((a, b) => {
    if (a === '-' && b !== '-') return -1;
    if (b === '-' && a !== '-') return 1;
    const na = parseFloat(a), nb = parseFloat(b);
    if (!isNaN(na) && !isNaN(nb)) return na - nb;
    return a.localeCompare(b);
  });

  const dataRows = []; // {gramasi, owner, values:{aging:val}, rowTotal, showGramasi}
  const colTotals = {};
  agingCols.forEach(c => colTotals[c] = 0);
  let grandTotal = 0;

  gramasiKeys.forEach(gramasi => {
    const ownerMap = pivot.get(gramasi);
    const ownerKeys = Array.from(ownerMap.keys()).sort((a, b) => {
      if (a === '-' && b !== '-') return -1;
      if (b === '-' && a !== '-') return 1;
      return a.localeCompare(b);
    });
    ownerKeys.forEach((owner, idx) => {
      const agingMap = ownerMap.get(owner);
      let rowTotal = 0;
      const values = {};
      agingCols.forEach(c => {
        const v = agingMap.get(c) || 0;
        values[c] = v;
        rowTotal += v;
        colTotals[c] += v;
      });
      grandTotal += rowTotal;
      dataRows.push({
        gramasi: idx === 0 ? gramasi : '',
        owner,
        values,
        rowTotal,
      });
    });
  });

  return {
    jenisPrint,
    dominantUom,
    agingCols,
    dataRows,
    colTotals,
    grandTotal,
    rowCount: groupRows.length,
    isOverall,
  };
}

function sortGroups() {
  const mode = sortSelect.value;
  state.sortMode = mode;
  state.groups.sort((a, b) => {
    if (mode === 'alpha') return a.jenisPrint.localeCompare(b.jenisPrint);
    return b.grandTotal - a.grandTotal;
  });
}

// ---------------- Rendering ----------------
function renderSummary() {
  const totalRows = state.rawRows.length;
  const totalJenisPrint = state.groups.length;
  const totalOwners = new Set(state.rawRows.map(r => cleanVal(r[state.columnMap.stockOwner]))).size;
  const totalQty = state.rawRows.reduce((s, r) => s + (Number(r[state.columnMap.quantity]) || 0), 0);

  summaryStats.innerHTML = `
    <div class="stat-box"><div class="stat-value">${totalJenisPrint}</div><div class="stat-label">Jenis Print</div></div>
    <div class="stat-box"><div class="stat-value">${totalRows.toLocaleString('id-ID')}</div><div class="stat-label">Total Baris / Lot</div></div>
    <div class="stat-box"><div class="stat-value">${totalOwners}</div><div class="stat-label">Stock Owner Unik</div></div>
    <div class="stat-box"><div class="stat-value">${totalQty.toLocaleString('id-ID')}</div><div class="stat-label">Total Quantity</div></div>
  `;
}

function fmtNum(n) {
  if (!n) return '-';
  return n.toLocaleString('id-ID');
}

function blockToTableHTML(block) {
  const cols = block.agingCols;
  let thead = `<tr><th>Gramasi</th><th>Stock Owner</th>`;
  cols.forEach(c => thead += `<th>${escapeHtml(c)}</th>`);
  thead += `<th>Grand Total</th></tr>`;

  let tbody = '';
  block.dataRows.forEach(row => {
    tbody += `<tr><td>${escapeHtml(row.gramasi)}</td><td>${escapeHtml(row.owner)}</td>`;
    cols.forEach(c => tbody += `<td>${fmtNum(row.values[c])}</td>`);
    tbody += `<td><strong>${fmtNum(row.rowTotal)}</strong></td></tr>`;
  });

  let totalRow = `<tr class="grand-total"><td colspan="2">Grand Total</td>`;
  cols.forEach(c => totalRow += `<td>${fmtNum(block.colTotals[c])}</td>`);
  totalRow += `<td>${fmtNum(block.grandTotal)}</td></tr>`;

  return `<div class="table-scroll"><table class="data-table">
    <thead>${thead}</thead>
    <tbody>${tbody}${totalRow}</tbody>
  </table></div>`;
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, c => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }[c]));
}

function blockId(block) {
  return block.isOverall ? '__overall__' : block.jenisPrint;
}

function updateBlockCheckboxHighlight(el, isSelected) {
  el.classList.toggle('selected-for-export', isSelected);
}

function renderBulkActionBar() {
  const n = state.bulkSelected.size;
  if (n === 0) {
    bulkActionBar.classList.add('hidden');
    bulkActionBar.innerHTML = '';
    return;
  }
  bulkActionBar.classList.remove('hidden');
  bulkActionBar.innerHTML = `
    <span class="bulk-count">${n} Jenis Print dipilih</span>
    <div class="spacer"></div>
    <button type="button" class="btn-secondary" id="bulkClearBtn">Batal Pilih</button>
    <button type="button" class="btn-primary" id="bulkDownloadBtn">⬇️ Download Excel Gabungan</button>
  `;
  document.getElementById('bulkClearBtn').addEventListener('click', () => {
    state.bulkSelected.clear();
    renderBulkActionBar();
    renderBlocks();
  });
  document.getElementById('bulkDownloadBtn').addEventListener('click', () => {
    exportBulkSelected();
  });
}

function exportBulkSelected() {
  const selectedBlocks = state.groups.filter(g => state.bulkSelected.has(g.jenisPrint));
  if (selectedBlocks.length === 0) return;
  const metricLabel = currentMetricLabel();
  const ws = buildWorksheetFromBlocks(selectedBlocks, metricLabel);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Aging');
  XLSX.writeFile(wb, `Aging_Terpilih_${selectedBlocks.length}JenisPrint_${dateStamp()}.xlsx`);
}

function renderBlocks() {
  const query = searchBox.value.trim().toLowerCase();
  blocksContainer.innerHTML = '';

  const visibleGroups = state.groups.filter(g =>
    !query || g.jenisPrint.toLowerCase().includes(query)
  );

  visibleGroups.forEach(block => {
    const id = blockId(block);
    const el = document.createElement('div');
    el.className = 'block' + (state.openBlocks.has(id) ? ' open' : '');
    el.innerHTML = `
      <div class="block-header">
        <input type="checkbox" class="block-select-checkbox" title="Pilih untuk download gabungan" ${state.bulkSelected.has(block.jenisPrint) ? 'checked' : ''} />
        <span class="chevron">▶</span>
        <span class="jp-name">${escapeHtml(block.jenisPrint)}</span>
        <span class="jp-uom">${escapeHtml(block.dominantUom)}</span>
        <span class="jp-total">Grand Total: ${fmtNum(block.grandTotal)} · ${block.rowCount.toLocaleString('id-ID')} baris</span>
        <button type="button" class="btn-download-block" title="Download data ${escapeHtml(block.jenisPrint)} ke Excel">⬇️ Excel</button>
      </div>
      <div class="block-body">${blockToTableHTML(block)}</div>
    `;
    el.querySelector('.block-header').addEventListener('click', (e) => {
      if (e.target.closest('.block-select-checkbox') || e.target.closest('.btn-download-block')) return;
      el.classList.toggle('open');
      if (el.classList.contains('open')) state.openBlocks.add(id);
      else state.openBlocks.delete(id);
    });
    el.querySelector('.btn-download-block').addEventListener('click', (e) => {
      e.stopPropagation();
      exportSingleBlock(block);
    });
    el.querySelector('.block-select-checkbox').addEventListener('click', (e) => {
      e.stopPropagation();
    });
    el.querySelector('.block-select-checkbox').addEventListener('change', (e) => {
      if (e.target.checked) state.bulkSelected.add(block.jenisPrint);
      else state.bulkSelected.delete(block.jenisPrint);
      renderBulkActionBar();
      updateBlockCheckboxHighlight(el, e.target.checked);
    });
    if (state.bulkSelected.has(block.jenisPrint)) el.classList.add('selected-for-export');
    blocksContainer.appendChild(el);
  });

  // Overall summary block, always shown at the bottom, matching the
  // "(Multiple Items)" combined table found in the Master Report.
  // Includes a checkbox-dropdown filter to choose which Jenis Print feed into it.
  if (state.overallBlock) {
    const ob = state.overallBlock;
    const id = blockId(ob);
    const el = document.createElement('div');
    el.className = 'block' + (state.openBlocks.has(id) ? ' open' : '');
    const allJenis = state.groups.map(g => g.jenisPrint);
    const selectedCount = state.selectedJenisPrint.size;
    el.innerHTML = `
      <div class="block-header">
        <span class="chevron">▶</span>
        <span class="jp-name">TOTAL KESELURUHAN (Semua Jenis Print)</span>
        <span class="jp-uom">Semua UOM</span>
        <span class="jp-total">Grand Total: ${fmtNum(ob.grandTotal)} · ${ob.rowCount.toLocaleString('id-ID')} baris</span>
        <div class="jp-filter">
          <button type="button" class="btn-filter-toggle">🔎 Filter Jenis Print (${selectedCount}/${allJenis.length})</button>
          <div class="filter-panel ${state.filterPanelOpen ? '' : 'hidden'}">
            <div class="filter-panel-actions">
              <button type="button" class="link-btn" data-action="select-all">Pilih Semua</button>
              <button type="button" class="link-btn" data-action="clear-all">Kosongkan</button>
            </div>
            <div class="filter-list">
              ${allJenis.map(jp => `
                <label class="filter-item">
                  <input type="checkbox" value="${escapeHtml(jp)}" ${state.selectedJenisPrint.has(jp) ? 'checked' : ''} />
                  <span>${escapeHtml(jp)}</span>
                </label>
              `).join('')}
            </div>
          </div>
        </div>
        <button type="button" class="btn-download-block" title="Download TOTAL KESELURUHAN ke Excel">⬇️ Excel</button>
      </div>
      <div class="block-body">${blockToTableHTML(ob)}</div>
    `;
    el.querySelector('.block-header').addEventListener('click', (e) => {
      if (e.target.closest('.jp-filter') || e.target.closest('.btn-download-block')) return;
      el.classList.toggle('open');
      if (el.classList.contains('open')) state.openBlocks.add(id);
      else state.openBlocks.delete(id);
    });
    el.querySelector('.btn-download-block').addEventListener('click', (e) => {
      e.stopPropagation();
      exportSingleBlock(ob);
    });

    const filterToggleBtn = el.querySelector('.btn-filter-toggle');
    const filterPanel = el.querySelector('.filter-panel');
    filterToggleBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      state.filterPanelOpen = !state.filterPanelOpen;
      filterPanel.classList.toggle('hidden', !state.filterPanelOpen);
    });
    filterPanel.addEventListener('click', (e) => e.stopPropagation());
    filterPanel.querySelectorAll('input[type=checkbox]').forEach(cb => {
      cb.addEventListener('change', () => {
        if (cb.checked) state.selectedJenisPrint.add(cb.value);
        else state.selectedJenisPrint.delete(cb.value);
        computeOverallBlock();
        renderBlocks();
      });
    });
    filterPanel.querySelector('[data-action="select-all"]').addEventListener('click', () => {
      state.selectedJenisPrint = new Set(allJenis);
      computeOverallBlock();
      renderBlocks();
    });
    filterPanel.querySelector('[data-action="clear-all"]').addEventListener('click', () => {
      state.selectedJenisPrint = new Set();
      computeOverallBlock();
      renderBlocks();
    });

    blocksContainer.appendChild(el);
  }

  if (visibleGroups.length === 0) {
    blocksContainer.innerHTML = '<p style="color:var(--muted)">Tidak ada Jenis Print yang cocok dengan pencarian.</p>';
  }

  renderBulkActionBar();
}

// Close the filter dropdown if the user clicks anywhere else on the page (registered once).
// Uses mousedown + capture phase so it evaluates the click target *before* any
// subsequent re-render (triggered by checkbox 'change' events) detaches it from the DOM.
document.addEventListener('mousedown', closeFilterPanelOnOutsideClick, true);

function closeFilterPanelOnOutsideClick(e) {
  if (!state.filterPanelOpen) return;
  if (e.target.closest('.jp-filter')) return;
  state.filterPanelOpen = false;
  const panel = document.querySelector('.filter-panel');
  if (panel) panel.classList.add('hidden');
}

metricSelect.addEventListener('change', () => { buildAndRender(); });
sortSelect.addEventListener('change', () => { sortGroups(); renderBlocks(); });
searchBox.addEventListener('input', () => renderBlocks());
expandAllBtn.addEventListener('click', () => {
  document.querySelectorAll('.block').forEach(b => b.classList.add('open'));
});
collapseAllBtn.addEventListener('click', () => {
  document.querySelectorAll('.block').forEach(b => b.classList.remove('open'));
});

// ---------------- Export to Excel ----------------

function currentMetricLabel() {
  return state.metric === 'sum' ? 'Sum of Quantity' : 'Count of Quantity';
}

function dateStamp() {
  return new Date().toISOString().slice(0, 10);
}

// Turns a valid filename by stripping characters Windows/Excel don't like.
function safeFileName(name) {
  return String(name).replace(/[\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim();
}

function buildWorksheetFromBlocks(blocks, metricLabel) {
  const aoa = [];
  const merges = [];
  aoa.push(['STOCK AGING']);
  aoa.push([]);
  blocks.forEach(block => appendBlockToAoa(aoa, merges, block, metricLabel));

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 14 }, { wch: 30 },
    { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 },
  ];
  return ws;
}

// Export the full report: every Jenis Print block + the TOTAL KESELURUHAN block.
exportBtn.addEventListener('click', () => {
  if (!state.groups.length) return;
  const metricLabel = currentMetricLabel();

  const groupsForExport = [...state.groups].sort((a, b) =>
    state.sortMode === 'alpha' ? a.jenisPrint.localeCompare(b.jenisPrint) : b.grandTotal - a.grandTotal
  );
  const blocksForExport = state.overallBlock ? [...groupsForExport, state.overallBlock] : groupsForExport;

  const ws = buildWorksheetFromBlocks(blocksForExport, metricLabel);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Aging');
  XLSX.writeFile(wb, `Master_Report_Aging_${dateStamp()}.xlsx`);
});

// Export just one block (one Jenis Print, or the TOTAL KESELURUHAN block) to its own file.
function exportSingleBlock(block) {
  const metricLabel = currentMetricLabel();
  const ws = buildWorksheetFromBlocks([block], metricLabel);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Aging');
  const label = block.isOverall ? 'Total_Keseluruhan' : block.jenisPrint;
  XLSX.writeFile(wb, `Aging_${safeFileName(label)}_${dateStamp()}.xlsx`);
}

function appendBlockToAoa(aoa, merges, block, metricLabel) {
  aoa.push(['Jenis Print', block.jenisPrint, block.dominantUom]);
  aoa.push([]);
  aoa.push([metricLabel, '', 'Aging']);

  const headerRow = ['Gramasi', 'Stock Owner', ...block.agingCols, 'Grand Total'];
  aoa.push(headerRow);

  block.dataRows.forEach(row => {
    aoa.push([
      row.gramasi, // '' when repeated, matching the pivot-style outline look
      row.owner,
      ...block.agingCols.map(c => row.values[c] || ''),
      row.rowTotal,
    ]);
  });

  const totalRow = ['Grand Total', '', ...block.agingCols.map(c => block.colTotals[c] || ''), block.grandTotal];
  aoa.push(totalRow);
  aoa.push([]); // spacer between blocks
}
