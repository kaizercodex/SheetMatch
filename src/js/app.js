(() => {
  'use strict';

  const Core = window.SheetMatchCore;
  const PAGE_SIZE = 100;
  const TAB_LABELS = {
    matched: 'Persamaan',
    only1: 'Hanya File 1',
    only2: 'Hanya File 2'
  };
  const SYSTEM_HEADERS = new Set([
    '_Status',
    '_CocokDengan',
    '_Duplikat',
    '_StatusNilai',
    '_SelisihNilai'
  ]);

  const createEmptyFileState = () => ({
    name: '',
    workbook: null,
    sheetName: '',
    headerRow: 1,
    headers: [],
    rows: [],
    keyCol: '',
    keyCol2: '',
    valCol: '',
    showPreview: false
  });

  const state = {
    files: {
      1: createEmptyFileState(),
      2: createEmptyFileState()
    },
    results: {
      matched: [],
      only1: [],
      only2: [],
      headersMatched: [],
      headersOnly1: [],
      headersOnly2: [],
      summary: null
    },
    activeTab: 'matched',
    searchQuery: '',
    onlyValueDiff: false,
    page: 1,
    compared: false,
    visibleColumns: {
      matched: null,
      only1: null,
      only2: null
    },
    columnAliases: {
      matched: {},
      only1: {},
      only2: {}
    },
    editingHeader: null,
    colPickerOpen: false,
    colSearchQuery: '',
    rowColors: {
      matched: new WeakMap(),
      only1: new WeakMap(),
      only2: new WeakMap()
    },
    rowColorCounts: {
      matched: 0,
      only1: 0,
      only2: 0
    },
    activeColorRow: null
  };

  let pendingRenameCol = null;
  let renderedPageRows = [];

  const el = (id) => document.getElementById(id);

  let toastTimer = null;

  /**
   * Display a temporary toast notification.
   */
  function showToast(msg, type = 'info') {
    const toast = el('toast');
    const colors = {
      info: 'bg-slate-900 text-white',
      success: 'bg-emerald-700 text-white',
      error: 'bg-rose-700 text-white',
      warn: 'bg-amber-600 text-white'
    };
    toast.className = `fixed bottom-5 right-5 z-50 max-w-sm rounded-xl px-4 py-3 text-sm font-medium shadow-lg transition-all ${colors[type] || colors.info}`;
    toast.textContent = msg;
    toast.classList.remove('hidden');
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toast.classList.add('hidden'), 3200);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function syncActionButtons() {
    const f1 = state.files[1];
    const f2 = state.files[2];
    const hasAnyFile = Boolean(f1.workbook || f2.workbook);
    const readyToCompare = Boolean(f1.workbook && f1.keyCol && f2.workbook && f2.keyCol);

    el('btnCompare').disabled = !readyToCompare;
    el('btnReset').classList.toggle('hidden', !hasAnyFile);
    el('btnSwapFiles').classList.toggle('hidden', !hasAnyFile);
  }

  /**
   * Populate key column, optional secondary key, and value column dropdowns for a slot.
   */
  function populateSlotSelectors(slot) {
    const f = state.files[slot];
    const headers = f.headers;
    const headerOptions = headers.map(h => `<option value="${escapeHtml(h)}">${escapeHtml(h)}</option>`).join('');

    // Primary key column
    const keySelect = el(`keyCol${slot}`);
    keySelect.innerHTML = headerOptions;
    if (f.keyCol && headers.includes(f.keyCol)) {
      keySelect.value = f.keyCol;
    } else {
      f.keyCol = Core.pickDefaultKeyColumn(headers);
      keySelect.value = f.keyCol;
    }

    // Optional secondary key column
    const key2Select = el(`keyCol2_${slot}`);
    key2Select.innerHTML = `<option value="">(Tidak pakai)</option>${headerOptions}`;
    if (f.keyCol2 && headers.includes(f.keyCol2) && f.keyCol2 !== f.keyCol) {
      key2Select.value = f.keyCol2;
    } else {
      f.keyCol2 = '';
      key2Select.value = '';
    }

    // Optional value comparison column
    const valSelect = el(`valCol${slot}`);
    valSelect.innerHTML = `<option value="">Nilai File ${slot}: Tidak dibandingkan</option>${headerOptions}`;
    valSelect.disabled = headers.length === 0;
    if (f.valCol && headers.includes(f.valCol)) {
      valSelect.value = f.valCol;
    } else {
      f.valCol = '';
      valSelect.value = '';
    }
  }

  /**
   * Render up to 5 preview rows inside the upload card for header verification.
   */
  function renderPreview(slot) {
    const f = state.files[slot];
    const wrap = el(`previewWrap${slot}`);
    const btn = el(`btnPreview${slot}`);
    const thead = el(`previewThead${slot}`);
    const tbody = el(`previewTbody${slot}`);

    wrap.classList.toggle('hidden', !f.showPreview);
    btn.textContent = f.showPreview ? 'Sembunyikan Preview' : 'Lihat Preview (5 baris)';

    if (!f.showPreview) return;

    if (f.headers.length === 0) {
      thead.innerHTML = '';
      tbody.innerHTML = '<tr><td class="p-3 text-slate-400">Tidak ada kolom terbaca.</td></tr>';
      return;
    }

    thead.innerHTML = `<tr>${f.headers.map(h => {
      const isKey = h === f.keyCol || (f.keyCol2 && h === f.keyCol2);
      return `<th class="px-2.5 py-1.5 font-semibold whitespace-nowrap border-b border-slate-200 ${isKey ? 'text-blue-700 bg-blue-50/70' : ''}">${escapeHtml(h)}</th>`;
    }).join('')}</tr>`;

    const sampleRows = f.rows.slice(0, 5);
    if (sampleRows.length === 0) {
      tbody.innerHTML = `<tr><td colspan="${f.headers.length}" class="p-3 text-center text-slate-400">Tidak ada baris data setelah baris header.</td></tr>`;
      return;
    }

    tbody.innerHTML = sampleRows.map(r => (
      `<tr>${f.headers.map(h => `<td class="px-2.5 py-1.5 whitespace-nowrap text-slate-600">${escapeHtml(r[h] ?? '')}</td>`).join('')}</tr>`
    )).join('');
  }

  /**
   * Synchronize all UI controls for a slot from state.files[slot].
   */
  function syncSlotUI(slot) {
    const f = state.files[slot];
    const sheetSel = el(`sheet${slot}`);

    if (!f.workbook) {
      el(`fileInput${slot}`).value = '';
      el(`dropLabel${slot}`).textContent = 'Klik atau tarik file Excel/CSV ke sini';
      el(`file${slot}Badge`).textContent = 'Belum ada file';
      el(`file${slot}Badge`).className = 'text-xs text-slate-400';
      el(`config${slot}`).classList.add('hidden');
      sheetSel.innerHTML = '';
      populateSlotSelectors(slot);
      renderPreview(slot);
      syncActionButtons();
      return;
    }

    el(`dropLabel${slot}`).textContent = f.name;
    el(`config${slot}`).classList.remove('hidden');
    sheetSel.innerHTML = f.workbook.SheetNames.map(s => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join('');
    sheetSel.value = f.sheetName;
    el(`headerRow${slot}`).value = f.headerRow;

    el(`file${slot}Badge`).textContent = `${f.rows.length} baris · ${f.headers.length} kolom`;
    el(`file${slot}Badge`).className = 'text-xs font-medium text-emerald-700';

    populateSlotSelectors(slot);
    renderPreview(slot);
    syncActionButtons();
  }

  function parseSheet(slot) {
    const f = state.files[slot];
    if (!f.workbook || !f.sheetName) return;
    const ws = f.workbook.Sheets[f.sheetName];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

    const headerIdx = Math.max(0, Math.min(f.headerRow - 1, Math.max(aoa.length - 1, 0)));
    const rawHeaders = aoa[headerIdx] || [];
    const seen = {};
    const headers = [];

    for (let c = 0; c < rawHeaders.length; c++) {
      let name = String(rawHeaders[c] ?? '').trim();
      if (!name) name = `Kolom_${XLSX.utils.encode_col(c)}`;
      if (seen[name]) {
        seen[name] += 1;
        name = `${name} (${seen[name]})`;
      } else {
        seen[name] = 1;
      }
      headers.push(name);
    }

    const rows = [];
    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const arr = aoa[r] || [];
      const hasData = arr.some(v => v !== null && v !== undefined && String(v).trim() !== '');
      if (!hasData) continue;
      const obj = {};
      for (let c = 0; c < headers.length; c++) {
        obj[headers[c]] = arr[c] ?? '';
      }
      rows.push(obj);
    }

    f.headers = headers;
    f.rows = rows;
    resetVisibleColumns();
    syncSlotUI(slot);
  }

  function handleWorkbook(slot, workbook, fileName) {
    const f = state.files[slot];
    f.name = fileName;
    f.workbook = workbook;
    f.sheetName = workbook.SheetNames[0] || '';

    const ws = workbook.Sheets[f.sheetName];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    f.headerRow = Core.detectHeaderRow(aoa);

    parseSheet(slot);
    showToast(`File ${slot} berhasil dimuat: ${fileName}`, 'success');
  }

  function readFile(slot, file) {
    if (!file) return;
    if (typeof XLSX === 'undefined') {
      showToast('Library pembaca Excel gagal dimuat. Periksa koneksi internet.', 'error');
      return;
    }
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array' });
        handleWorkbook(slot, wb, file.name);
      } catch (err) {
        showToast(`Gagal membaca File ${slot}: format tidak valid.`, 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function getActiveOptions() {
    return {
      mode: el('matchMode').value,
      ignoreCase: el('ignoreCase').checked,
      trimSpaces: el('trimSpaces').checked,
      ignorePunctuation: el('ignorePunctuation').checked,
      ignoreLeadingZeros: el('ignoreLeadingZeros').checked,
      includeFile2Cols: el('includeFile2Cols').checked,
      valueCol1: state.files[1].valCol,
      valueCol2: state.files[2].valCol
    };
  }

  function compareFiles() {
    const f1 = state.files[1];
    const f2 = state.files[2];
    const options = getActiveOptions();

    if ((options.valueCol1 && !options.valueCol2) || (!options.valueCol1 && options.valueCol2)) {
      showToast('Pilih kolom nilai pada kedua file untuk membandingkan nilai, atau kosongkan keduanya.', 'warn');
      return;
    }

    const keyCols1 = [f1.keyCol, f1.keyCol2].filter(Boolean);
    const keyCols2 = [f2.keyCol, f2.keyCol2].filter(Boolean);

    if (keyCols1.length !== keyCols2.length) {
      showToast('Jumlah kolom kunci File 1 dan File 2 harus sama (sama-sama 1 kunci atau 2 kunci).', 'warn');
      return;
    }

    const result = Core.compareDatasets({
      rows1: f1.rows,
      headers1: f1.headers,
      keyCols1,
      rows2: f2.rows,
      headers2: f2.headers,
      keyCols2,
      options
    });

    state.results = result;
    state.compared = true;
    state.onlyValueDiff = false;
    state.page = 1;
    el('onlyValueDiff').checked = false;

    ['matched', 'only1', 'only2'].forEach(tab => {
      const headers = getAllHeadersForTab(tab);
      state.visibleColumns[tab] = Core.reconcileSelectedColumns(
        headers,
        state.visibleColumns[tab]
      );
      state.columnAliases[tab] = Core.reconcileColumnAliases(
        headers,
        state.columnAliases[tab]
      );
    });
    state.editingHeader = null;
    pendingRenameCol = null;
    resetRowColors();
    setColPickerOpen(false);

    const { summary } = result;
    el('kpiTotal1').textContent = summary.total1;
    el('kpiMatched').textContent = summary.matchedCount;
    el('kpiOnly1').textContent = summary.only1Count;
    el('kpiOnly2').textContent = summary.only2Count;

    el('tabCountMatched').textContent = summary.matchedCount;
    el('tabCountOnly1').textContent = summary.only1Count;
    el('tabCountOnly2').textContent = summary.only2Count;
    el('diffCountBadge').textContent = summary.valueDiffCount;

    // Duplicate warning banner
    if (summary.hasAnyDuplicates) {
      const parts = [];
      if (summary.dupKeys1 > 0) parts.push(`${summary.dupKeys1} kunci duplikat (${summary.dupRows1} baris) di File 1`);
      if (summary.dupKeys2 > 0) parts.push(`${summary.dupKeys2} kunci duplikat (${summary.dupRows2} baris) di File 2`);
      el('dupBannerText').textContent = `Terdeteksi ${parts.join(' dan ')}. Periksa kolom Duplikat Kunci pada tabel hasil.`;
      el('dupBanner').classList.remove('hidden');
    } else {
      el('dupBanner').classList.add('hidden');
    }

    el('partialNote').classList.toggle('hidden', summary.mode !== 'contains');
    el('emptyState').classList.add('hidden');
    el('resultsSection').classList.remove('hidden');

    renderTable();
    showToast(`Selesai! Ditemukan ${summary.matchedCount} data yang sama.`, 'success');
  }

  function getAllHeadersForTab(tab = state.activeTab) {
    if (tab === 'only2') return state.results.headersOnly2 || [];
    if (tab === 'only1') return state.results.headersOnly1 || [];
    return state.results.headersMatched || [];
  }

  function getVisibleHeadersForTab(tab = state.activeTab) {
    return Core.resolveVisibleHeaders(getAllHeadersForTab(tab), state.visibleColumns[tab]);
  }

  function setColPickerOpen(isOpen) {
    state.colPickerOpen = Boolean(isOpen);
    const menu = el('colPickerMenu');
    const btn = el('btnColumnPicker');
    if (menu) menu.classList.toggle('hidden', !state.colPickerOpen);
    if (btn) btn.setAttribute('aria-expanded', String(state.colPickerOpen));
    if (state.colPickerOpen) {
      renderColumnPickerList();
      const input = el('colSearchInput');
      if (input) input.focus();
    }
  }

  function resetVisibleColumns() {
    state.visibleColumns = { matched: null, only1: null, only2: null };
    state.columnAliases = { matched: {}, only1: {}, only2: {} };
    state.editingHeader = null;
    pendingRenameCol = null;
    state.colSearchQuery = '';
    const colSearch = el('colSearchInput');
    if (colSearch) colSearch.value = '';
    resetRowColors();
    setColPickerOpen(false);
  }

  function resetRowColors(tab = null) {
    closeRowColorPopover();
    if (tab) {
      state.rowColors[tab] = new WeakMap();
      state.rowColorCounts[tab] = 0;
    } else {
      state.rowColors = {
        matched: new WeakMap(),
        only1: new WeakMap(),
        only2: new WeakMap()
      };
      state.rowColorCounts = {
        matched: 0,
        only1: 0,
        only2: 0
      };
    }
    syncResetColorsButton();
  }

  function setRowColor(tab, rowObj, rawHex) {
    if (!rowObj) return;
    const map = state.rowColors[tab];
    if (!map) return;
    const prev = map.get(rowObj) || '';
    const next = Core.normalizeHexColor(rawHex);

    if (!next) {
      if (prev) {
        map.delete(rowObj);
        state.rowColorCounts[tab] = Math.max(0, state.rowColorCounts[tab] - 1);
      }
    } else {
      if (!prev) {
        state.rowColorCounts[tab] += 1;
      }
      map.set(rowObj, next);
    }
    syncResetColorsButton();
  }

  function syncResetColorsButton() {
    const btn = el('btnResetRowColors');
    const badge = el('rowColorCountBadge');
    const count = state.rowColorCounts[state.activeTab] || 0;
    if (badge) badge.textContent = String(count);
    if (btn) btn.classList.toggle('hidden', count === 0);
  }

  function closeRowColorPopover() {
    state.activeColorRow = null;
    const pop = el('rowColorPopover');
    if (pop) pop.classList.add('hidden');
  }

  function openRowColorPopover(rowObj, anchorBtn) {
    const pop = el('rowColorPopover');
    if (!pop || !rowObj || !anchorBtn) return;

    state.activeColorRow = rowObj;
    const currentHex = state.rowColors[state.activeTab].get(rowObj) || '';
    const customInput = el('customRowColorInput');
    if (customInput) customInput.value = currentHex || '#FEF9C3';

    pop.querySelectorAll('button[data-color]').forEach(btn => {
      const isSelected = currentHex && btn.dataset.color.toUpperCase() === currentHex.toUpperCase();
      btn.classList.toggle('ring-2', isSelected);
      btn.classList.toggle('ring-blue-600', isSelected);
      btn.classList.toggle('ring-offset-1', isSelected);
    });

    pop.classList.remove('hidden');

    if (anchorBtn.getBoundingClientRect) {
      const rect = anchorBtn.getBoundingClientRect();
      const popW = pop.offsetWidth || 224;
      const popH = pop.offsetHeight || 156;
      const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
      const vh = typeof window !== 'undefined' ? window.innerHeight : 720;

      let top = rect.bottom + 6;
      if (top + popH > vh - 12 && rect.top - popH - 6 >= 12) {
        top = rect.top - popH - 6;
      }
      let left = rect.left;
      if (left + popW > vw - 12) {
        left = vw - popW - 12;
      }
      if (left < 12) left = 12;

      pop.style.top = `${Math.round(top)}px`;
      pop.style.left = `${Math.round(left)}px`;
    }
  }

  function syncResetNamesButton() {
    const btn = el('btnColResetNames');
    if (!btn) return;
    const hasCustom = Object.keys(state.columnAliases[state.activeTab] || {}).length > 0;
    btn.classList.toggle('hidden', !hasCustom);
  }

  function updateColumnPickerBadge() {
    const allHeaders = getAllHeadersForTab(state.activeTab);
    const visibleHeaders = getVisibleHeadersForTab(state.activeTab);
    const badge = el('colCountBadge');
    if (!badge) return;

    badge.textContent = `${visibleHeaders.length}/${allHeaders.length}`;
    if (allHeaders.length === 0) {
      badge.className = 'inline-flex items-center rounded-md bg-slate-100 px-1.5 py-0.5 text-xs font-semibold text-slate-500';
    } else if (visibleHeaders.length === 0) {
      badge.className = 'inline-flex items-center rounded-md bg-rose-100 px-1.5 py-0.5 text-xs font-semibold text-rose-800';
    } else if (visibleHeaders.length < allHeaders.length) {
      badge.className = 'inline-flex items-center rounded-md bg-blue-100 px-1.5 py-0.5 text-xs font-semibold text-blue-800';
    } else {
      badge.className = 'inline-flex items-center rounded-md bg-slate-100 px-1.5 py-0.5 text-xs font-semibold text-slate-700';
    }
    syncResetNamesButton();
    syncResetColorsButton();
  }

  function getGroupedHeadersForTab(tab = state.activeTab) {
    const allHeaders = getAllHeadersForTab(tab);
    const f1Set = new Set(state.files[1].headers || []);
    const sysCols = [];
    const primaryCols = [];
    const secondaryCols = [];

    allHeaders.forEach(h => {
      if (SYSTEM_HEADERS.has(h)) {
        sysCols.push(h);
      } else if (tab === 'matched' && !f1Set.has(h)) {
        secondaryCols.push(h);
      } else {
        primaryCols.push(h);
      }
    });

    const groups = [];
    if (sysCols.length > 0) groups.push({ title: 'Kolom Sistem', headers: sysCols });
    if (primaryCols.length > 0) {
      groups.push({
        title: tab === 'only2' ? 'Kolom File 2' : 'Kolom File 1',
        headers: primaryCols
      });
    }
    if (secondaryCols.length > 0) groups.push({ title: 'Kolom File 2', headers: secondaryCols });
    return groups;
  }

  function renderColumnPickerList() {
    const listEl = el('colPickerList');
    if (!listEl) return;

    const tab = state.activeTab;
    const allHeaders = getAllHeadersForTab(tab);
    const selectedSet = state.visibleColumns[tab] === null
      ? new Set(allHeaders)
      : state.visibleColumns[tab];
    const q = state.colSearchQuery.trim().toLowerCase();

    const groups = getGroupedHeadersForTab(tab);
    const htmlParts = [];

    groups.forEach(group => {
      const filtered = q
        ? group.headers.filter(h => headerDisplay(h).toLowerCase().includes(q) || h.toLowerCase().includes(q))
        : group.headers;
      if (filtered.length === 0) return;

      const itemsHtml = filtered.map(h => {
        const checked = selectedSet.has(h) ? 'checked' : '';
        const displayLabel = headerDisplay(h, tab);
        const defaultLabel = getDefaultHeaderLabel(h);
        const isRenamed = Boolean(state.columnAliases[tab] && state.columnAliases[tab][h]);
        const titleText = isRenamed ? `Nama asli: ${defaultLabel}` : displayLabel;
        const labelHtml = isRenamed
          ? `<span class="truncate text-blue-700 font-medium" title="${escapeHtml(titleText)}">${escapeHtml(displayLabel)}</span>`
          : `<span class="truncate" title="${escapeHtml(titleText)}">${escapeHtml(displayLabel)}</span>`;
        return `<label class="flex items-center gap-2 px-2 py-1.5 rounded-lg hover:bg-slate-50 cursor-pointer select-none text-xs text-slate-700">
          <input type="checkbox" data-col="${escapeHtml(h)}" ${checked} class="w-3.5 h-3.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500 shrink-0" />
          ${labelHtml}
        </label>`;
      }).join('');

      htmlParts.push(`<div>
        <div class="px-2 pb-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400">${escapeHtml(group.title)}</div>
        <div class="space-y-0.5">${itemsHtml}</div>
      </div>`);
    });

    listEl.innerHTML = htmlParts.length > 0
      ? htmlParts.join('')
      : '<div class="py-4 text-center text-xs text-slate-400">Tidak ada kolom yang cocok.</div>';
  }

  function getActiveDataset() {
    const tab = state.activeTab;
    const { summary } = state.results;
    let rows = state.results[tab] || [];
    const headers = getVisibleHeadersForTab(tab);

    if (tab === 'matched' && summary && summary.compareValues && state.onlyValueDiff) {
      rows = rows.filter(r => r._StatusNilai === 'Berbeda');
    }

    const q = state.searchQuery.trim().toLowerCase();
    if (!q) return { headers, rows };

    const filtered = rows.filter(r =>
      headers.some(h => String(r[h] ?? '').toLowerCase().includes(q))
    );
    return { headers, rows: filtered };
  }

  function getDefaultHeaderLabel(h) {
    const labels = {
      _Status: 'Status',
      _CocokDengan: 'Cocok Dengan (File 2)',
      _Duplikat: 'Duplikat Kunci',
      _StatusNilai: 'Status Nilai',
      _SelisihNilai: 'Selisih (F1 - F2)'
    };
    return labels[h] || h;
  }

  function headerDisplay(h, tab = state.activeTab) {
    const aliases = state.columnAliases && state.columnAliases[tab];
    if (aliases && aliases[h]) {
      return aliases[h];
    }
    return getDefaultHeaderLabel(h);
  }

  function renderTable(options = {}) {
    const { skipColPickerList = false } = options;
    const { summary } = state.results;
    const showDiffFilter = Boolean(state.activeTab === 'matched' && summary && summary.compareValues);
    el('onlyDiffWrap').classList.toggle('hidden', !showDiffFilter);

    document.querySelectorAll('.tab-btn').forEach(btn => {
      const isActive = btn.dataset.tab === state.activeTab;
      if (isActive) {
        const activeColor = btn.dataset.tab === 'matched'
          ? 'bg-emerald-600 text-white'
          : btn.dataset.tab === 'only1'
            ? 'bg-amber-600 text-white'
            : 'bg-indigo-600 text-white';
        btn.className = `tab-btn px-3 py-1.5 rounded-lg text-sm font-semibold ${activeColor} transition`;
      } else {
        btn.className = 'tab-btn px-3 py-1.5 rounded-lg text-sm font-medium bg-slate-100 text-slate-700 hover:bg-slate-200 transition';
      }
    });

    updateColumnPickerBadge();
    if (state.colPickerOpen && !skipColPickerList) {
      renderColumnPickerList();
    }

    const { headers, rows } = getActiveDataset();
    const thead = el('resultThead');
    const tbody = el('resultTbody');

    if (headers.length === 0) {
      renderedPageRows = [];
      thead.innerHTML = '';
      tbody.innerHTML = '<tr><td class="p-8 text-center text-slate-400">Tidak ada kolom yang dipilih. Klik tombol <strong>Kolom</strong> untuk menampilkan kolom.</td></tr>';
      el('pageInfo').textContent = 'Menampilkan 0 baris';
      el('pageNum').textContent = '1 / 1';
      el('btnPrevPage').disabled = true;
      el('btnNextPage').disabled = true;
      return;
    }

    const tabAliases = state.columnAliases[state.activeTab] || {};
    const colorHeaderHtml = '<th class="w-12 px-2 py-2.5 text-center font-semibold whitespace-nowrap border-b border-slate-200 select-none" title="Pilih warna latar tiap baris (tampil di UI & Excel)">Warna</th>';
    thead.innerHTML = `<tr>${colorHeaderHtml}${headers.map(h => {
      const currentLabel = headerDisplay(h, state.activeTab);
      const defaultLabel = getDefaultHeaderLabel(h);
      if (state.editingHeader === h) {
        return `<th class="px-2 py-1.5 font-semibold whitespace-nowrap border-b border-slate-200 bg-blue-50/70">
          <input type="text" data-rename-input="${escapeHtml(h)}" value="${escapeHtml(currentLabel)}" maxlength="80" aria-label="Ubah nama kolom ${escapeHtml(defaultLabel)}" class="normal-case tracking-normal font-medium text-slate-900 bg-white border border-blue-400 rounded-md px-2 py-1 text-xs min-w-[140px] w-full focus:outline-none focus:ring-2 focus:ring-blue-500/30" />
        </th>`;
      }
      const isRenamed = Boolean(tabAliases[h]);
      const titleText = isRenamed
        ? `Nama asli: ${defaultLabel} · Klik untuk ubah nama kolom`
        : 'Klik untuk ubah nama kolom';
      const labelColor = isRenamed ? 'text-blue-700' : '';
      const dot = isRenamed ? '<span class="w-1.5 h-1.5 rounded-full bg-blue-500 shrink-0" aria-hidden="true"></span>' : '';
      return `<th data-rename-col="${escapeHtml(h)}" title="${escapeHtml(titleText)}" class="group px-3 py-2.5 font-semibold whitespace-nowrap border-b border-slate-200 cursor-pointer hover:bg-slate-200/70 transition select-none">
        <div class="inline-flex items-center gap-1.5 ${labelColor}">
          ${dot}
          <span>${escapeHtml(currentLabel)}</span>
          <svg class="w-3 h-3 text-slate-400 opacity-50 group-hover:opacity-100 group-hover:text-blue-600 transition shrink-0 pointer-events-none" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" aria-hidden="true">
            <path stroke-linecap="round" stroke-linejoin="round" d="M16.862 4.487a2.1 2.1 0 112.97 2.97L7.5 19.79 3 21l1.21-4.5L16.862 4.487z" />
          </svg>
        </div>
      </th>`;
    }).join('')}</tr>`;

    const renameInput = thead.querySelector ? thead.querySelector('input[data-rename-input]') : null;
    if (renameInput) {
      let handled = false;
      let cancelled = false;

      const commitRename = () => {
        if (handled || cancelled) return;
        handled = true;
        const colKey = renameInput.dataset.renameInput;
        const tab = state.activeTab;
        const allHeaders = getAllHeadersForTab(tab);
        const check = Core.validateColumnAlias({
          targetHeader: colKey,
          nextName: renameInput.value,
          allHeaders,
          aliases: state.columnAliases[tab],
          defaultLabelFn: getDefaultHeaderLabel
        });

        if (!check.ok) {
          showToast(`Nama kolom "${renameInput.value.trim()}" sudah digunakan oleh kolom "${check.conflictLabel}".`, 'warn');
          handled = false;
          pendingRenameCol = null;
          setTimeout(() => {
            if (state.editingHeader === colKey && renameInput.focus) {
              renameInput.focus();
              if (renameInput.select) renameInput.select();
            }
          }, 0);
          return;
        }

        if (check.reset) {
          delete state.columnAliases[tab][colKey];
        } else {
          state.columnAliases[tab][colKey] = check.value;
        }

        const nextCol = pendingRenameCol;
        pendingRenameCol = null;
        state.editingHeader = nextCol && nextCol !== colKey ? nextCol : null;
        renderTable();
      };

      renameInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          commitRename();
        } else if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          cancelled = true;
          pendingRenameCol = null;
          state.editingHeader = null;
          renderTable();
        }
      });

      renameInput.addEventListener('blur', () => {
        commitRename();
      });

      if (renameInput.focus) renameInput.focus();
      if (renameInput.select) renameInput.select();
    }

    const totalPages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
    if (state.page > totalPages) state.page = totalPages;
    const start = (state.page - 1) * PAGE_SIZE;
    const pageRows = rows.slice(start, start + PAGE_SIZE);
    renderedPageRows = pageRows;

    if (pageRows.length === 0) {
      tbody.innerHTML = `<tr><td colspan="${headers.length + 1}" class="p-8 text-center text-slate-400">Tidak ada data yang cocok dengan filter ini.</td></tr>`;
    } else {
      const activeFile = state.activeTab === 'only2' ? state.files[2] : state.files[1];
      const colorMap = state.rowColors[state.activeTab];
      tbody.innerHTML = pageRows.map((r, rowIdx) => {
        const bgHex = colorMap ? (colorMap.get(r) || '') : '';
        const textHex = bgHex ? Core.getContrastTextColor(bgHex) : '';
        const isDarkBg = textHex === '#FFFFFF';
        const trAttr = bgHex
          ? `class="hover:brightness-95 transition" style="background-color:${bgHex};color:${textHex};"`
          : 'class="hover:bg-slate-50"';
        const swatchBorder = bgHex
          ? (isDarkBg ? 'border-white/60' : 'border-slate-400/70')
          : 'border-dashed border-slate-300 bg-white hover:border-blue-400';
        const swatchStyle = bgHex ? `style="background-color:${bgHex};"` : '';
        const swatchInner = bgHex
          ? ''
          : '<span class="block w-1.5 h-1.5 rounded-full bg-slate-300 mx-auto pointer-events-none"></span>';
        const colorCell = `<td class="px-2 py-2 text-center whitespace-nowrap">
          <button type="button" data-row-color-idx="${rowIdx}" title="${bgHex ? `Warna: ${bgHex} · Klik untuk ubah` : 'Klik untuk beri warna baris'}" class="w-5 h-5 rounded-full border ${swatchBorder} inline-flex items-center justify-center cursor-pointer transition" ${swatchStyle}>${swatchInner}</button>
        </td>`;

        const textStyle = bgHex ? `style="color:${textHex};"` : '';
        const cells = headers.map(h => {
          const val = r[h] ?? '';
          if (h === '_Status') {
            const badgeClass = val === 'Ada'
              ? 'bg-emerald-100 text-emerald-800'
              : val === 'Tidak Ada'
                ? 'bg-amber-100 text-amber-800'
                : 'bg-indigo-100 text-indigo-800';
            return `<td class="px-3 py-2 whitespace-nowrap"><span class="inline-block rounded-full px-2 py-0.5 text-xs font-semibold ${badgeClass}">${escapeHtml(val)}</span></td>`;
          }
          if (h === '_StatusNilai') {
            const badgeClass = val === 'Sama' ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800';
            return `<td class="px-3 py-2 whitespace-nowrap"><span class="inline-block rounded-full px-2 py-0.5 text-xs font-semibold ${badgeClass}">${escapeHtml(val)}</span></td>`;
          }
          if (h === '_Duplikat') {
            const isDup = val && val !== '-';
            return `<td class="px-3 py-2 whitespace-nowrap">${isDup
              ? `<span class="inline-block rounded-full bg-amber-100 text-amber-800 px-2 py-0.5 text-xs font-semibold">${escapeHtml(val)}</span>`
              : `<span class="${isDarkBg ? 'opacity-70' : 'text-slate-400'}">-</span>`}</td>`;
          }
          if (h === '_SelisihNilai') {
            const isNonZero = typeof val === 'number' && val !== 0;
            const cls = isNonZero && !isDarkBg ? 'font-semibold text-rose-700' : (isNonZero ? 'font-semibold' : (bgHex ? '' : 'text-slate-600'));
            const st = isNonZero && !isDarkBg ? '' : textStyle;
            return `<td class="px-3 py-2 whitespace-nowrap ${cls}" ${st}>${escapeHtml(val)}</td>`;
          }
          const isKey = h === activeFile.keyCol || (activeFile.keyCol2 && h === activeFile.keyCol2);
          const cls = bgHex ? (isKey ? 'font-medium' : '') : (isKey ? 'font-medium text-slate-900' : 'text-slate-600');
          return `<td class="px-3 py-2 whitespace-nowrap ${cls}" ${textStyle}>${escapeHtml(val)}</td>`;
        }).join('');
        return `<tr ${trAttr}>${colorCell}${cells}</tr>`;
      }).join('');
    }

    const end = Math.min(start + PAGE_SIZE, rows.length);
    el('pageInfo').textContent = rows.length === 0
      ? 'Menampilkan 0 baris'
      : `Menampilkan ${start + 1}–${end} dari ${rows.length} baris`;
    el('pageNum').textContent = `${state.page} / ${totalPages}`;
    el('btnPrevPage').disabled = state.page <= 1;
    el('btnNextPage').disabled = state.page >= totalPages;

    if (state.activeColorRow && !renderedPageRows.includes(state.activeColorRow)) {
      closeRowColorPopover();
    }
  }

  function rowsToExportFormat(rows, headers, tab = state.activeTab) {
    return rows.map(r => {
      const obj = {};
      for (const h of headers) {
        obj[headerDisplay(h, tab)] = r[h] ?? '';
      }
      return obj;
    });
  }

  function appendSheetWithWidths(wb, sheetName, rows, headers, tab = state.activeTab) {
    const labelFn = (h) => headerDisplay(h, tab);
    const formatted = rowsToExportFormat(rows, headers, tab);
    const ws = XLSX.utils.json_to_sheet(formatted);
    if (headers.length > 0) {
      ws['!cols'] = Core.computeColumnWidths(rows, headers, labelFn);
    }

    const colorMap = state.rowColors[tab];
    if (colorMap && headers.length > 0 && rows.length > 0 && typeof XLSX.utils.encode_cell === 'function') {
      for (let r = 0; r < rows.length; r++) {
        const bgHex = colorMap.get(rows[r]);
        if (!bgHex) continue;
        const fgRgb = Core.toExcelRgb(bgHex);
        const fontRgb = Core.toExcelRgb(Core.getContrastTextColor(bgHex));
        for (let c = 0; c < headers.length; c++) {
          const addr = XLSX.utils.encode_cell({ r: r + 1, c });
          if (!ws[addr]) ws[addr] = { t: 's', v: '' };
          ws[addr].s = {
            ...(ws[addr].s || {}),
            fill: { patternType: 'solid', fgColor: { rgb: fgRgb } },
            font: { color: { rgb: fontRgb } }
          };
        }
      }
    }

    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  }

  function exportXlsx() {
    if (!state.compared) return;
    if (typeof XLSX === 'undefined') {
      showToast('Library Excel tidak tersedia.', 'error');
      return;
    }

    const wb = XLSX.utils.book_new();
    const { matched, only1, only2, headersMatched, headersOnly1, headersOnly2, summary } = state.results;
    const colsMatched = getVisibleHeadersForTab('matched');
    const colsOnly1 = getVisibleHeadersForTab('only1');
    const colsOnly2 = getVisibleHeadersForTab('only2');

    const emptyTabs = [];
    if (colsMatched.length === 0) emptyTabs.push(TAB_LABELS.matched);
    if (colsOnly1.length === 0) emptyTabs.push(TAB_LABELS.only1);
    if (colsOnly2.length === 0) emptyTabs.push(TAB_LABELS.only2);

    if (emptyTabs.length > 0) {
      showToast(`Minimal 1 kolom harus dipilih pada tab: ${emptyTabs.join(', ')}.`, 'warn');
      return;
    }

    const f1 = state.files[1];
    const f2 = state.files[2];

    const summaryRows = [
      { Keterangan: 'Waktu Ekspor', Nilai: new Date().toLocaleString('id-ID') },
      { Keterangan: 'File 1 (Data Utama)', Nilai: `${f1.name} (Sheet: ${f1.sheetName})` },
      { Keterangan: 'Kolom Kunci File 1', Nilai: [f1.keyCol, f1.keyCol2].filter(Boolean).join(' + ') },
      { Keterangan: 'File 2 (Data Acuan)', Nilai: `${f2.name} (Sheet: ${f2.sheetName})` },
      { Keterangan: 'Kolom Kunci File 2', Nilai: [f2.keyCol, f2.keyCol2].filter(Boolean).join(' + ') },
      { Keterangan: 'Mode Pencocokan', Nilai: summary.mode === 'exact' ? 'Persis' : 'Mengandung kata (Parsial)' },
      { Keterangan: 'Total Baris File 1', Nilai: summary.total1 },
      { Keterangan: 'Total Baris File 2', Nilai: summary.total2 },
      { Keterangan: 'Persamaan (Ada di Keduanya)', Nilai: summary.matchedCount },
      { Keterangan: 'Hanya di File 1', Nilai: summary.only1Count },
      { Keterangan: 'Hanya di File 2', Nilai: summary.only2Count },
      { Keterangan: 'Kunci Duplikat File 1', Nilai: summary.dupKeys1 },
      { Keterangan: 'Kunci Duplikat File 2', Nilai: summary.dupKeys2 },
      { Keterangan: 'Kolom Diekspor (Persamaan)', Nilai: `${colsMatched.length} dari ${headersMatched.length} kolom` },
      { Keterangan: 'Kolom Diekspor (Hanya File 1)', Nilai: `${colsOnly1.length} dari ${headersOnly1.length} kolom` },
      { Keterangan: 'Kolom Diekspor (Hanya File 2)', Nilai: `${colsOnly2.length} dari ${headersOnly2.length} kolom` }
    ];
    if (summary.compareValues) {
      summaryRows.push(
        { Keterangan: 'Pembanding Nilai', Nilai: `${summary.valueCol1} vs ${summary.valueCol2}` },
        { Keterangan: 'Jumlah Baris Nilai Berbeda', Nilai: summary.valueDiffCount }
      );
    }

    [
      { tab: 'matched', label: TAB_LABELS.matched },
      { tab: 'only1', label: TAB_LABELS.only1 },
      { tab: 'only2', label: TAB_LABELS.only2 }
    ].forEach(({ tab, label }) => {
      const entries = Object.entries(state.columnAliases[tab] || {});
      if (entries.length > 0) {
        const detail = entries.map(([orig, alias]) => `${getDefaultHeaderLabel(orig)} → ${alias}`).join('; ');
        summaryRows.push({ Keterangan: `Nama Kolom Kustom (${label})`, Nilai: detail });
      }
      const colorCount = state.rowColorCounts[tab] || 0;
      if (colorCount > 0) {
        summaryRows.push({ Keterangan: `Baris Berwarna (${label})`, Nilai: `${colorCount} baris` });
      }
    });

    const summaryHeaders = ['Keterangan', 'Nilai'];
    const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
    wsSummary['!cols'] = Core.computeColumnWidths(summaryRows, summaryHeaders);
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Ringkasan');

    appendSheetWithWidths(wb, 'Persamaan', matched, colsMatched, 'matched');
    appendSheetWithWidths(wb, 'Hanya di File 1', only1, colsOnly1, 'only1');
    appendSheetWithWidths(wb, 'Hanya di File 2', only2, colsOnly2, 'only2');

    XLSX.writeFile(wb, 'hasil_pencocokan_excel.xlsx');
    showToast('File hasil_pencocokan_excel.xlsx berhasil diunduh.', 'success');
  }

  function exportCsv() {
    if (!state.compared) return;
    const { headers, rows } = getActiveDataset();
    if (headers.length === 0) {
      showToast(`Minimal 1 kolom harus dipilih pada tab ${TAB_LABELS[state.activeTab]} sebelum ekspor CSV.`, 'warn');
      return;
    }
    const escCsv = (v) => {
      const s = String(v ?? '');
      if (/[",\n\r]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
      return s;
    };
    const lines = [
      headers.map(h => escCsv(headerDisplay(h))).join(','),
      ...rows.map(r => headers.map(h => escCsv(r[h] ?? '')).join(','))
    ];
    const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `hasil_${state.activeTab}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast(`File hasil_${state.activeTab}.csv berhasil diunduh.`, 'success');
  }

  function swapFiles() {
    const temp = state.files[1];
    state.files[1] = state.files[2];
    state.files[2] = temp;

    resetVisibleColumns();
    syncSlotUI(1);
    syncSlotUI(2);

    if (state.files[1].workbook && state.files[2].workbook && state.compared) {
      compareFiles();
    } else {
      state.compared = false;
      el('resultsSection').classList.add('hidden');
      el('emptyState').classList.remove('hidden');
    }
    showToast('Posisi File 1 dan File 2 ditukar.', 'info');
  }

  function loadSampleData() {
    if (typeof XLSX === 'undefined') {
      showToast('Library Excel belum siap.', 'error');
      return;
    }

    const data1 = [
      ['REKAP DATA PELANGGAN & TRANSAKSI (CONTOH)'],
      ['No', 'ID Pelanggan', 'Nama', 'Email', 'Kota', 'Nominal'],
      [1, 'CUST-001', 'Andi Wijaya', 'andi.wijaya@mail.com', 'Jakarta', 1500000],
      [2, 'CUST-002', 'Budi Santoso', 'budi.s@mail.com', 'Bandung', 850000],
      [3, 'CUST-003', 'Citra Lestari', 'citra@mail.com', 'Surabaya', 2100000],
      [4, 'CUST-004', 'Dewi Anggraini', 'dewi@mail.com', 'Medan', 450000],
      [5, 'CUST-005', 'Eko Prasetyo', 'eko@mail.com', 'Yogyakarta', 1200000]
    ];
    const data2 = [
      ['No', 'Kode Referensi', 'ID Pelanggan', 'Nama Lengkap', 'Email', 'Nominal'],
      [1, 'REF-901', 'CUST-001', 'Andi Wijaya', '  ANDI.WIJAYA@MAIL.COM ', 1500000],
      [2, 'REF-902', 'CUST-002', 'Budi Santoso', 'budi.s@mail.com', 900000],
      [3, 'REF-903', 'CUST-003', 'Citra Lestari', 'citra@mail.com', 2100000],
      [4, 'REF-904', 'CUST-006', 'Fajar Nugroho', 'fajar@mail.com', 675000]
    ];

    const wb1 = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb1, XLSX.utils.aoa_to_sheet(data1), 'Data Utama');
    handleWorkbook(1, wb1, 'Contoh-Data-Utama.xlsx');

    const wb2 = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb2, XLSX.utils.aoa_to_sheet(data2), 'Data Acuan');
    handleWorkbook(2, wb2, 'Contoh-Data-Acuan.xlsx');

    // Pre-select Nominal comparison on sample to demonstrate value diff
    state.files[1].valCol = 'Nominal';
    state.files[2].valCol = 'Nominal';
    el('valCol1').value = 'Nominal';
    el('valCol2').value = 'Nominal';

    compareFiles();
  }

  function resetAll() {
    [1, 2].forEach(slot => {
      state.files[slot] = createEmptyFileState();
      syncSlotUI(slot);
    });
    state.compared = false;
    state.searchQuery = '';
    state.onlyValueDiff = false;
    state.page = 1;
    resetVisibleColumns();
    el('searchInput').value = '';
    el('onlyValueDiff').checked = false;
    el('resultsSection').classList.add('hidden');
    el('emptyState').classList.remove('hidden');
    syncActionButtons();
  }

  // Bind Drop Zones & Inputs per slot
  [1, 2].forEach(slot => {
    const dz = el(`dropZone${slot}`);
    const inp = el(`fileInput${slot}`);

    inp.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) readFile(slot, e.target.files[0]);
    });

    ['dragenter', 'dragover'].forEach(ev => {
      dz.addEventListener(ev, (e) => {
        e.preventDefault();
        dz.classList.add('drop-active');
      });
    });

    ['dragleave', 'drop'].forEach(ev => {
      dz.addEventListener(ev, (e) => {
        e.preventDefault();
        dz.classList.remove('drop-active');
      });
    });

    dz.addEventListener('drop', (e) => {
      const files = e.dataTransfer?.files;
      if (files && files[0]) readFile(slot, files[0]);
    });

    el(`sheet${slot}`).addEventListener('change', (e) => {
      state.files[slot].sheetName = e.target.value;
      const ws = state.files[slot].workbook.Sheets[e.target.value];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      state.files[slot].headerRow = Core.detectHeaderRow(aoa);
      parseSheet(slot);
    });

    el(`headerRow${slot}`).addEventListener('change', (e) => {
      const v = Math.max(1, parseInt(e.target.value, 10) || 1);
      e.target.value = v;
      state.files[slot].headerRow = v;
      parseSheet(slot);
    });

    el(`keyCol${slot}`).addEventListener('change', (e) => {
      state.files[slot].keyCol = e.target.value;
      if (state.files[slot].keyCol2 === e.target.value) {
        state.files[slot].keyCol2 = '';
        el(`keyCol2_${slot}`).value = '';
      }
      renderPreview(slot);
      syncActionButtons();
    });

    el(`keyCol2_${slot}`).addEventListener('change', (e) => {
      if (e.target.value && e.target.value === state.files[slot].keyCol) {
        showToast('Kolom Kunci 2 harus berbeda dari Kolom Kunci 1.', 'warn');
        e.target.value = '';
        state.files[slot].keyCol2 = '';
      } else {
        state.files[slot].keyCol2 = e.target.value;
      }
      renderPreview(slot);
    });

    el(`valCol${slot}`).addEventListener('change', (e) => {
      state.files[slot].valCol = e.target.value;
    });

    el(`btnPreview${slot}`).addEventListener('click', () => {
      state.files[slot].showPreview = !state.files[slot].showPreview;
      renderPreview(slot);
    });
  });

  el('btnCompare').addEventListener('click', compareFiles);
  el('btnSwapFiles').addEventListener('click', swapFiles);
  el('btnLoadSample').addEventListener('click', loadSampleData);
  el('btnReset').addEventListener('click', resetAll);
  el('btnExportXlsx').addEventListener('click', exportXlsx);
  el('btnExportCsv').addEventListener('click', exportCsv);

  // Row color controls
  el('btnResetRowColors').addEventListener('click', () => {
    resetRowColors(state.activeTab);
    renderTable({ skipColPickerList: true });
    showToast(`Semua warna baris pada tab ${TAB_LABELS[state.activeTab]} dihapus.`, 'info');
  });

  el('resultTbody').addEventListener('click', (e) => {
    const btn = e.target && e.target.closest ? e.target.closest('button[data-row-color-idx]') : null;
    if (!btn) return;
    e.stopPropagation();
    const idx = parseInt(btn.dataset.rowColorIdx, 10);
    const rowObj = Number.isInteger(idx) ? renderedPageRows[idx] : null;
    if (!rowObj) return;
    if (state.activeColorRow === rowObj) {
      closeRowColorPopover();
    } else {
      openRowColorPopover(rowObj, btn);
    }
  });

  el('rowColorPopover').addEventListener('click', (e) => {
    e.stopPropagation();
  });

  el('rowColorSwatches').addEventListener('click', (e) => {
    const btn = e.target && e.target.closest ? e.target.closest('button[data-color]') : null;
    if (!btn || !state.activeColorRow) return;
    setRowColor(state.activeTab, state.activeColorRow, btn.dataset.color);
    closeRowColorPopover();
    renderTable({ skipColPickerList: true });
  });

  el('customRowColorInput').addEventListener('input', (e) => {
    if (!state.activeColorRow) return;
    setRowColor(state.activeTab, state.activeColorRow, e.target.value);
    renderTable({ skipColPickerList: true });
  });

  el('btnClearSingleRowColor').addEventListener('click', () => {
    if (!state.activeColorRow) return;
    setRowColor(state.activeTab, state.activeColorRow, '');
    closeRowColorPopover();
    renderTable({ skipColPickerList: true });
  });

  el('resultTableScroll').addEventListener('scroll', () => {
    if (state.activeColorRow) closeRowColorPopover();
  });

  // Column Picker events
  el('btnColumnPicker').addEventListener('click', (e) => {
    e.stopPropagation();
    setColPickerOpen(!state.colPickerOpen);
  });

  el('colPickerMenu').addEventListener('click', (e) => {
    e.stopPropagation();
  });

  el('colSearchInput').addEventListener('input', (e) => {
    state.colSearchQuery = e.target.value;
    renderColumnPickerList();
  });

  el('btnColSelectAll').addEventListener('click', () => {
    state.visibleColumns[state.activeTab] = null;
    renderColumnPickerList();
    renderTable({ skipColPickerList: true });
  });

  el('btnColClearAll').addEventListener('click', () => {
    state.visibleColumns[state.activeTab] = new Set();
    state.editingHeader = null;
    renderColumnPickerList();
    renderTable({ skipColPickerList: true });
  });

  el('btnColResetNames').addEventListener('click', () => {
    state.columnAliases[state.activeTab] = {};
    state.editingHeader = null;
    renderColumnPickerList();
    renderTable({ skipColPickerList: true });
    showToast(`Nama kolom pada tab ${TAB_LABELS[state.activeTab]} dikembalikan ke asli.`, 'info');
  });

  el('resultThead').addEventListener('mousedown', (e) => {
    if (!state.editingHeader) return;
    const th = e.target && e.target.closest ? e.target.closest('th[data-rename-col]') : null;
    pendingRenameCol = th ? th.dataset.renameCol : null;
  });

  el('resultThead').addEventListener('click', (e) => {
    const th = e.target && e.target.closest ? e.target.closest('th[data-rename-col]') : null;
    if (!th) return;
    const colKey = th.dataset.renameCol;
    if (state.editingHeader === colKey) return;
    state.editingHeader = colKey;
    pendingRenameCol = null;
    renderTable();
  });

  el('btnColSelectKeys').addEventListener('click', () => {
    const tab = state.activeTab;
    const allHeaders = getAllHeadersForTab(tab);
    const f1 = state.files[1];
    const f2 = state.files[2];
    const summary = state.results.summary;
    const targetCols = new Set(['_Status']);

    if (tab === 'only2') {
      if (f2.keyCol) targetCols.add(f2.keyCol);
      if (f2.keyCol2) targetCols.add(f2.keyCol2);
    } else {
      if (f1.keyCol) targetCols.add(f1.keyCol);
      if (f1.keyCol2) targetCols.add(f1.keyCol2);
      if (tab === 'matched' && summary && summary.compareValues) {
        targetCols.add('_StatusNilai');
        targetCols.add('_SelisihNilai');
        if (f1.valCol) targetCols.add(f1.valCol);
      }
    }

    const valid = allHeaders.filter(h => targetCols.has(h));
    state.visibleColumns[tab] = valid.length === allHeaders.length ? null : new Set(valid);
    renderColumnPickerList();
    renderTable({ skipColPickerList: true });
  });

  el('colPickerList').addEventListener('change', (e) => {
    const target = e.target;
    if (!target || target.tagName !== 'INPUT' || !target.dataset.col) return;

    const tab = state.activeTab;
    const allHeaders = getAllHeadersForTab(tab);
    const colName = target.dataset.col;
    const nextSet = state.visibleColumns[tab] === null
      ? new Set(allHeaders)
      : new Set(state.visibleColumns[tab]);

    if (target.checked) {
      nextSet.add(colName);
    } else {
      nextSet.delete(colName);
    }

    state.visibleColumns[tab] = nextSet.size === allHeaders.length ? null : nextSet;
    if (state.editingHeader && !nextSet.has(state.editingHeader)) {
      state.editingHeader = null;
    }
    renderTable({ skipColPickerList: true });
  });

  document.addEventListener('click', (e) => {
    if (state.colPickerOpen) {
      const wrap = el('colPickerWrap');
      if (wrap && !wrap.contains(e.target)) {
        setColPickerOpen(false);
      }
    }
    if (state.activeColorRow) {
      const pop = el('rowColorPopover');
      if (pop && !pop.contains(e.target)) {
        closeRowColorPopover();
      }
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (state.activeColorRow) closeRowColorPopover();
      if (state.colPickerOpen) setColPickerOpen(false);
    }
  });

  el('onlyValueDiff').addEventListener('change', (e) => {
    state.onlyValueDiff = e.target.checked;
    state.page = 1;
    renderTable();
  });

  el('searchInput').addEventListener('input', (e) => {
    state.searchQuery = e.target.value;
    state.page = 1;
    renderTable();
  });

  el('btnPrevPage').addEventListener('click', () => {
    if (state.page > 1) {
      state.page -= 1;
      renderTable();
    }
  });

  el('btnNextPage').addEventListener('click', () => {
    const { rows } = getActiveDataset();
    const totalPages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
    if (state.page < totalPages) {
      state.page += 1;
      renderTable();
    }
  });

  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      state.activeTab = btn.dataset.tab;
      state.page = 1;
      state.editingHeader = null;
      pendingRenameCol = null;
      state.colSearchQuery = '';
      const colSearch = el('colSearchInput');
      if (colSearch) colSearch.value = '';
      closeRowColorPopover();
      setColPickerOpen(false);
      renderTable();
    });
  });
})();
