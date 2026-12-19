(() => {
  'use strict';

  const PAGE_SIZE = 100;

  const state = {
    files: {
      1: { name: '', workbook: null, sheetName: '', headerRow: 1, headers: [], rows: [], keyCol: '' },
      2: { name: '', workbook: null, sheetName: '', headerRow: 1, headers: [], rows: [], keyCol: '' }
    },
    results: {
      matched: [],
      only1: [],
      only2: [],
      headers1: [],
      headers2: []
    },
    activeTab: 'matched',
    searchQuery: '',
    page: 1,
    compared: false
  };

  const el = (id) => document.getElementById(id);

  let toastTimer = null;

  /**
   * Display a temporary toast notification in the bottom-right corner.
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

  function normalizeValue(val) {
    if (val === null || val === undefined) return '';
    let s = String(val);
    if (el('trimSpaces').checked) {
      s = s.trim().replace(/\s+/g, ' ');
    }
    if (el('ignoreCase').checked) {
      s = s.toLowerCase();
    }
    return s;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /**
   * Heuristic: prefer a row in the first 10 rows with the most non-empty cells
   * and common inventory/item header keywords.
   */
  function detectHeaderRow(aoa) {
    const keywords = ['nama barang', 'id fina', 'kode barang', 'sku', 'kategori', 'satuan', 'gudang', 'stok', 'nama'];
    let bestRow = 1;
    let bestScore = -1;
    const limit = Math.min(aoa.length, 10);
    for (let i = 0; i < limit; i++) {
      const row = aoa[i] || [];
      const nonEmpty = row.filter(c => c !== null && c !== undefined && String(c).trim() !== '');
      if (nonEmpty.length === 0) continue;
      let score = nonEmpty.length;
      const lowerCells = nonEmpty.map(c => String(c).toLowerCase());
      for (const kw of keywords) {
        if (lowerCells.some(c => c.includes(kw))) score += 5;
      }
      if (score > bestScore) {
        bestScore = score;
        bestRow = i + 1;
      }
    }
    return bestRow;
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

    const keySelect = el(`keyCol${slot}`);
    const prevKey = f.keyCol;
    keySelect.innerHTML = headers.map(h => `<option value="${escapeHtml(h)}">${escapeHtml(h)}</option>`).join('');

    if (prevKey && headers.includes(prevKey)) {
      keySelect.value = prevKey;
      f.keyCol = prevKey;
    } else {
      const preferred = headers.find(h => h.toLowerCase().includes('nama barang'))
        || headers.find(h => h.toLowerCase().includes('id fina'))
        || headers.find(h => h.toLowerCase().includes('kode barang'))
        || headers.find(h => h.toLowerCase().includes('nama'))
        || headers[0] || '';
      keySelect.value = preferred;
      f.keyCol = preferred;
    }

    el(`file${slot}Badge`).textContent = `${rows.length} baris`;
    el(`file${slot}Badge`).className = 'text-xs font-medium text-emerald-700';
    updateCompareButton();
  }

  function handleWorkbook(slot, workbook, fileName) {
    const f = state.files[slot];
    f.name = fileName;
    f.workbook = workbook;
    f.sheetName = workbook.SheetNames[0] || '';

    const sheetSel = el(`sheet${slot}`);
    sheetSel.innerHTML = workbook.SheetNames.map(s => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join('');
    sheetSel.value = f.sheetName;

    const ws = workbook.Sheets[f.sheetName];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    f.headerRow = detectHeaderRow(aoa);
    el(`headerRow${slot}`).value = f.headerRow;

    el(`dropLabel${slot}`).textContent = fileName;
    el(`config${slot}`).classList.remove('hidden');
    el('btnReset').classList.remove('hidden');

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

  function updateCompareButton() {
    const ready = Boolean(
      state.files[1].workbook && state.files[1].keyCol &&
      state.files[2].workbook && state.files[2].keyCol
    );
    el('btnCompare').disabled = !ready;
  }

  function compareFiles() {
    const f1 = state.files[1];
    const f2 = state.files[2];
    const mode = el('matchMode').value;

    const keys2List = [];
    const keys2Map = new Map();
    for (const row of f2.rows) {
      const raw = row[f2.keyCol];
      const norm = normalizeValue(raw);
      if (!norm) continue;
      if (!keys2Map.has(norm)) {
        keys2Map.set(norm, raw);
        keys2List.push({ norm, raw, row });
      }
    }

    const matched = [];
    const only1 = [];
    const matchedKeys2 = new Set();

    for (const row of f1.rows) {
      const raw1 = row[f1.keyCol];
      const norm1 = normalizeValue(raw1);
      let found = false;
      let matchedWith = '';

      if (norm1) {
        if (mode === 'exact') {
          if (keys2Map.has(norm1)) {
            found = true;
            matchedWith = keys2Map.get(norm1);
            matchedKeys2.add(norm1);
          }
        } else {
          for (const item of keys2List) {
            if (norm1.includes(item.norm) || item.norm.includes(norm1)) {
              found = true;
              matchedWith = item.raw;
              matchedKeys2.add(item.norm);
              break;
            }
          }
        }
      }

      if (found) {
        matched.push({ ...row, _Status: 'Ada', _CocokDengan: matchedWith });
      } else {
        only1.push({ ...row, _Status: 'Tidak Ada' });
      }
    }

    const only2 = [];
    for (const row of f2.rows) {
      const raw2 = row[f2.keyCol];
      const norm2 = normalizeValue(raw2);
      if (!norm2 || !matchedKeys2.has(norm2)) {
        only2.push({ ...row, _Status: 'Hanya File 2' });
      }
    }

    state.results = {
      matched,
      only1,
      only2,
      headers1: ['_Status', ...f1.headers],
      headers2: ['_Status', ...f2.headers]
    };
    state.compared = true;
    state.page = 1;

    el('kpiTotal1').textContent = f1.rows.length;
    el('kpiMatched').textContent = matched.length;
    el('kpiOnly1').textContent = only1.length;
    el('kpiOnly2').textContent = only2.length;

    el('tabCountMatched').textContent = matched.length;
    el('tabCountOnly1').textContent = only1.length;
    el('tabCountOnly2').textContent = only2.length;

    el('partialNote').classList.toggle('hidden', mode !== 'contains');
    el('emptyState').classList.add('hidden');
    el('resultsSection').classList.remove('hidden');

    renderTable();
    showToast(`Selesai! Ditemukan ${matched.length} data yang sama.`, 'success');
  }

  function getActiveDataset() {
    const tab = state.activeTab;
    const rows = state.results[tab] || [];
    let headers = tab === 'only2' ? state.results.headers2 : state.results.headers1;
    if (tab === 'matched' && el('matchMode').value === 'contains') {
      headers = ['_Status', '_CocokDengan', ...state.files[1].headers];
    }
    const q = state.searchQuery.trim().toLowerCase();
    if (!q) return { headers, rows };
    const filtered = rows.filter(r =>
      headers.some(h => String(r[h] ?? '').toLowerCase().includes(q))
    );
    return { headers, rows: filtered };
  }

  function headerDisplay(h) {
    if (h === '_Status') return 'Status';
    if (h === '_CocokDengan') return 'Cocok Dengan (File 2)';
    return h;
  }

  function renderTable() {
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

    const { headers, rows } = getActiveDataset();
    const thead = el('resultThead');
    const tbody = el('resultTbody');

    if (headers.length === 0) {
      thead.innerHTML = '';
      tbody.innerHTML = '<tr><td class="p-6 text-center text-slate-400">Tidak ada kolom untuk ditampilkan.</td></tr>';
      return;
    }

    thead.innerHTML = `<tr>${headers.map(h => `<th class="px-3 py-2.5 font-semibold whitespace-nowrap border-b border-slate-200">${escapeHtml(headerDisplay(h))}</th>`).join('')}</tr>`;

    const totalPages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
    if (state.page > totalPages) state.page = totalPages;
    const start = (state.page - 1) * PAGE_SIZE;
    const pageRows = rows.slice(start, start + PAGE_SIZE);

    if (pageRows.length === 0) {
      tbody.innerHTML = `<tr><td colspan="${headers.length}" class="p-8 text-center text-slate-400">Tidak ada data yang cocok dengan filter ini.</td></tr>`;
    } else {
      tbody.innerHTML = pageRows.map(r => {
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
          const isKey = (state.activeTab === 'only2' ? h === state.files[2].keyCol : h === state.files[1].keyCol);
          return `<td class="px-3 py-2 whitespace-nowrap ${isKey ? 'font-medium text-slate-900' : 'text-slate-600'}">${escapeHtml(val)}</td>`;
        }).join('');
        return `<tr class="hover:bg-slate-50">${cells}</tr>`;
      }).join('');
    }

    const end = Math.min(start + PAGE_SIZE, rows.length);
    el('pageInfo').textContent = rows.length === 0
      ? 'Menampilkan 0 baris'
      : `Menampilkan ${start + 1}–${end} dari ${rows.length} baris`;
    el('pageNum').textContent = `${state.page} / ${totalPages}`;
    el('btnPrevPage').disabled = state.page <= 1;
    el('btnNextPage').disabled = state.page >= totalPages;
  }

  function rowsToExportFormat(rows, headers) {
    return rows.map(r => {
      const obj = {};
      for (const h of headers) {
        obj[headerDisplay(h)] = r[h] ?? '';
      }
      return obj;
    });
  }

  function exportXlsx() {
    if (!state.compared) return;
    if (typeof XLSX === 'undefined') {
      showToast('Library Excel tidak tersedia.', 'error');
      return;
    }
    const wb = XLSX.utils.book_new();
    const matchedHeaders = el('matchMode').value === 'contains'
      ? ['_Status', '_CocokDengan', ...state.files[1].headers]
      : state.results.headers1;

    const wsMatched = XLSX.utils.json_to_sheet(rowsToExportFormat(state.results.matched, matchedHeaders));
    const wsOnly1 = XLSX.utils.json_to_sheet(rowsToExportFormat(state.results.only1, state.results.headers1));
    const wsOnly2 = XLSX.utils.json_to_sheet(rowsToExportFormat(state.results.only2, state.results.headers2));

    XLSX.utils.book_append_sheet(wb, wsMatched, 'Persamaan');
    XLSX.utils.book_append_sheet(wb, wsOnly1, 'Hanya di File 1');
    XLSX.utils.book_append_sheet(wb, wsOnly2, 'Hanya di File 2');

    XLSX.writeFile(wb, 'hasil_pencocokan_excel.xlsx');
    showToast('File hasil_pencocokan_excel.xlsx berhasil diunduh.', 'success');
  }

  function exportCsv() {
    if (!state.compared) return;
    const { headers, rows } = getActiveDataset();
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

  function loadSampleData() {
    if (typeof XLSX === 'undefined') {
      showToast('Library Excel belum siap.', 'error');
      return;
    }
    const data1 = [
      ['AUDIT REKONSILIASI SELISIH STOK (CONTOH)'],
      ['No', 'ID FINA', 'Nama Barang', 'Kategori', 'Satuan', 'Stok Fisik'],
      [1, 'M4.01.01.01', 'Amplas Nikken Grid 400', 'BHP', 'PCS', 384],
      [2, 'M4.01.01.13', 'Amplas Nikken Kasar', 'BHP', 'PCS', 0],
      [3, 'MT5.01.01.215', 'Carbon brush Bor Tangan GSB 550', 'BHP', 'SET', 0],
      [4, 'M4.07.01.08', 'Jarum Jahit DB Size 160/23', 'BHP', 'PCS', 0],
      [5, 'M4.03.01.38', 'Cat Pylox Metalic Silver 1701', 'BHP', 'KLG', 0],
      [6, 'PK.02.02.01', 'Isolasi bening 2" NACHI Tape', 'Packing', 'PCS', 28]
    ];
    const data2 = [
      ['No', 'Kode Barang (SKU)', 'ID FINA', 'Nama Barang', 'Kategori', 'Selisih'],
      [1, 'SKU-101', 'M4.01.01.01', 'amplas nikken grid 400 ', 'BHP', -2],
      [2, 'SKU-102', 'MT5.01.01.215', 'Carbon brush Bor Tangan GSB 550', 'BHP', 1],
      [3, 'SKU-103', 'M4.03.01.38', 'Cat Pylox Metalic Silver 1701', 'BHP', -1],
      [4, 'SKU-104', 'M9.99.01.01', 'Sarung Tangan Safety Katun', 'APD', 5]
    ];

    const wb1 = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb1, XLSX.utils.aoa_to_sheet(data1), 'Sheet1');
    handleWorkbook(1, wb1, 'Contoh-Audit-File1.xlsx');

    const wb2 = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb2, XLSX.utils.aoa_to_sheet(data2), 'Sheet1');
    handleWorkbook(2, wb2, 'Contoh-Audit-File2.xlsx');

    compareFiles();
  }

  function resetAll() {
    [1, 2].forEach(slot => {
      state.files[slot] = { name: '', workbook: null, sheetName: '', headerRow: 1, headers: [], rows: [], keyCol: '' };
      el(`fileInput${slot}`).value = '';
      el(`dropLabel${slot}`).textContent = 'Klik atau tarik file Excel/CSV ke sini';
      el(`file${slot}Badge`).textContent = 'Belum ada file';
      el(`file${slot}Badge`).className = 'text-xs text-slate-400';
      el(`config${slot}`).classList.add('hidden');
    });
    state.compared = false;
    state.searchQuery = '';
    state.page = 1;
    el('searchInput').value = '';
    el('resultsSection').classList.add('hidden');
    el('emptyState').classList.remove('hidden');
    el('btnReset').classList.add('hidden');
    updateCompareButton();
  }

  // Bind Drop Zones & Inputs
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
      state.files[slot].headerRow = detectHeaderRow(aoa);
      el(`headerRow${slot}`).value = state.files[slot].headerRow;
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
      updateCompareButton();
    });
  });

  el('btnCompare').addEventListener('click', compareFiles);
  el('btnLoadSample').addEventListener('click', loadSampleData);
  el('btnReset').addEventListener('click', resetAll);
  el('btnExportXlsx').addEventListener('click', exportXlsx);
  el('btnExportCsv').addEventListener('click', exportCsv);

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
      renderTable();
    });
  });
})();
