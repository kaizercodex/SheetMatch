(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.SheetMatchCore = factory();
  }
}(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const HEADER_KEYWORDS = [
    'id', 'kode', 'code', 'nama', 'name', 'email', 'e-mail',
    'nomor', 'number', 'tanggal', 'date', 'kategori', 'category',
    'status', 'jumlah', 'qty', 'total', 'nilai', 'nominal',
    'harga', 'price', 'sku', 'referensi', 'ref', 'telepon',
    'phone', 'alamat', 'address', 'kota', 'city', 'keterangan', 'note'
  ];

  const KEY_PRIORITY_PATTERNS = [
    /^id$/i, /\bid\b/i, /e-?mail/i, /\bkode\b/i, /\bcode\b/i,
    /\bsku\b/i, /\bnik\b/i, /\bnip\b/i, /\bref(erensi)?\b/i,
    /\bnomor\b/i, /^nama$/i, /\bnama\b/i, /\bname\b/i, /\bkey\b/i
  ];

  /**
   * Normalize a cell value according to matching options.
   */
  function normalizeValue(val, opts = {}) {
    if (val === null || val === undefined) return '';
    let s = String(val);

    if (opts.trimSpaces !== false) {
      s = s.trim().replace(/\s+/g, ' ');
    }
    if (opts.ignoreCase !== false) {
      s = s.toLowerCase();
    }
    if (opts.ignorePunctuation) {
      s = s.replace(/[^\p{L}\p{N}\s]/gu, '');
      if (opts.trimSpaces !== false) {
        s = s.trim().replace(/\s+/g, ' ');
      }
    }
    if (opts.ignoreLeadingZeros) {
      const trimmed = s.trim();
      if (/^0+\d+$/.test(trimmed)) {
        s = trimmed.replace(/^0+(?=\d)/, '');
      }
    }
    return s;
  }

  /**
   * Build normalized key parts and joined key string for 1 or more key columns.
   */
  function buildKeyParts(row, keyCols, opts = {}) {
    const cols = (keyCols || []).filter(Boolean);
    const parts = cols.map(col => normalizeValue(row ? row[col] : '', opts));
    const hasAny = parts.some(p => p !== '');
    return {
      parts,
      hasAny,
      joined: hasAny ? parts.join('\u001F') : ''
    };
  }

  /**
   * Format raw key values from a row for human-readable display.
   */
  function formatRawKey(row, keyCols) {
    const cols = (keyCols || []).filter(Boolean);
    return cols
      .map(col => String((row && row[col]) ?? '').trim())
      .filter(Boolean)
      .join(' | ');
  }

  /**
   * Universal heuristic to detect the header row within the first 10 rows.
   */
  function detectHeaderRow(aoa) {
    if (!Array.isArray(aoa) || aoa.length === 0) return 1;
    let bestRow = 1;
    let bestScore = -Infinity;
    const limit = Math.min(aoa.length, 10);

    for (let i = 0; i < limit; i++) {
      const row = aoa[i] || [];
      const nonEmpty = row.filter(c => c !== null && c !== undefined && String(c).trim() !== '');
      if (nonEmpty.length === 0) continue;

      let score = nonEmpty.length * 2;
      if (nonEmpty.length === 1) {
        // Penalize single-cell title banners above multi-column tables
        score -= 4;
      }

      for (const cell of nonEmpty) {
        const text = String(cell).trim();
        const lower = text.toLowerCase();
        if (typeof cell !== 'number' && !/^[+-]?\d+([.,]\d+)?$/.test(text)) {
          score += 1;
        }
        if (HEADER_KEYWORDS.some(kw => lower === kw || lower.includes(kw))) {
          score += 3;
        }
      }

      if (score > bestScore) {
        bestScore = score;
        bestRow = i + 1;
      }
    }
    return bestRow;
  }

  /**
   * Pick a sensible universal default key column from headers.
   */
  function pickDefaultKeyColumn(headers) {
    if (!Array.isArray(headers) || headers.length === 0) return '';
    for (const pattern of KEY_PRIORITY_PATTERNS) {
      const found = headers.find(h => pattern.test(String(h).trim()));
      if (found) return found;
    }
    return headers[0];
  }

  /**
   * Parse an unambiguous numeric cell value; returns null if non-numeric.
   */
  function parseNumeric(val) {
    if (typeof val === 'number') {
      return Number.isFinite(val) ? val : null;
    }
    if (val === null || val === undefined) return null;
    const s = String(val).trim();
    if (!s || !/^[+-]?\d+(\.\d+)?$/.test(s)) return null;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }

  /**
   * Build unique prefixed header names for File 2 columns so they never collide with File 1.
   */
  function buildPrefixedHeaders(headers2, existingSet) {
    const used = new Set(existingSet || []);
    return (headers2 || []).map(h => {
      let candidate = `File 2: ${h}`;
      let idx = 2;
      while (used.has(candidate)) {
        candidate = `File 2 (${idx}): ${h}`;
        idx += 1;
      }
      used.add(candidate);
      return { source: h, target: candidate };
    });
  }

  /**
   * Compare two parsed datasets and return matched, only1, only2, headers, and summary.
   */
  function compareDatasets({
    rows1 = [],
    headers1 = [],
    keyCols1 = [],
    rows2 = [],
    headers2 = [],
    keyCols2 = [],
    options = {}
  }) {
    const opts = {
      mode: options.mode === 'contains' ? 'contains' : 'exact',
      ignoreCase: options.ignoreCase !== false,
      trimSpaces: options.trimSpaces !== false,
      ignorePunctuation: Boolean(options.ignorePunctuation),
      ignoreLeadingZeros: Boolean(options.ignoreLeadingZeros),
      includeFile2Cols: options.includeFile2Cols !== false,
      valueCol1: options.valueCol1 || '',
      valueCol2: options.valueCol2 || ''
    };

    const activeKeyCols1 = keyCols1.filter(Boolean);
    const activeKeyCols2 = keyCols2.filter(Boolean);
    const compareValues = Boolean(opts.valueCol1 && opts.valueCol2);

    // Count key frequencies in File 1
    const freq1 = new Map();
    const keys1Prepared = rows1.map(row => {
      const k = buildKeyParts(row, activeKeyCols1, opts);
      if (k.hasAny) {
        freq1.set(k.joined, (freq1.get(k.joined) || 0) + 1);
      }
      return k;
    });

    // Index File 2 by normalized key while preserving all occurrences
    const freq2 = new Map();
    const map2 = new Map();
    const list2 = [];

    rows2.forEach((row, idx) => {
      const k = buildKeyParts(row, activeKeyCols2, opts);
      const rawKey = formatRawKey(row, activeKeyCols2);
      const entry = { idx, parts: k.parts, hasAny: k.hasAny, joined: k.joined, rawKey, row };
      list2.push(entry);
      if (k.hasAny) {
        freq2.set(k.joined, (freq2.get(k.joined) || 0) + 1);
        if (!map2.has(k.joined)) {
          map2.set(k.joined, []);
        }
        map2.get(k.joined).push(entry);
      }
    });

    const dupKeys1 = Array.from(freq1.values()).filter(c => c > 1).length;
    const dupRows1 = Array.from(freq1.values()).reduce((sum, c) => sum + (c > 1 ? c : 0), 0);
    const dupKeys2 = Array.from(freq2.values()).filter(c => c > 1).length;
    const dupRows2 = Array.from(freq2.values()).reduce((sum, c) => sum + (c > 1 ? c : 0), 0);
    const hasAnyDuplicates = dupKeys1 > 0 || dupKeys2 > 0;

    const reservedHeaders = new Set([
      '_Status', '_CocokDengan', '_Duplikat', '_StatusNilai', '_SelisihNilai', ...headers1
    ]);
    const f2Mappings = opts.includeFile2Cols ? buildPrefixedHeaders(headers2, reservedHeaders) : [];

    const matched = [];
    const only1 = [];
    const matchedIdx2 = new Set();
    let valueDiffCount = 0;

    rows1.forEach((row, i) => {
      const k1 = keys1Prepared[i];
      let matchedEntries = null;

      if (k1.hasAny) {
        if (opts.mode === 'exact') {
          if (map2.has(k1.joined)) {
            matchedEntries = map2.get(k1.joined);
          }
        } else {
          for (const item of list2) {
            if (!item.hasAny || item.parts.length !== k1.parts.length) continue;
            const allMatch = k1.parts.every((p1, idx) => {
              const p2 = item.parts[idx];
              return p1 !== '' && p2 !== '' && (p1.includes(p2) || p2.includes(p1));
            });
            if (allMatch) {
              matchedEntries = map2.get(item.joined) || [item];
              break;
            }
          }
        }
      }

      const f1Count = k1.hasAny ? (freq1.get(k1.joined) || 0) : 0;

      if (matchedEntries && matchedEntries.length > 0) {
        matchedEntries.forEach(entry => matchedIdx2.add(entry.idx));
        const primary = matchedEntries[0];
        const f2Count = primary.hasAny ? (freq2.get(primary.joined) || matchedEntries.length) : matchedEntries.length;

        const out = {
          ...row,
          _Status: 'Ada',
          _CocokDengan: primary.rawKey
        };

        if (hasAnyDuplicates) {
          const notes = [];
          if (f1Count > 1) notes.push(`F1: ${f1Count}x`);
          if (f2Count > 1) notes.push(`F2: ${f2Count}x`);
          out._Duplikat = notes.length > 0 ? notes.join(', ') : '-';
        }

        if (compareValues) {
          const v1 = row[opts.valueCol1];
          const v2 = primary.row[opts.valueCol2];
          const n1 = parseNumeric(v1);
          const n2 = parseNumeric(v2);

          if (n1 !== null && n2 !== null) {
            const diff = Number((n1 - n2).toFixed(6));
            out._StatusNilai = diff === 0 ? 'Sama' : 'Berbeda';
            out._SelisihNilai = diff;
          } else {
            const nv1 = normalizeValue(v1, { ignoreCase: opts.ignoreCase, trimSpaces: opts.trimSpaces });
            const nv2 = normalizeValue(v2, { ignoreCase: opts.ignoreCase, trimSpaces: opts.trimSpaces });
            out._StatusNilai = nv1 === nv2 ? 'Sama' : 'Berbeda';
            out._SelisihNilai = '-';
          }
          if (out._StatusNilai === 'Berbeda') valueDiffCount += 1;
        }

        if (opts.includeFile2Cols) {
          for (const m of f2Mappings) {
            out[m.target] = primary.row[m.source] ?? '';
          }
        }

        matched.push(out);
      } else {
        const out = { ...row, _Status: 'Tidak Ada' };
        if (hasAnyDuplicates) {
          out._Duplikat = f1Count > 1 ? `F1: ${f1Count}x` : '-';
        }
        only1.push(out);
      }
    });

    const only2 = [];
    list2.forEach(entry => {
      if (!matchedIdx2.has(entry.idx)) {
        const f2Count = entry.hasAny ? (freq2.get(entry.joined) || 0) : 0;
        const out = { ...entry.row, _Status: 'Hanya File 2' };
        if (hasAnyDuplicates) {
          out._Duplikat = f2Count > 1 ? `F2: ${f2Count}x` : '-';
        }
        only2.push(out);
      }
    });

    const headersMatched = ['_Status'];
    if (opts.mode === 'contains') headersMatched.push('_CocokDengan');
    if (hasAnyDuplicates) headersMatched.push('_Duplikat');
    if (compareValues) headersMatched.push('_StatusNilai', '_SelisihNilai');
    headersMatched.push(...headers1);
    if (opts.includeFile2Cols) {
      headersMatched.push(...f2Mappings.map(m => m.target));
    }

    const headersOnly1 = ['_Status'];
    if (hasAnyDuplicates) headersOnly1.push('_Duplikat');
    headersOnly1.push(...headers1);

    const headersOnly2 = ['_Status'];
    if (hasAnyDuplicates) headersOnly2.push('_Duplikat');
    headersOnly2.push(...headers2);

    return {
      matched,
      only1,
      only2,
      headersMatched,
      headersOnly1,
      headersOnly2,
      summary: {
        total1: rows1.length,
        total2: rows2.length,
        matchedCount: matched.length,
        only1Count: only1.length,
        only2Count: only2.length,
        dupKeys1,
        dupRows1,
        dupKeys2,
        dupRows2,
        hasAnyDuplicates,
        valueDiffCount,
        mode: opts.mode,
        compareValues,
        includeFile2Cols: opts.includeFile2Cols,
        valueCol1: opts.valueCol1,
        valueCol2: opts.valueCol2
      }
    };
  }

  /**
   * Compute SheetJS column width specs from header labels and row contents.
   */
  function computeColumnWidths(rows, headers, headerDisplayFn) {
    const getLabel = typeof headerDisplayFn === 'function' ? headerDisplayFn : (h => h);
    const sampleLimit = Math.min(rows.length, 500);

    return headers.map(h => {
      let maxLen = String(getLabel(h) ?? '').length;
      for (let i = 0; i < sampleLimit; i++) {
        const len = String((rows[i] && rows[i][h]) ?? '').length;
        if (len > maxLen) maxLen = len;
      }
      return { wch: Math.min(48, Math.max(10, maxLen + 3)) };
    });
  }

  /**
   * Return visible headers in canonical order based on a Set/array selection.
   * Passing null or undefined means all headers are visible.
   */
  function resolveVisibleHeaders(allHeaders, selectedSet) {
    const list = Array.isArray(allHeaders) ? allHeaders : [];
    if (selectedSet === null || selectedSet === undefined) {
      return list.slice();
    }
    const allowed = selectedSet instanceof Set ? selectedSet : new Set(selectedSet);
    return list.filter(h => allowed.has(h));
  }

  /**
   * Reconcile a customized column selection against a fresh header list.
   * Returns null when no custom selection exists or no previous columns remain.
   */
  function reconcileSelectedColumns(allHeaders, prevSelectedSet) {
    if (prevSelectedSet === null || prevSelectedSet === undefined) {
      return null;
    }
    const list = Array.isArray(allHeaders) ? allHeaders : [];
    const allowed = prevSelectedSet instanceof Set ? prevSelectedSet : new Set(prevSelectedSet);
    const kept = list.filter(h => allowed.has(h));
    if (kept.length === 0) {
      return null;
    }
    return new Set(kept);
  }

  /**
   * Normalize a user-supplied column alias (trimmed string).
   */
  function normalizeColumnAlias(rawValue) {
    return String(rawValue ?? '').trim();
  }

  /**
   * Keep only aliases whose underlying headers still exist in the latest header list.
   */
  function reconcileColumnAliases(allHeaders, prevAliases) {
    if (!prevAliases || typeof prevAliases !== 'object') return {};
    const valid = new Set(Array.isArray(allHeaders) ? allHeaders : []);
    const next = {};
    Object.keys(prevAliases).forEach(key => {
      if (!valid.has(key)) return;
      const val = normalizeColumnAlias(prevAliases[key]);
      if (val) next[key] = val;
    });
    return next;
  }

  /**
   * Validate a proposed custom column display name for uniqueness within a tab.
   */
  function validateColumnAlias({ targetHeader, nextName, allHeaders = [], aliases = {}, defaultLabelFn }) {
    const getDefault = typeof defaultLabelFn === 'function' ? defaultLabelFn : (h => h);
    const cleaned = normalizeColumnAlias(nextName);
    const defaultLabel = String(getDefault(targetHeader) ?? '');

    if (!cleaned || cleaned === defaultLabel) {
      return { ok: true, value: defaultLabel, reset: true };
    }

    const lowered = cleaned.toLowerCase();
    for (const h of allHeaders) {
      if (h === targetHeader) continue;
      const currentLabel = String((aliases && aliases[h]) || getDefault(h) || '');
      if (currentLabel.trim().toLowerCase() === lowered) {
        return { ok: false, reason: 'duplicate', conflictHeader: h, conflictLabel: currentLabel };
      }
    }

    return { ok: true, value: cleaned, reset: false };
  }

  /**
   * Normalize a CSS hex color string to uppercase #RRGGBB, or '' if invalid.
   */
  function normalizeHexColor(value) {
    if (value === null || value === undefined) return '';
    const s = String(value).trim();
    const m = s.match(/^#?([0-9a-fA-F]{6})$/);
    if (!m) return '';
    return `#${m[1].toUpperCase()}`;
  }

  /**
   * Pick a readable foreground text color (#FFFFFF or #1E293B) for a background hex.
   */
  function getContrastTextColor(hexColor) {
    const hex = normalizeHexColor(hexColor);
    if (!hex) return '#1E293B';
    const r = parseInt(hex.slice(1, 3), 16);
    const g = parseInt(hex.slice(3, 5), 16);
    const b = parseInt(hex.slice(5, 7), 16);
    const luminance = (0.299 * r) + (0.587 * g) + (0.114 * b);
    return luminance < 150 ? '#FFFFFF' : '#1E293B';
  }

  /**
   * Convert #RRGGBB hex to RRGGBB string expected by xlsx-js-style.
   */
  function toExcelRgb(hexColor) {
    const hex = normalizeHexColor(hexColor);
    return hex ? hex.slice(1) : '';
  }

  return {
    normalizeValue,
    buildKeyParts,
    formatRawKey,
    detectHeaderRow,
    pickDefaultKeyColumn,
    parseNumeric,
    buildPrefixedHeaders,
    compareDatasets,
    computeColumnWidths,
    resolveVisibleHeaders,
    reconcileSelectedColumns,
    normalizeColumnAlias,
    reconcileColumnAliases,
    validateColumnAlias,
    normalizeHexColor,
    getContrastTextColor,
    toExcelRgb
  };
}));
