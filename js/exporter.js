'use strict';

/* global XLSX */
/*
 * Builds an Excel workbook that mirrors Tableau's native "Export > Crosstab to Excel":
 *  - Layout follows the view's shelves: discrete Rows fields are row labels, discrete Columns
 *    fields are column headers, Measure Values spread over Measure Names (see planLayout).
 *  - Label cells are text as Tableau displays them (dates included); nulls are empty.
 *  - Value cells are numbers: 0.00% for author-selected percentage fields, General for
 *    whole-number columns, #,##0 otherwise (the API does not expose Tableau's number formats).
 *  - Optional grand totals (author setting per worksheet) are computed by the extension.
 *  - Repeated outer row labels are merged; styling copies Tableau's export (Arial 9).
 */
var ExportAll = (function () {
  const PAGE_SIZE = 10000;
  const MEASURE_NAMES = 'Measure Names';
  const MEASURE_VALUES = 'Measure Values';

  // ---------- styles (match Tableau's crosstab export) ----------

  const FONT = { name: 'Arial', sz: 9, color: { rgb: '000000' } };
  const STYLE = {
    dimHeader: { font: FONT, alignment: { horizontal: 'left' } },
    measureHeader: { font: FONT, alignment: { horizontal: 'center' } },
    dimCell: { font: FONT, alignment: { horizontal: 'left', vertical: 'top' } },
    measureCell: { font: FONT, alignment: { vertical: 'center' } }
  };

  // ---------- field classification & captions ----------

  const AGG_RE = /^(SUM|AVG|COUNT|COUNTD|CNT|CNTD|MIN|MAX|MEDIAN|AGG|ATTR|STDEV|STDEVP|VAR|VARP|PCT\d+|KURTOSIS|SKEWNESS|COLLECT|USR)\((.*)\)$/i;
  const DATE_PART = {
    YEAR: 'Year', QUARTER: 'Quarter', MONTH: 'Month', WEEK: 'Week', DAY: 'Day', WEEKDAY: 'Weekday',
    HOUR: 'Hour', MINUTE: 'Minute', SECOND: 'Second',
    TYR: 'Year', TQR: 'Quarter', TMN: 'Month', TWK: 'Week', TDY: 'Day', THR: 'Hour', TMI: 'Minute', TSC: 'Second',
    QY: 'Quarter', MY: 'Month', MDY: 'Day',
    ISOYEAR: 'ISO Year', ISOQUARTER: 'ISO Quarter', ISOWEEK: 'ISO Week', ISOWEEKDAY: 'ISO Weekday'
  };

  function isMeasureField(fieldName) {
    return AGG_RE.test(fieldName) || fieldName === MEASURE_VALUES;
  }

  // "YEAR(Order Date)" -> "Year of Order Date"; other names unchanged.
  function dimensionCaption(fieldName) {
    const m = /^([A-Z]+)\((.*)\)$/.exec(fieldName);
    if (m && DATE_PART[m[1]]) return DATE_PART[m[1]] + ' of ' + m[2];
    return fieldName;
  }

  // ---------- cell builders ----------

  function isNull(dv) {
    return dv == null || dv.nativeValue == null || dv.value === '%null%';
  }

  function textOf(dv) {
    if (dv == null) return '';
    if (dv.formattedValue != null) return String(dv.formattedValue);
    return dv.value == null ? '' : String(dv.value);
  }

  // ---------- number formats ----------
  //
  // The Extensions API does not expose Tableau's number formats (formattedValue is a generic
  // default, e.g. "0.26" for a percentage). Rules matching Tableau's native crosstab export:
  //  - measures the dashboard author marked as percentages (extension settings) -> 0.00%
  //  - percent-of-total quick table calculations (Measure Names id "[pcto:...]")  -> General
  //  - values from a whole-number column (e.g. CNTD(Order ID) on a chart)       -> General
  //  - everything else, including all Measure Values                             -> #,##0
  const FMT_PERCENT = '0.00%';
  const FMT_NUMBER = '#,##0';
  const GRAND_TOTAL = 'Grand Total';

  // Measure caption without aggregation: "SUM(Sales)" -> "Sales", "AGG(index())" -> "index()".
  function measureCaption(fieldName) {
    const m = AGG_RE.exec(fieldName);
    return m ? m[2] : fieldName;
  }

  const TABLE_CALC_ID_RE = /\[pcto:/i;

  function formatFor(caption, dataType, percentSet, id) {
    if (percentSet && percentSet.has(caption)) return FMT_PERCENT;
    if (TABLE_CALC_ID_RE.test(String(id || ''))) return null; // General
    return dataType === 'int' ? null : FMT_NUMBER;          // null = General
  }

  // How a grand total is computed for a measure. Sums and counts add up; distinct counts are
  // summed too (may overcount when a value spans groups); min/max combine; others stay blank.
  // id: Measure Names id ("[ds].[sum:net:qk]", "[ds].[pcto:sum:...]") or field name ("SUM(Sales)").
  function totalKind(id) {
    const s = String(id || '');
    const m = /\[([a-z]+):[^\]]*\]$/i.exec(s) || /^([A-Z]+)\(/i.exec(s);
    const agg = m ? m[1].toLowerCase() : '';
    if (['sum', 'cnt', 'ctd', 'cntd', 'count', 'countd', 'pcto'].includes(agg)) return 'sum';
    if (agg === 'min' || agg === 'max') return agg;
    return null;
  }

  function aggregate(kind, values) {
    const nums = values.map(dv => (isNull(dv) ? NaN : Number(dv.nativeValue))).filter(Number.isFinite);
    if (!kind || !nums.length) return null;
    if (kind === 'min') return Math.min(...nums);
    if (kind === 'max') return Math.max(...nums);
    return nums.reduce((a, b) => a + b, 0);
  }

  // ---------- cell builders ----------

  // Label text as Tableau shows it. A null shows as an empty cell, unless it has an alias
  // (e.g. NULL aliased to "Uncategorized"): the API then reports the alias as formattedValue.
  function labelText(dv) {
    if (!isNull(dv)) return textOf(dv);
    const f = dv && dv.formattedValue;
    return f == null || f === '' || f === 'Null' ? '' : String(f);
  }

  function dimCell(dv) {
    return { t: 's', v: labelText(dv), s: STYLE.dimCell };
  }

  function labelCell(text) {
    return { t: 's', v: text, s: STYLE.dimCell };
  }

  function numberCell(num, z) {
    if (num == null || !Number.isFinite(num)) return { t: 'z', s: STYLE.measureCell };
    if (!z) return { t: 'n', v: num, s: STYLE.measureCell };
    return { t: 'n', v: num, z, s: Object.assign({ numFmt: z }, STYLE.measureCell) };
  }

  function measureCell(dv, z) {
    if (isNull(dv)) return { t: 'z', s: STYLE.measureCell };
    const num = Number(dv.nativeValue);
    if (!Number.isFinite(num)) return { t: 's', v: textOf(dv), s: STYLE.measureCell };
    return numberCell(num, z);
  }

  // Tableau writes no cell at all for a blank (chart measure) header.
  function header(text, isMeasure) {
    if (text == null || text === '') return null;
    return { t: 's', v: text, s: isMeasure ? STYLE.measureHeader : STYLE.dimHeader };
  }

  // ---------- view layout ----------
  //
  // Rules verified against Tableau's native crosstab export:
  //  - Text tables: discrete fields on Rows become row-label columns, discrete fields on Columns
  //    become column headers, in shelf order. Discrete measures (e.g. INDEX(), SUM(Days Of
  //    Supply)) are labels too. Measure Values are spread over Measure Names.
  //  - Charts (bar, pie...): all discrete fields become row-label columns, measures become columns.
  //  - Rows and columns are sorted ascending (nulls first); Measure Names keep the view's order,
  //    which the summary data returns reversed.
  //  - Repeated outer row labels are merged; the innermost row label is not.

  function fieldNameOf(f) {
    if (f == null) return '';
    if (typeof f === 'string') return f;
    return f.name || f.fieldName || f.caption || '';
  }

  async function getVisualSpec(worksheet) {
    try {
      if (typeof worksheet.getVisualSpecificationAsync !== 'function') return null;
      return await worksheet.getVisualSpecificationAsync();
    } catch (e) {
      return null;
    }
  }

  function shelfFields(list) {
    return (list || []).map(f => ({ name: fieldNameOf(f), discrete: !f || f.columnType !== 'continuous' }))
      .filter(f => f.name);
  }

  function isTextTable(spec) {
    const marks = spec && spec.marksSpecifications;
    if (!marks || !marks.length) return false;
    const active = marks[spec.activeMarksSpecificationIndex || 0] || marks[0];
    return String(active.primitiveType || '').toLowerCase() === 'text';
  }

  // Decide which summary columns are row labels (R), column headers (C) and values (V).
  function planLayout(names, spec) {
    const idx = n => names.indexOf(n);
    const mn = idx(MEASURE_NAMES);
    const mv = idx(MEASURE_VALUES);
    const rowShelf = shelfFields(spec && (spec.rowFields || spec.rows));
    const colShelf = shelfFields(spec && (spec.columnFields || spec.columns));
    const used = new Set();
    const take = list => list.map(f => idx(f.name)).filter(i => i >= 0 && !used.has(i) && (used.add(i), true));

    let R, C;
    if (spec && isTextTable(spec)) {
      R = take(rowShelf.filter(f => f.discrete));
      C = take(colShelf.filter(f => f.discrete));
    } else {
      // Charts and unknown layouts: every discrete field is a row label, Measure Names spreads.
      R = take(rowShelf.concat(colShelf).filter(f => f.discrete && f.name !== MEASURE_NAMES));
      C = [];
    }
    // Fields not on a shelf (e.g. on Color/Detail): dimensions become row labels.
    names.forEach((n, i) => {
      if (used.has(i) || i === mn || i === mv || isMeasureField(n)) return;
      used.add(i);
      R.push(i);
    });
    if (mn >= 0 && !used.has(mn)) { used.add(mn); C.push(mn); }
    const V = names.map((_, i) => i).filter(i => !used.has(i) && (i === mv || isMeasureField(names[i])));
    return { R, C, V, mn, mv };
  }

  function sortKey(dv) {
    if (isNull(dv)) return null;
    const n = dv.nativeValue;
    if (n instanceof Date) return n.getTime();
    if (typeof n === 'number' || typeof n === 'boolean') return Number(n);
    return String(n);
  }

  const collator = new Intl.Collator(undefined, { sensitivity: 'base', numeric: true });

  function compareKeys(a, b) {
    for (let i = 0; i < a.length; i++) {
      const x = a[i], y = b[i];
      if (x === y) continue;
      if (x === null) return -1;           // nulls first (as in Tableau's export)
      if (y === null) return 1;
      const c = (typeof x === 'number' && typeof y === 'number') ? x - y : collator.compare(String(x), String(y));
      if (c) return c;
    }
    return 0;
  }

  // Merge runs of equal values in columns [0, depth) of `keys`, hierarchically.
  function runMerges(keys, depth, rowOffset, colOffset, horizontal) {
    const merges = [];
    for (let k = 0; k < depth; k++) {
      let start = 0;
      for (let i = 1; i <= keys.length; i++) {
        const same = i < keys.length && keys[i].slice(0, k + 1).join('\u0001') === keys[start].slice(0, k + 1).join('\u0001');
        if (!same) {
          if (i - start > 1) {
            merges.push(horizontal
              ? { s: { r: rowOffset + k, c: colOffset + start }, e: { r: rowOffset + k, c: colOffset + i - 1 } }
              : { s: { r: rowOffset + start, c: colOffset + k }, e: { r: rowOffset + i - 1, c: colOffset + k } });
          }
          start = i;
        }
      }
    }
    return merges;
  }

  // columns: [{fieldName, dataType}], data: [[DataValue]], spec: visual specification or null,
  // opts: { percentSet, totals: { row, col } } -> { rows: [[cell]], merges: [range] }
  function shapeTable(columns, data, spec, opts) {
    opts = opts || {};
    const percentSet = opts.percentSet;
    const totals = opts.totals || {};
    const names = columns.map(c => c.fieldName);
    const types = columns.map(c => c.dataType);
    const { R, C, V, mn, mv } = planLayout(names, spec);

    // Measure Names: caption, id and view order (the summary data lists them reversed).
    const mnInfo = new Map();
    if (mn >= 0) {
      for (const r of data) {
        const dv = r[mn];
        const cap = textOf(dv);
        if (!mnInfo.has(cap)) mnInfo.set(cap, { id: dv && dv.value != null ? dv.value : dv && dv.nativeValue, rank: 0 });
      }
      Array.from(mnInfo.values()).reverse().forEach((m, i) => { m.rank = i; });
    }
    const keyOf = (i, dv) => (i === mn ? (mnInfo.get(textOf(dv)) || {}).rank : sortKey(dv));
    const strOf = (i, dv) => (i === mn ? textOf(dv) : isNull(dv) ? '\u0000null' : textOf(dv));

    // Group the data into rows (R) and column slots (C).
    const rowMap = new Map(), colMap = new Map();
    for (const r of data) {
      const rk = R.map(i => strOf(i, r[i])).join('\u0001');
      const ck = C.map(i => strOf(i, r[i])).join('\u0001');
      let row = rowMap.get(rk);
      if (!row) rowMap.set(rk, row = { key: R.map(i => keyOf(i, r[i])), str: R.map(i => strOf(i, r[i])), dvs: R.map(i => r[i]), cells: new Map() });
      if (!colMap.has(ck)) colMap.set(ck, { key: C.map(i => keyOf(i, r[i])), str: C.map(i => strOf(i, r[i])), dvs: C.map(i => r[i]) });
      row.cells.set(ck, r);
    }
    // With Measure Names on Rows, Tableau lists every measure under every row group, even when
    // a measure is empty for that group: add the missing rows.
    const mnPosRow = R.indexOf(mn);
    if (mnPosRow >= 0) {
      const groups = new Map();
      for (const row of rowMap.values()) {
        const prefix = row.str.filter((_, k) => k !== mnPosRow).join('\u0001');
        if (!groups.has(prefix)) groups.set(prefix, row);
      }
      for (const proto of groups.values()) {
        for (const [cap, info] of mnInfo) {
          const str = proto.str.slice(); str[mnPosRow] = cap;
          const rk = str.join('\u0001');
          if (rowMap.has(rk)) continue;
          const dvs = proto.dvs.slice(); dvs[mnPosRow] = { value: info.id, nativeValue: info.id, formattedValue: cap };
          const key = proto.key.slice(); key[mnPosRow] = info.rank;
          rowMap.set(rk, { key, str, dvs, cells: new Map() });
        }
      }
    }
    const rows = Array.from(rowMap.values()).sort((a, b) => compareKeys(a.key, b.key));
    const cols = Array.from(colMap.entries()).map(([ck, c]) => Object.assign({ ck }, c))
      .sort((a, b) => compareKeys(a.key, b.key));

    // Measure identity of a value cell: Measure Values take it from Measure Names.
    const mnPosR = R.indexOf(mn), mnPosC = C.indexOf(mn);
    function measureOf(v, row, col) {
      if (v === mv && mn >= 0) {
        const dv = mnPosR >= 0 ? row.dvs[mnPosR] : mnPosC >= 0 ? col.dvs[mnPosC] : null;
        const cap = textOf(dv);
        return { caption: cap, id: (mnInfo.get(cap) || {}).id, type: types[v] };
      }
      return { caption: measureCaption(names[v]), id: names[v], type: types[v] };
    }
    const fmtOf = m => formatFor(m.caption, m.type, percentSet, m.id);

    // Value slots: one per (column key, value field).
    const slots = [];
    cols.forEach(col => V.forEach(v => slots.push({ col, v })));

    // Grand Total column(s): only when a real dimension is on Columns.
    const hasColDims = C.some(i => i !== mn);
    const totalCols = [];
    if (totals.col && hasColDims) {
      const groups = mnPosC >= 0
        ? Array.from(new Set(cols.map(c => c.str[mnPosC]))).sort((a, b) => mnInfo.get(a).rank - mnInfo.get(b).rank)
        : [null];
      groups.forEach(g => V.forEach(v => totalCols.push({ group: g, v })));
    }

    const H = Math.max(1, C.length);
    const out = [];
    const merges = [];

    // Header rows: column labels per level; row-label captions in the last header row.
    for (let l = 0; l < H; l++) {
      const line = [];
      R.forEach(i => {
        if (l !== H - 1 || i === mn) { line.push(null); return; }
        line.push(header(isMeasureField(names[i]) ? measureCaption(names[i]) : dimensionCaption(names[i]), false));
      });
      slots.forEach(s => {
        if (!C.length) { line.push(header('', true)); return; }
        const dv = s.col.dvs[l];
        const text = C[l] === mn ? textOf(dv) : labelText(dv);
        line.push(text === '' && C[l] !== mn ? { t: 's', v: '', s: STYLE.measureHeader } : header(text, true));
      });
      totalCols.forEach(t => {
        const text = C[l] === mn ? t.group : (l === 0 ? GRAND_TOTAL : '');
        line.push(header(text, true));
      });
      out.push(line);
    }
    merges.push(...runMerges(slots.map(s => s.col.str), H - 1, 0, R.length, true));
    if (H > 1 && totalCols.length > 1) {
      merges.push({ s: { r: 0, c: R.length + slots.length }, e: { r: 0, c: R.length + slots.length + totalCols.length - 1 } });
    }

    // Body rows.
    const totalColValue = (row, t) => {
      const matching = cols.filter(c => t.group == null || c.str[mnPosC] === t.group);
      const m = measureOf(t.v, row, matching[0] || cols[0]);
      const vals = matching.map(c => (row.cells.get(c.ck) || [])[t.v]);
      return numberCell(aggregate(totalKind(m.id), vals), fmtOf(m));
    };
    for (const row of rows) {
      const line = row.dvs.map(dimCell);
      slots.forEach(s => {
        const r = row.cells.get(s.col.ck);
        line.push(r ? measureCell(r[s.v], fmtOf(measureOf(s.v, row, s.col))) : { t: 'z', s: STYLE.measureCell });
      });
      totalCols.forEach(t => line.push(totalColValue(row, t)));
      out.push(line);
    }
    merges.push(...runMerges(rows.map(r => r.str), Math.max(0, R.length - 1), H, 0, false));

    // Grand Total row(s): one per measure when Measure Names is on Rows.
    if (totals.row && rows.length) {
      const groups = mnPosR >= 0
        ? Array.from(new Set(rows.map(r => r.str[mnPosR]))).sort((a, b) => mnInfo.get(a).rank - mnInfo.get(b).rank)
        : [null];
      const first = out.length;
      groups.forEach(g => {
        const members = rows.filter(r => g == null || r.str[mnPosR] === g);
        const proto = members[0];
        const line = R.map((i, k) => (k === mnPosR ? labelCell(g) : null));
        slots.forEach(s => {
          const m = measureOf(s.v, proto, s.col);
          const vals = members.map(r => (r.cells.get(s.col.ck) || [])[s.v]);
          line.push(numberCell(aggregate(totalKind(m.id), vals), fmtOf(m)));
        });
        totalCols.forEach(t => {
          const matching = cols.filter(c => t.group == null || c.str[mnPosC] === t.group);
          const m = measureOf(t.v, proto, matching[0] || cols[0]);
          const vals = [];
          members.forEach(r => matching.forEach(c => vals.push((r.cells.get(c.ck) || [])[t.v])));
          line.push(numberCell(aggregate(totalKind(m.id), vals), fmtOf(m)));
        });
        out.push(line);
      });
      // "Grand Total" label: across the row-label columns before Measure Names (or all of them),
      // and down the per-measure total rows.
      const labelCol = mnPosR === 0 ? 1 : 0;
      const lastCol = mnPosR > 0 ? mnPosR - 1 : R.length - 1;
      if (labelCol < R.length) {
        out[first][labelCol] = labelCell(GRAND_TOTAL);
        const last = out.length - 1;
        if (lastCol > labelCol || last > first) merges.push({ s: { r: first, c: labelCol }, e: { r: last, c: Math.max(labelCol, lastCol) } });
      }
    }

    return { rows: out, merges };
  }

  // ---------- naming ----------

  function sheetName(name, used) {
    let base = String(name).replace(/[\[\]:*?\/\\]/g, '_').replace(/^'+|'+$/g, '').trim() || 'Sheet';
    base = base.substring(0, 31);
    let candidate = base;
    let i = 2;
    while (used.has(candidate.toLowerCase())) {
      const suffix = ' (' + i++ + ')';
      candidate = base.substring(0, 31 - suffix.length) + suffix;
    }
    used.add(candidate.toLowerCase());
    return candidate;
  }

  function fileName(dashboardName) {
    const safe = String(dashboardName || 'Dashboard').replace(/[<>:"\/\\|?*\x00-\x1F]/g, '_').trim().replace(/[\s_]+/g, '_');
    const d = new Date();
    const p = x => String(x).padStart(2, '0');
    return safe + '_' + d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) +
      '_' + p(d.getHours()) + p(d.getMinutes()) + '.xlsx';
  }

  // ---------- data reading ----------

  async function readWorksheet(worksheet, onProgress) {
    const reader = await worksheet.getSummaryDataReaderAsync(PAGE_SIZE, { ignoreSelection: true });
    try {
      let columns = reader.columns || [];
      const data = [];
      const total = reader.pageCount;
      for (let i = 0; i < total; i++) {
        onProgress('Reading "' + worksheet.name + '" (page ' + (i + 1) + ' of ' + total + ')...');
        const page = await reader.getPageAsync(i);
        if (!columns.length && page.columns) columns = page.columns;
        for (const r of page.data) data.push(r);
      }
      return { columns, data };
    } finally {
      await reader.releaseAsync();
    }
  }

  function buildSheet(table) {
    const rows = table.rows;
    const ws = XLSX.utils.aoa_to_sheet(rows);
    if (table.merges && table.merges.length) ws['!merges'] = table.merges;
    // Column widths fitted to content, like Tableau's export.
    const widths = [];
    for (const row of rows) {
      row.forEach((c, i) => {
        if (!c) return;
        const len = c && c.v != null ? String(c.t === 'n' ? Math.round(c.v).toLocaleString() : c.v).length : 0;
        widths[i] = Math.max(widths[i] || 0, len);
      });
    }
    ws['!cols'] = widths.map(w => ({ wch: Math.min(Math.max(w + 2, 6), 60) }));
    return ws;
  }

  // ---------- public ----------

  // ---------- measure discovery (for the settings dialog) ----------

  // Captions of the measures used by the given worksheets (Measure Names members and measure columns).
  async function listMeasures(worksheets) {
    const found = new Set();
    for (const ws of worksheets) {
      try {
        const reader = await ws.getSummaryDataReaderAsync(PAGE_SIZE, { ignoreSelection: true });
        try {
          const page = await reader.getPageAsync(0);
          const cols = reader.columns && reader.columns.length ? reader.columns : page.columns;
          const names = cols.map(c => c.fieldName);
          const mnIdx = names.indexOf(MEASURE_NAMES);
          names.forEach(n => { if (n !== MEASURE_VALUES && AGG_RE.test(n)) found.add(measureCaption(n)); });
          if (mnIdx >= 0) page.data.forEach(r => found.add(textOf(r[mnIdx])));
        } finally { await reader.releaseAsync(); }
      } catch (e) { /* skip worksheets that cannot be read */ }
    }
    found.delete('');
    return Array.from(found).sort((a, b) => collator.compare(a, b));
  }

  // ---------- diagnostics (debug mode) ----------

  const DIAG_ROWS = 6;

  function describe(v) {
    if (v instanceof Date) return 'Date(' + v.toISOString() + ')';
    if (v === null) return 'null';
    if (v === undefined) return 'undefined';
    return typeof v + ':' + String(v);
  }

  // Raw metadata the API returns for a worksheet, to compare against Tableau's native export.
  async function collectDiagnostics(worksheet) {
    const out = [];
    let spec = '';
    try {
      spec = typeof worksheet.getVisualSpecificationAsync === 'function'
        ? JSON.stringify(await worksheet.getVisualSpecificationAsync())
        : 'getVisualSpecificationAsync not available';
    } catch (e) { spec = 'error: ' + e.message; }
    out.push([worksheet.name, '(visual spec)', '', '', '', '', spec.substring(0, 32000)]);

    async function firstPage(applyWorksheetFormatting) {
      const reader = await worksheet.getSummaryDataReaderAsync(DIAG_ROWS, { ignoreSelection: true, applyWorksheetFormatting });
      try {
        const page = await reader.getPageAsync(0);
        return { columns: reader.columns && reader.columns.length ? reader.columns : page.columns, data: page.data };
      } finally { await reader.releaseAsync(); }
    }
    const fmt = await firstPage(true);
    const raw = await firstPage(false);
    fmt.columns.forEach((c, ci) => {
      fmt.data.forEach((row, ri) => {
        const dv = row[ci] || {};
        const rdv = (raw.data[ri] || [])[ci] || {};
        out.push([worksheet.name, c.fieldName, c.dataType, String(dv.formattedValue), String(rdv.formattedValue),
          describe(dv.nativeValue), JSON.stringify({ value: dv.value, index: c.index, isReferenced: c.isReferenced })]);
      });
    });
    return out;
  }

  async function exportSheets(dashboard, selectedNames, onProgress, options) {
    onProgress = onProgress || function () {};
    const debug = !!(options && options.debug);
    const percentSet = new Set((options && options.percentFields) || []);
    const totalsBySheet = (options && options.totals) || {};
    const diag = [['Worksheet', 'Field', 'Data type', 'Formatted (worksheet fmt)', 'Formatted (default)', 'Native value', 'Extra']];
    const byName = new Map(dashboard.worksheets.map(w => [w.name, w]));
    const wb = XLSX.utils.book_new();
    const used = new Set();
    const errors = [];
    let exported = 0;

    for (const name of selectedNames) {
      const ws = byName.get(name);
      if (!ws) {
        errors.push({ sheet: name, message: 'not found on dashboard' });
        continue;
      }
      try {
        const { columns, data } = await readWorksheet(ws, onProgress);
        const spec = await getVisualSpec(ws);
        const table = shapeTable(columns, data, spec, { percentSet, totals: totalsBySheet[name] });
        XLSX.utils.book_append_sheet(wb, buildSheet(table), sheetName(name, used));
        exported++;
        if (debug) {
          try { diag.push(...await collectDiagnostics(ws)); }
          catch (e) { diag.push([name, '(diagnostics failed)', '', '', '', '', e.message || String(e)]); }
        }
      } catch (err) {
        errors.push({ sheet: name, message: err.message || String(err) });
      }
    }

    if (!exported) {
      throw new Error(errors.map(e => e.sheet + ': ' + e.message).join('; ') || 'nothing to export');
    }

    if (debug) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(diag), sheetName('_debug', used));

    onProgress('Writing Excel file...');
    const fname = fileName(dashboard.name);
    XLSX.writeFile(wb, fname, { compression: true });
    return { exported, errors, fileName: fname };
  }

  return { exportSheets, listMeasures, _internal: { shapeTable, planLayout, formatFor, totalKind, measureCaption, dimensionCaption, sheetName, fileName } };
})();
