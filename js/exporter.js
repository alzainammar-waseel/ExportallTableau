'use strict';

/* global XLSX */
/*
 * Builds an Excel workbook that mirrors Tableau's native "Export > Crosstab to Excel":
 *  - Measure Names / Measure Values are pivoted into one column per measure.
 *  - Dimension cells are text, written as Tableau displays them (dates included).
 *  - Measure cells are numbers: 0.00% for author-selected percentage fields, General for
 *    counts, #,##0 otherwise (the API does not expose Tableau's number formats).
 *  - Measures not coming from Measure Names (e.g. a chart's SUM(Sales)) get a blank header.
 *  - Styling copies Tableau's export: Arial 9, left-aligned text, centered measure headers.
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
  //  - COUNT / COUNTD measures                                                  -> General
  //  - all other measures                                                       -> #,##0
  const FMT_PERCENT = '0.00%';
  const FMT_NUMBER = '#,##0';
  const COUNT_FIELD_RE = /^(CNT|CNTD|COUNT|COUNTD)\(/i;     // e.g. "CNTD(Order ID)"
  const COUNT_ID_RE = /\[(cnt|ctd|cntd|count|countd):/i;    // Measure Names id, e.g. "[ds].[ctd:Order ID:qk]"

  // Measure caption without aggregation: "SUM(Sales)" -> "Sales", "AGG(Profit Ratio)" -> "Profit Ratio".
  function measureCaption(fieldName) {
    const m = AGG_RE.exec(fieldName);
    return m ? m[2] : fieldName;
  }

  // caption: measure caption; id: field name or Measure Names id; percentSet: Set of captions.
  function formatFor(caption, id, percentSet) {
    if (percentSet && percentSet.has(caption)) return FMT_PERCENT;
    if (COUNT_FIELD_RE.test(id) || COUNT_ID_RE.test(id)) return null; // General
    return FMT_NUMBER;
  }

  function dimCell(dv) {
    return { t: 's', v: textOf(dv), s: STYLE.dimCell };
  }

  function measureCell(dv, z) {
    if (isNull(dv)) return { t: 'z', s: STYLE.measureCell };
    const num = Number(dv.nativeValue);
    if (!Number.isFinite(num)) return { t: 's', v: textOf(dv), s: STYLE.measureCell };
    if (!z) return { t: 'n', v: num, s: STYLE.measureCell };
    return { t: 'n', v: num, z, s: Object.assign({ numFmt: z }, STYLE.measureCell) };
  }

  // Tableau writes no cell at all for a blank (chart measure) header.
  function header(text, isMeasure) {
    if (!text) return null;
    return { t: 's', v: text, s: isMeasure ? STYLE.measureHeader : STYLE.dimHeader };
  }

  // ---------- table shaping ----------
  //
  // Rules verified against Tableau's native crosstab export:
  //  - Dimension columns follow the view's Rows/Columns shelf order (the summary data
  //    lists them alphabetically).
  //  - Rows are sorted ascending by those dimensions (the summary data order varies).
  //  - Measure Names come back in the reverse of the view's order.

  function fieldNameOf(f) {
    if (f == null) return '';
    if (typeof f === 'string') return f;
    return f.name || f.fieldName || f.caption || '';
  }

  // Ordered field names on the view's Rows then Columns shelves; [] if unavailable.
  async function getShelfOrder(worksheet) {
    try {
      if (typeof worksheet.getVisualSpecificationAsync !== 'function') return [];
      const spec = await worksheet.getVisualSpecificationAsync();
      const rows = (spec && (spec.rowFields || spec.rows)) || [];
      const cols = (spec && (spec.columnFields || spec.columns)) || [];
      return rows.concat(cols).map(fieldNameOf).filter(Boolean);
    } catch (e) {
      return [];
    }
  }

  function innerName(fieldName) {
    const m = /^[A-Z0-9]+\((.*)\)$/.exec(fieldName);
    return m ? m[1] : fieldName;
  }

  // Sort column indexes by their position on the shelves; unknown fields keep their order after.
  function orderByShelf(indexes, names, shelf) {
    const pos = i => {
      const n = names[i];
      let p = shelf.indexOf(n);
      if (p < 0) p = shelf.indexOf(innerName(n));
      if (p < 0) p = shelf.indexOf(dimensionCaption(n));
      return p < 0 ? Number.MAX_SAFE_INTEGER : p;
    };
    return indexes.map((i, k) => ({ i, k, p: pos(i) }))
      .sort((a, b) => a.p - b.p || a.k - b.k)
      .map(x => x.i);
  }

  function sortKey(dv) {
    if (isNull(dv)) return null;
    const n = dv.nativeValue;
    if (n instanceof Date) return n.getTime();
    if (typeof n === 'number' || typeof n === 'boolean') return Number(n);
    return String(n);
  }

  const collator = new Intl.Collator(undefined, { sensitivity: 'base' });

  function compareKeys(a, b) {
    for (let i = 0; i < a.length; i++) {
      const x = a[i], y = b[i];
      if (x === y) continue;
      if (x === null) return 1;            // nulls last
      if (y === null) return -1;
      const c = (typeof x === 'number' && typeof y === 'number') ? x - y : collator.compare(String(x), String(y));
      if (c) return c;
    }
    return 0;
  }

  // columns: [{fieldName}], data: [[DataValue]], shelf: [fieldName] -> rows of cells (header first)
  function shapeTable(columns, data, shelf, percentSet) {
    const names = columns.map(c => c.fieldName);
    const mnIdx = names.indexOf(MEASURE_NAMES);
    const mvIdx = names.indexOf(MEASURE_VALUES);
    const all = names.map((_, i) => i);
    const dimIdx = orderByShelf(all.filter(i => i !== mnIdx && i !== mvIdx && !isMeasureField(names[i])), names, shelf || []);
    const measureIdx = all.filter(i => i !== mvIdx && isMeasureField(names[i]));
    return (mnIdx >= 0 && mvIdx >= 0)
      ? pivotMeasures(names, data, dimIdx, measureIdx, mnIdx, mvIdx, percentSet)
      : flatTable(names, data, dimIdx, measureIdx, percentSet);
  }

  function flatTable(names, data, dimIdx, measureIdx, percentSet) {
    const fmts = measureIdx.map(i => formatFor(measureCaption(names[i]), names[i], percentSet));
    const rows = data.map(r => ({ key: dimIdx.map(i => sortKey(r[i])), r }));
    rows.sort((a, b) => compareKeys(a.key, b.key));
    const out = [[
      ...dimIdx.map(i => header(dimensionCaption(names[i]), false)),
      ...measureIdx.map(() => header('', true))
    ]];
    for (const { r } of rows) {
      out.push([...dimIdx.map(i => dimCell(r[i])), ...measureIdx.map((i, k) => measureCell(r[i], fmts[k]))]);
    }
    return out;
  }

  function pivotMeasures(names, data, dimIdx, measureIdx, mnIdx, mvIdx, percentSet) {
    const rowsByKey = new Map();
    const measureOrder = [];
    const seenMeasure = new Set();
    const measureFmt = new Map();
    const extraFmts = measureIdx.map(i => formatFor(measureCaption(names[i]), names[i], percentSet));

    for (const r of data) {
      const key = dimIdx.map(i => textOf(r[i])).join('\u0001');
      let row = rowsByKey.get(key);
      if (!row) {
        row = { key: dimIdx.map(i => sortKey(r[i])), dims: dimIdx.map(i => r[i]), extras: measureIdx.map(i => r[i]), values: new Map() };
        rowsByKey.set(key, row);
      }
      const measure = textOf(r[mnIdx]);
      if (!seenMeasure.has(measure)) {
        seenMeasure.add(measure);
        measureOrder.push(measure);
        const mn = r[mnIdx] || {};
        measureFmt.set(measure, formatFor(measure, String(mn.value != null ? mn.value : mn.nativeValue || ''), percentSet));
      }
      row.values.set(measure, r[mvIdx]);
    }

    const rows = Array.from(rowsByKey.values()).sort((a, b) => compareKeys(a.key, b.key));
    measureOrder.reverse();

    const out = [[
      ...dimIdx.map(i => header(dimensionCaption(names[i]), false)),
      ...measureIdx.map(() => header('', true)),
      ...measureOrder.map(m => header(m, true))
    ]];
    for (const row of rows) {
      out.push([
        ...row.dims.map(dimCell),
        ...row.extras.map((dv, k) => measureCell(dv, extraFmts[k])),
        ...measureOrder.map(m => measureCell(row.values.get(m), measureFmt.get(m)))
      ]);
    }
    return out;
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

  function buildSheet(rows) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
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
        const shelf = await getShelfOrder(ws);
        XLSX.utils.book_append_sheet(wb, buildSheet(shapeTable(columns, data, shelf, percentSet)), sheetName(name, used));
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

  return { exportSheets, listMeasures, _internal: { shapeTable, formatFor, measureCaption, dimensionCaption, sheetName, fileName } };
})();
