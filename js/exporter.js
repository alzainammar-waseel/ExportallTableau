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

  // ---------- data value helpers ----------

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
  //  - percent-of-total quick table calculations (fieldId "[pcto:...]")         -> General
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

  // A quick table calculation's id has a derivation before the aggregation:
  // "[ds].[pcto:ctd:Calculation_1:qk]" (% of Total of a distinct count) vs "[ds].[ctd:Calculation_1:qk]".
  const DERIVED_ID_RE = /\[([a-z]+):[a-z]+:[^\]]+:[a-z]+\]$/i;

  function tableCalcOf(id) {
    const m = DERIVED_ID_RE.exec(String(id || ''));
    return m ? m[1].toLowerCase() : null;
  }

  // Column header as Tableau's crosstab export writes it (verified: SUM, AGG, CNT, CNTD, % of Total).
  // Unverified aggregations keep the raw field name, e.g. "AVG(Sales)".
  const AGG_PREFIX = { CNT: 'Count of ', COUNT: 'Count of ', CNTD: 'Distinct count of ', COUNTD: 'Distinct count of ' };

  function headerCaption(fieldName, id) {
    let base = fieldName;
    const m = AGG_RE.exec(fieldName);
    if (m) {
      const agg = m[1].toUpperCase();
      if (agg === 'SUM' || agg === 'AGG') base = m[2];
      else if (AGG_PREFIX[agg]) base = AGG_PREFIX[agg] + m[2];
    }
    const calc = tableCalcOf(id);
    if (!calc) return base;
    return calc === 'pcto' ? '% of Total ' + base : base + ' (table calc)';
  }

  // fieldId of each summary column, taken from the visual specification (the summary reader's
  // Column.fieldId is empty on Desktop 2025.1). A quick table calculation comes back with its base
  // measure's fieldName (e.g. CNTD(Count of Claims) twice): the base field comes first, the table
  // calculation after it; a float/int difference overrides that order. Fallback: the field name.
  function resolveFieldIds(names, types, spec) {
    const byName = new Map();
    const add = f => {
      if (!f || !f.name || !f.fieldId) return;
      const list = byName.get(f.name) || [];
      if (!list.includes(f.fieldId)) list.push(f.fieldId);
      byName.set(f.name, list);
    };
    if (spec) {
      (spec.rowFields || []).forEach(add);
      (spec.columnFields || []).forEach(add);
      (spec.marksSpecifications || []).forEach(ms => (ms.encodings || []).forEach(e => add(e && e.field)));
    }
    const ids = names.slice();
    const columnsByName = new Map();
    names.forEach((n, i) => columnsByName.set(n, (columnsByName.get(n) || []).concat(i)));
    for (const [name, idxs] of columnsByName) {
      const cand = byName.get(name);
      if (!cand || cand.length !== idxs.length) continue;
      const base = cand.filter(id => !tableCalcOf(id));
      const calc = cand.filter(id => tableCalcOf(id));
      if (idxs.length === 2 && base.length === 1 && calc.length === 1 &&
          types[idxs[0]] === 'float' && types[idxs[1]] !== 'float') {
        ids[idxs[0]] = calc[0];
        ids[idxs[1]] = base[0];
        continue;
      }
      base.concat(calc).forEach((id, k) => { ids[idxs[k]] = id; });
    }
    return ids;
  }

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

  // A blank header writes no cell at all, as Tableau does (e.g. above Measure Values when
  // Measure Names is on Rows).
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
  //    Exception: with Measure Values on a shelf, the measures run along that shelf's side and
  //    discrete fields keep their side; with Measure Values on Rows, the other measures become
  //    extra rows after the Measure Names members.
  //  - Measures other than Measure Values (Marks card, Tooltip, a measure on a shelf) get one
  //    column each, headed with their caption, after the Measure Names members, A-Z.
  //  - A sheet with no dimensions: one measure is a bare value; several are "caption | value" rows.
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

    const onShelf = (shelf, name) => shelf.some(f => f.name === name);
    const mvOnRows = mn >= 0 && onShelf(rowShelf, MEASURE_VALUES);
    const mvOnCols = mn >= 0 && onShelf(colShelf, MEASURE_VALUES);
    let R, C;
    if (spec && isTextTable(spec)) {
      R = take(rowShelf.filter(f => f.discrete));
      C = take(colShelf.filter(f => f.discrete));
    } else if (mvOnRows || mvOnCols) {
      // Charts with Measure Values on a shelf: the measures run along that shelf's side and
      // discrete fields keep their own side (e.g. MONTH on Columns, Measure Values on Rows:
      // months across, measures down).
      R = take(rowShelf.filter(f => f.discrete && f.name !== MEASURE_NAMES));
      C = take(colShelf.filter(f => f.discrete && f.name !== MEASURE_NAMES));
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
    if (mn >= 0 && !used.has(mn)) { used.add(mn); (mvOnRows && !isTextTable(spec) ? R : C).push(mn); }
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
    const ids = resolveFieldIds(names, types, spec);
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
    const mnIds = new Set(Array.from(mnInfo.values()).map(m => String(m.id)));

    // Value fields: Measure Values is spread over Measure Names. Every other measure (Marks card,
    // Tooltip, a measure on a shelf) is a plain measure: one column, not crossed with Measure Names.
    // A plain measure that is also a Measure Names member (same fieldId) is already exported there.
    const hasMV = mv >= 0 && mn >= 0 && V.includes(mv);
    // "% of Total" is named after the field it is computed along; the API does not report that
    // field, so it is added only when the view has a single dimension (every case seen).
    const dims = R.concat(C).filter(i => i !== mn);
    const along = dims.length === 1 ? ' along ' + dimensionCaption(names[dims[0]]) : '';
    let plain = V.filter(v => !(hasMV && v === mv) && !(mn >= 0 && mnIds.has(String(ids[v]))))
      .map(v => ({ v, header: headerCaption(names[v], ids[v]) + (tableCalcOf(ids[v]) === 'pcto' ? along : ''),
        caption: measureCaption(names[v]), id: ids[v], type: types[v] }))
      .sort((a, b) => collator.compare(a.header, b.header) || a.v - b.v);
    const fmtOf = m => formatFor(m.caption, m.type, percentSet, m.id);

    // Measure Names as a row label: the other measures become extra Measure Names rows after the
    // members, A-Z (as Tableau lists them), instead of columns repeated on every member's row.
    if (hasMV && R.includes(mn) && plain.length) {
      const extra = plain.filter(p => !mnInfo.has(p.header));
      let rank = mnInfo.size;
      extra.forEach(p => mnInfo.set(p.header, { id: p.id, rank: rank++, caption: p.caption, type: p.type }));
      const seen = new Set();
      const added = [];
      for (const r of data) {
        const base = dims.map(i => (isNull(r[i]) ? '\u0000' : textOf(r[i]))).join('\u0001'); // one per mark
        for (const p of extra) {
          const key = p.header + '\u0002' + base;
          if (seen.has(key) || isNull(r[p.v])) continue;
          seen.add(key);
          const copy = r.slice();
          copy[mn] = { value: p.id, nativeValue: p.id, formattedValue: p.header };
          copy[mv] = r[p.v];
          added.push(copy);
        }
      }
      data = data.concat(added);
      plain = plain.filter(p => !extra.includes(p));
    }

    // A sheet with no dimensions (KPI tile), as Tableau writes it: one measure is a bare value,
    // several are "caption | value" rows.
    if (!R.length && !C.length) {
      const first = v => data.map(r => r[v]).find(dv => !isNull(dv)) || null;
      if (plain.length === 1) return { rows: [[measureCell(first(plain[0].v), fmtOf(plain[0]))]], merges: [] };
      return { rows: plain.map(p => [labelCell(p.header), measureCell(first(p.v), fmtOf(p))]), merges: [] };
    }

    const keyOf = (i, dv) => (i === mn ? (mnInfo.get(textOf(dv)) || {}).rank : sortKey(dv));
    const strOf = (i, dv) => (i === mn ? textOf(dv) : isNull(dv) ? '\u0000null' : textOf(dv));

    // Group the data into rows (R) and column keys (C).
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
    const mnPosR = R.indexOf(mn), mnPosC = C.indexOf(mn);
    if (mnPosR >= 0) {
      const groups = new Map();
      for (const row of rowMap.values()) {
        const prefix = row.str.filter((_, k) => k !== mnPosR).join('\u0001');
        if (!groups.has(prefix)) groups.set(prefix, row);
      }
      for (const proto of groups.values()) {
        for (const [cap, info] of mnInfo) {
          const str = proto.str.slice(); str[mnPosR] = cap;
          const rk = str.join('\u0001');
          if (rowMap.has(rk)) continue;
          const dvs = proto.dvs.slice(); dvs[mnPosR] = { value: info.id, nativeValue: info.id, formattedValue: cap };
          const key = proto.key.slice(); key[mnPosR] = info.rank;
          rowMap.set(rk, { key, str, dvs, cells: new Map() });
        }
      }
    }
    const rows = Array.from(rowMap.values()).sort((a, b) => compareKeys(a.key, b.key));
    const cols = Array.from(colMap.entries()).map(([ck, c]) => Object.assign({ ck }, c))
      .sort((a, b) => compareKeys(a.key, b.key));

    // Column groups: column keys that differ only in Measure Names. Plain measures get one column
    // per group, read from whichever of the group's columns holds the mark's value (a plain
    // measure repeats the same value on every Measure Names row of a mark).
    const groups = [];
    const groupByKey = new Map();
    cols.forEach(col => {
      const k = col.str.filter((_, l) => l !== mnPosC).join('\u0001');
      let g = groupByKey.get(k);
      if (!g) { groupByKey.set(k, g = { cols: [], proto: col }); groups.push(g); }
      g.cols.push(col);
    });

    const cellDv = (row, col, v) => (row.cells.get(col.ck) || [])[v];
    const plainDv = (row, gcols, v) => {
      for (const c of gcols) { const dv = cellDv(row, c, v); if (dv && !isNull(dv)) return dv; }
      return null;
    };
    const mnRank = cap => (mnInfo.get(cap) || {}).rank;

    // Value slots, in Tableau's order: per column group, Measure Values (by Measure Names) and
    // then the plain measures A-Z.
    const slots = [];
    groups.forEach(g => {
      if (hasMV) g.cols.forEach(col => slots.push({ kind: 'mv', col, proto: col }));
      plain.forEach(p => slots.push({ kind: 'p', p, gcols: g.cols, proto: g.proto }));
    });

    // Grand Total columns: only when a real dimension is on Columns.
    const hasColDims = C.some(i => i !== mn);
    const totalSlots = [];
    if (totals.col && hasColDims) {
      if (hasMV) {
        if (mnPosC >= 0) {
          Array.from(new Set(cols.map(c => c.str[mnPosC]))).sort((a, b) => mnRank(a) - mnRank(b))
            .forEach(m => totalSlots.push({ kind: 'mv', total: true, member: m, tcols: cols.filter(c => c.str[mnPosC] === m) }));
        } else {
          totalSlots.push({ kind: 'mv', total: true, member: null, tcols: cols });
        }
      }
      plain.forEach(p => totalSlots.push({ kind: 'p', total: true, p }));
    }
    const allSlots = slots.concat(totalSlots);

    // Measure shown in a slot, for its number format and grand total.
    function measureOf(s, row) {
      if (s.kind === 'p') return s.p;
      const cap = mnPosR >= 0 ? textOf(row.dvs[mnPosR])
        : s.total ? s.member : mnPosC >= 0 ? textOf(s.col.dvs[mnPosC]) : '';
      // Members added from other measures (see above) keep their own settings caption and type.
      const info = mnInfo.get(cap) || {};
      return { caption: info.caption || cap, id: info.id, type: info.type || types[mv] };
    }
    // Values a slot reads for one row (a total column reads several).
    function slotDvs(s, row) {
      if (s.kind === 'mv') return s.total ? s.tcols.map(c => cellDv(row, c, mv)) : [cellDv(row, s.col, mv)];
      return s.total ? groups.map(g => plainDv(row, g.cols, s.p.v)) : [plainDv(row, s.gcols, s.p.v)];
    }

    // Header rows: one per Columns field. Plain measure captions go on the Measure Names level;
    // without Measure Names on Columns, on an extra caption row when several measures share a
    // column group. With nothing on Columns, one row of captions.
    const captionRow = C.length > 0 && mnPosC < 0 && plain.length > 1;
    const levels = C.length + (captionRow ? 1 : 0);
    const H = Math.max(1, levels);

    function slotHeader(s, l) {
      const capLevel = !C.length || l >= C.length;
      if (s.total) {
        if (capLevel) return s.kind === 'p' ? s.p.header : '';
        if (C[l] === mn) return s.kind === 'p' ? s.p.header : s.member;
        return l === 0 ? GRAND_TOTAL : '';
      }
      if (capLevel) return { text: s.kind === 'p' ? s.p.header : '', measure: true };
      if (C[l] === mn) return { text: s.kind === 'p' ? s.p.header : textOf(s.col.dvs[l]), measure: true };
      return { text: labelText(s.proto.dvs[l]), measure: false };
    }
    function slotKey(s, l) {
      if (!C.length || l >= C.length) return s.kind === 'p' ? 'p' + s.p.v : 'mv';
      if (C[l] === mn) return s.kind === 'p' ? 'p' + s.p.v : 'm' + s.col.str[l];
      return s.proto.str[l];
    }

    const out = [];
    const merges = [];
    for (let l = 0; l < H; l++) {
      const line = [];
      R.forEach(i => {
        if (l !== H - 1 || i === mn) { line.push(null); return; }
        line.push(header(isMeasureField(names[i]) ? measureCaption(names[i]) : dimensionCaption(names[i]), false));
      });
      slots.forEach(s => {
        const h = slotHeader(s, l);
        // A null dimension label on Columns still gets an (empty) header cell.
        line.push(h.text === '' && !h.measure ? { t: 's', v: '', s: STYLE.measureHeader } : header(h.text, true));
      });
      totalSlots.forEach(s => line.push(header(slotHeader(s, l), true)));
      out.push(line);
    }
    merges.push(...runMerges(slots.map(s => Array.from({ length: H }, (_, l) => slotKey(s, l))), H - 1, 0, R.length, true));
    if (H > 1 && totalSlots.length > 1) {
      merges.push({ s: { r: 0, c: R.length + slots.length }, e: { r: 0, c: R.length + slots.length + totalSlots.length - 1 } });
    }

    // Body rows.
    for (const row of rows) {
      const line = row.dvs.map(dimCell);
      allSlots.forEach(s => {
        const m = measureOf(s, row);
        const dvs = slotDvs(s, row);
        line.push(s.total ? numberCell(aggregate(totalKind(m.id), dvs), fmtOf(m)) : measureCell(dvs[0], fmtOf(m)));
      });
      out.push(line);
    }
    merges.push(...runMerges(rows.map(r => r.str), Math.max(0, R.length - 1), H, 0, false));

    // Grand Total row(s): one per measure when Measure Names is on Rows.
    if (totals.row && rows.length) {
      const rowGroups = mnPosR >= 0
        ? Array.from(new Set(rows.map(r => r.str[mnPosR]))).sort((a, b) => mnRank(a) - mnRank(b))
        : [null];
      const first = out.length;
      rowGroups.forEach(g => {
        const members = rows.filter(r => g == null || r.str[mnPosR] === g);
        const line = R.map((i, k) => (k === mnPosR ? labelCell(g) : null));
        allSlots.forEach(s => {
          const m = measureOf(s, members[0]);
          const dvs = [];
          members.forEach(r => dvs.push(...slotDvs(s, r)));
          line.push(numberCell(aggregate(totalKind(m.id), dvs), fmtOf(m)));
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

  // ---------- measure discovery (for the settings dialog) ----------

  // Captions of the measures used by the given worksheets (Measure Names members and measure columns).
  async function listMeasures(worksheets) {
    const found = new Set();
    for (const ws of worksheets) {
      try {
        const reader = await ws.getSummaryDataReaderAsync(PAGE_SIZE, { ignoreSelection: true });
        try {
          let cols = reader.columns || [];
          const addMeasureColumns = () => cols.forEach(c => {
            if (c.fieldName !== MEASURE_VALUES && AGG_RE.test(c.fieldName)) found.add(measureCaption(c.fieldName));
          });
          addMeasureColumns();
          for (let p = 0; p < reader.pageCount; p++) {
            const page = await reader.getPageAsync(p);
            if (!cols.length && page.columns) { cols = page.columns; addMeasureColumns(); }
            const mnIdx = cols.map(c => c.fieldName).indexOf(MEASURE_NAMES);
            if (mnIdx < 0) break; // no Measure Names: later pages add nothing
            page.data.forEach(r => found.add(textOf(r[mnIdx])));
          }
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

  // ---------- public ----------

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

  return { exportSheets, listMeasures, _internal: { shapeTable, planLayout, formatFor, totalKind, measureCaption, headerCaption, resolveFieldIds, dimensionCaption, sheetName, fileName } };
})();
