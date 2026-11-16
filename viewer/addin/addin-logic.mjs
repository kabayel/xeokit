// Pure logic of the Excel add-in: no Office, no DOM, no imports, so the task pane (browser) and the tests (Node) both load it.

// The add-in's identity.  manifest.xml carries the same literal in <Id>; the server imports this constant.
export const ADDIN_ID = "778730e8-31e8-486a-88dc-3f1b7a2c9d54";

// Same comparison the viewer and the server use: letters and digits only, upper case.
export const canon = (s) => String(s ?? "").toUpperCase().replace(/[^\p{L}\p{N}]+/gu, "");

const text = (v) => (v === null || v === undefined ? "" : String(v));

// header column index -> key attribute (first column wins when two headers have the same canon form)
function keyColumns(header, keyAttributes) {
  const byCanon = new Map();
  for (const k of keyAttributes) if (!byCanon.has(canon(k))) byCanon.set(canon(k), k);
  const seen = new Set(), cols = [];
  header.forEach((h, i) => {
    const c = canon(h), key = byCanon.get(c);
    if (key === undefined || seen.has(c)) return;
    seen.add(c);
    cols.push({ index: i, key });
  });
  return cols;
}

// True when at least one header cell names a key attribute (canon comparison).
export const hasKeyColumn = (header, keyAttributes) => keyColumns(header || [], keyAttributes || []).length > 0;

// Selected sheet rows -> [{ key: value }] for the viewer.
export function rowsFromRange(header, rows, keyAttributes) {
  const cols = keyColumns(header, keyAttributes);
  if (!cols.length) return [];
  const headerText = header.map(text);
  const out = [];
  for (const row of rows) {
    if (row.length === headerText.length && row.every((v, i) => text(v) === headerText[i])) continue;   // the header row itself
    const item = {};
    let any = false;
    for (const { index, key } of cols) {
      const v = text(row[index]);
      if (v === "") continue;
      item[key] = v;
      any = true;
    }
    if (any) out.push(item);
  }
  return out;
}

// Rows of `values` (0-based, headerRow itself excluded) whose key cells match a picked row, every key of it.
// Each needed column is put in canon form once, and the rows are grouped by the joined key of each distinct column set,
// so the cost is rows x columns plus one lookup per pick (not picks x rows x columns).
export function findRowIndexes(values, headerRow, picked) {
  const header = values[headerRow] || [];
  const headerCanon = header.map(canon);
  const colCanon = new Map();                        // column index -> canon cell of every row
  const column = (index) => {
    if (!colCanon.has(index)) colCanon.set(index, values.map((row) => canon(row?.[index])));
    return colCanon.get(index);
  };
  const groups = new Map();                          // "i,j,..." column set -> Map(joined canon values -> row indexes)
  const found = new Set();
  for (const pick of picked) {
    const wanted = new Map();                        // column index -> canon value (first key naming a column wins)
    for (const [key, value] of Object.entries(pick || {})) {
      if (text(value) === "") continue;
      const index = headerCanon.indexOf(canon(key));
      if (index >= 0 && !wanted.has(index)) wanted.set(index, canon(value));
    }
    if (!wanted.size) continue;
    const cols = [...wanted.keys()].sort((a, b) => a - b);
    const sig = cols.join(",");
    if (!groups.has(sig)) {
      const cells = cols.map(column), byKey = new Map();
      for (let r = 0; r < values.length; r++) {
        if (r === headerRow) continue;
        const k = cells.map((c) => c[r]).join("\u0000");   // canon text holds letters and digits only
        if (!byKey.has(k)) byKey.set(k, []);
        byKey.get(k).push(r);
      }
      groups.set(sig, byKey);
    }
    for (const r of groups.get(sig).get(cols.map((c) => wanted.get(c)).join("\u0000")) || []) found.add(r);
  }
  return [...found].sort((a, b) => a - b);
}

// Reverse match by value: rows of `values` (indexes within `values`, like findRowIndexes; headerRow itself excluded) whose cell in
// a key column (header canon-equal to a key attribute) is canon-equal to one of the picked values, whatever attribute the value
// came from.  Picked values shorter than 3 characters after canon are ignored.
export function findRowsByValues(values, headerRow, keys, pickedValues) {
  const wanted = new Set();
  for (const v of pickedValues || []) { const c = canon(v); if (c.length >= 3) wanted.add(c); }
  if (!wanted.size) return [];
  const keyCanon = new Set((keys || []).map(canon));
  const cols = [];
  (values[headerRow] || []).forEach((h, i) => { if (keyCanon.has(canon(h))) cols.push(i); });
  const found = [];
  for (let r = 0; r < values.length; r++) {
    if (r === headerRow) continue;
    if (cols.some((c) => wanted.has(canon(values[r]?.[c])))) found.push(r);
  }
  return found;
}

// Index of the "Ayarlar" row whose A cell is `name` (canon comparison), or -1.
export function findSettingRow(settingsRows, name) {
  const want = canon(name);
  return (settingsRows || []).findIndex((row) => canon(row?.[0]) === want);
}

const settingValue = (settingsRows, name) => {
  const i = findSettingRow(settingsRows, name);
  if (i < 0) return null;
  const v = text(settingsRows[i][1]).trim();
  return v === "" ? null : v;
};

// Rows of the "Ayarlar" sheet -> the server address (B of the row whose A is "Sunucu"), or null.
export const readServerSetting = (settingsRows) => settingValue(settingsRows, "Sunucu");

// Rows of the "Ayarlar" sheet -> the data sheet name (B of the row whose A is "Sayfa"), or null when empty or missing.
export const readSheetSetting = (settingsRows) => settingValue(settingsRows, "Sayfa");

// Rows of a sheet (Excel's grid): an area this tall is a whole column (or the whole sheet).
export const SHEET_ROWS = 1048576;

// What to read for a selection sent to the viewer.  areas / used: { rowIndex, rowCount, columnIndex, columnCount }
// (absolute, 0-based); the first used row is the header.  Every area counts.  A whole column (or the whole sheet) in any
// area would send the first rows of the sheet and load their models, so it is not sent: { wholeColumn: true }.  Else
// { columns, runs }: columns = the selected columns (the hull of the areas) inside the used range, so only the headers
// the user selected are keys (a whole row keeps them all); runs = the selected rows below the header inside the used
// range, merged and ascending.  null when nothing is left.
export function selectionPlan(areas, used, sheetRows = SHEET_ROWS) {
  if (!areas?.length) return null;
  if (areas.some((a) => a.rowCount >= sheetRows)) return { wholeColumn: true };
  const first = Math.min(...areas.map((a) => a.columnIndex));
  const end = Math.max(...areas.map((a) => a.columnIndex + a.columnCount));
  const columns = columnWindow({ columnIndex: first, columnCount: end - first }, used);
  if (!columns) return null;
  const top = used.rowIndex + 1, bottom = used.rowIndex + used.rowCount;   // data rows: top .. bottom - 1
  const spans = areas
    .map((a) => ({ from: Math.max(a.rowIndex, top), to: Math.min(a.rowIndex + a.rowCount, bottom) }))
    .filter((s) => s.to > s.from)
    .sort((x, y) => x.from - y.from);
  const runs = [];
  for (const s of spans) {
    const open = runs[runs.length - 1];
    if (open && s.from <= open.rowIndex + open.rowCount) open.rowCount = Math.max(open.rowCount, s.to - open.rowIndex);
    else runs.push({ rowIndex: s.from, rowCount: s.to - s.from });
  }
  return runs.length ? { columns, runs } : null;
}

// The first `want` rows of `runs` (from selectionPlan) that are not hidden, by a filter or by hand; ascending.
// readHidden(spans) answers, for each { rowIndex, rowCount } span, true (every row hidden), false (none) or null (mixed),
// all in one Excel round trip.  Every run is asked once first, so a sheet without hidden rows costs one round trip; a
// mixed run is then asked row by row, `chunk` rows per round trip, and the asking stops once `want` rows are found.
// A single row answering null counts as visible.
export async function firstVisibleRows(runs, want, chunk, readHidden) {
  const rows = [];
  if (!runs?.length || want <= 0) return rows;
  const whole = await readHidden(runs);
  for (let i = 0; i < runs.length && rows.length < want; i++) {
    const { rowIndex, rowCount } = runs[i];
    if (whole[i] === true) continue;
    if (whole[i] === false || rowCount === 1) {
      for (let r = rowIndex; r < rowIndex + rowCount && rows.length < want; r++) rows.push(r);
      continue;
    }
    for (let start = rowIndex; start < rowIndex + rowCount && rows.length < want; start += chunk) {
      const count = Math.min(chunk, rowIndex + rowCount - start);
      const single = Array.from({ length: count }, (_, k) => ({ rowIndex: start + k, rowCount: 1 }));
      const states = await readHidden(single);
      for (let k = 0; k < count && rows.length < want; k++) if (states[k] !== true) rows.push(start + k);
    }
  }
  return rows;
}

// Ascending row indexes -> runs of consecutive rows { rowIndex, rowCount }, one Excel block read each.
export function rowRuns(rows) {
  const runs = [];
  for (const r of rows) {
    const open = runs[runs.length - 1];
    if (open && open.rowIndex + open.rowCount === r) open.rowCount++;
    else runs.push({ rowIndex: r, rowCount: 1 });
  }
  return runs;
}

// Which columns of the used range to read for a selection: the selected columns that lie inside the used range, so only
// the headers the user actually selected count as keys (a whole-row selection keeps every column).  null when none.
export function columnWindow(sel, used) {
  const start = Math.max(sel.columnIndex, used.columnIndex);
  const end = Math.min(sel.columnIndex + sel.columnCount, used.columnIndex + used.columnCount);   // exclusive
  if (end <= start) return null;
  return { columnIndex: start, columnCount: end - start };
}

// Counter-based gate: while the add-in itself changes the Excel selection, the selection-changed handler must stay quiet.
export function makeSelectionGate() {
  let depth = 0;
  return {
    enter() { depth++; },
    leave() { if (depth > 0) depth--; },
    get active() { return depth > 0; },
  };
}

// ---- viewer side: which model objects a sheet row stands for --------------------------------------------------------

// attrs: the object's attributes, a plain object ({ name: value }) or a Map already keyed by canon(name).
const canonAttrs = (attrs, canonFn) =>
  attrs instanceof Map ? attrs : new Map(Object.entries(attrs || {}).map(([k, v]) => [canonFn(k), v]));

// Value-based matching.  A weld carries a spool id as ISOKEY-Unique, the pipes and elbows of that spool carry the same
// id under another name (Component Attribute 5): selecting the id in Excel must light up all of them.  So a component stands
// for a sheet row when, for every key cell of the row, one of the component's attribute values (under any name) equals
// the cell value; a row with no such component falls back to the components agreeing with any single cell.
export function objectValues(attrs, canonFn = canon) {
  const out = new Set();
  const values = attrs instanceof Map ? attrs.values() : Object.values(attrs);
  for (const v of values) { const c = canonFn(v); if (c) out.add(c); }
  return out;
}
export function objectMatchesRow(attrs, rowMatches, canonFn = canon) {
  const values = attrs instanceof Set ? attrs : objectValues(attrs, canonFn);
  let cells = 0;
  for (const { value } of rowMatches) {
    const v = canonFn(value);
    if (!v) continue;
    cells++;
    if (!values.has(v)) return false;
  }
  return cells > 0;
}
export function matchObjectsToRows(objects, rowMatches, canonFn = canon) {
  const rows = new Map();                            // row -> [{ attr, value }] in canon form, without repeated values
  const byValue = new Map();                         // value -> Set(row)
  for (const [row, list] of rowMatches) {
    const seen = new Set(), cells = [];
    for (const m of list) {
      const value = canonFn(m.value);
      if (!value || seen.has(value)) continue;
      seen.add(value);
      cells.push({ attr: canonFn(m.attr), value });
      if (!byValue.has(value)) byValue.set(value, new Set());
      byValue.get(value).add(row);
    }
    if (cells.length) rows.set(row, cells);
  }
  const strict = new Set(), loose = new Map(), matchedRows = new Set();   // loose: row -> ids agreeing with one cell
  for (const [id, attrs] of objects) {
    const values = objectValues(attrs, canonFn);
    const candidates = new Set();
    for (const v of values) for (const row of byValue.get(v) || []) candidates.add(row);
    for (const row of candidates) {
      if (objectMatchesRow(values, rows.get(row), canonFn)) { strict.add(id); matchedRows.add(row); }
      else { if (!loose.has(row)) loose.set(row, []); loose.get(row).push(id); }
    }
  }
  for (const [row, ids] of loose) if (!matchedRows.has(row)) for (const id of ids) strict.add(id);
  return [...strict];
}

// ---- viewer side: exact row matching, number reading, totals, batching (Excel data, E1-E3) ----------------------------

// Reads a number off the front of a cell: "12,5", "12.5 kg", "1.250,5", "1,250.5" ("1,250" is 1.25).  Returns
// { n, decimals } or null.  When both separators appear the last one is the decimal separator (used once) and the other
// is the thousands separator; a single kind that repeats is a thousands separator; a single "," or "." once is the
// decimal separator.  Thousands separators are accepted only when every group after the first has exactly 3 digits
// ("1.250.000", "1,234,567.8"; "1.5.2" and "15.11.2026" are not numbers).  A trailing unit is accepted only when it has
// no digits and does not start with "-", "/" or "x" ("12.5 kg", "1200 mm"; "6-P-1001", "2026-11-15", "3x2", "1/2" are
// not numbers).
function readNumber(v) {
  if (typeof v === "number") return Number.isFinite(v) ? { n: v, decimals: (String(v).split(".")[1] || "").replace(/e.*/i, "").length } : null;
  if (typeof v !== "string") return null;
  const m = /^\s*([-+]?)(\d+(?:[.,]\d+)*)(.*)$/s.exec(v);
  if (!m) return null;
  const unit = m[3].trim();
  if (/^[.,]/.test(m[3]) || /\d/.test(unit) || /^[-/xX]/.test(unit)) return null;   // "1e3", "12.5.x", tags, dates, "3x2"
  let digits = m[2], decimals = 0;
  const lastDot = digits.lastIndexOf("."), lastComma = digits.lastIndexOf(",");
  const dots = digits.split(".").length - 1, commas = digits.split(",").length - 1;
  let dec = -1;
  if (lastDot >= 0 && lastComma >= 0) {
    dec = Math.max(lastDot, lastComma);
    if ((dec === lastDot ? dots : commas) !== 1) return null;                         // decimal separator used once
  }
  else if (lastDot >= 0 && dots === 1) dec = lastDot;
  else if (lastComma >= 0 && commas === 1) dec = lastComma;
  const whole = dec >= 0 ? digits.slice(0, dec) : digits;
  if (/[.,]/.test(whole) && !whole.split(/[.,]/).slice(1).every((g) => g.length === 3)) return null;
  if (dec >= 0) { decimals = digits.length - dec - 1; digits = whole.replace(/[.,]/g, "") + "." + digits.slice(dec + 1); }
  else digits = digits.replace(/[.,]/g, "");
  const n = Number((m[1] === "-" ? "-" : "") + digits);
  return Number.isFinite(n) ? { n, decimals } : null;
}
export const parseNumber = (v) => readNumber(v)?.n ?? null;
export const decimalsOf = (v) => readNumber(v)?.decimals ?? 0;

// Exact row -> object matching, no fallback: an object belongs to a row when every key cell value of the row is among its
// attribute values (objectMatchesRow).  objects: [id, Map(canon attr -> value)]; rowMatches: Map(row -> [{ attr, value }]).
// Returns Map(row -> ids) for the rows that matched at least one object.
export function matchRowsExact(objects, rowMatches, canonFn = canon) {
  const sets = new Map(), byValue = new Map();                    // id -> Set(canon values); canon value -> [id]
  for (const [id, attrs] of objects) {
    const values = objectValues(attrs, canonFn);
    sets.set(id, values);
    for (const v of values) { if (!byValue.has(v)) byValue.set(v, []); byValue.get(v).push(id); }
  }
  const out = new Map();
  for (const [row, list] of rowMatches) {
    const first = list.map((m) => canonFn(m.value)).find(Boolean);
    if (!first) continue;
    const ids = (byValue.get(first) || []).filter((id) => objectMatchesRow(sets.get(id), list, canonFn));
    if (ids.length) out.set(row, ids);
  }
  return out;
}

const isEmptyValue = (v) => text(v).trim() === "";

// "sum" when there is at least one non-empty value and every non-empty value is a number, else "list".
export function defaultMode(values) {
  const filled = (values || []).filter((v) => !isEmptyValue(v));
  return filled.length && filled.every((v) => parseNumber(v) !== null) ? "sum" : "list";
}

// Per sheet row, one value per chosen column.  columns: [{ name, mode: "sum" | "list" }].  attributesOf(id) -> { name: value }.
// sum: the numbers added, rounded to the most decimals among them; null when none.  list: canon-distinct values joined with
// "; " in first-seen order and spelling; null when none.  skipped: components (once per column) whose value was not a number.
export function aggregateRows(rowIds, attributesOf, columns) {
  const wanted = columns.map((c) => canon(c.name));
  const cache = new Map();                                       // id -> value per column
  const valuesOf = (id) => {
    if (!cache.has(id)) {
      const found = new Array(columns.length).fill(undefined);
      for (const [k, v] of Object.entries(attributesOf(id) || {})) {
        const ck = canon(k);
        wanted.forEach((w, i) => { if (found[i] === undefined && w === ck) found[i] = v; });
      }
      cache.set(id, found);
    }
    return cache.get(id);
  };
  const skippedKeys = new Set();
  const rows = [];
  for (const [row, ids] of rowIds) {
    const values = columns.map((col, i) => {
      if (col.mode === "sum") {
        let sum = 0, any = false, decimals = 0;
        for (const id of ids) {
          const v = valuesOf(id)[i];
          if (v === undefined || isEmptyValue(v)) continue;
          const r = readNumber(v);
          if (!r) { skippedKeys.add(i + "\0" + id); continue; }
          sum += r.n; any = true; decimals = Math.max(decimals, r.decimals);
        }
        return any ? Number(sum.toFixed(Math.min(decimals, 100))) : null;
      }
      const seen = new Set(), list = [];
      for (const id of ids) {
        const v = valuesOf(id)[i];
        if (v === undefined || isEmptyValue(v)) continue;
        const c = canon(v);
        if (seen.has(c)) continue;
        seen.add(c); list.push(text(v));
      }
      return list.length ? list.join("; ") : null;
    });
    rows.push({ row, values });
  }
  return { rows, skipped: skippedKeys.size };
}

// The colour of the most rows an object belongs to; a tie goes to the colour of the smallest row number.
export function colorOfObjects(rowIds, colorOfRow) {
  const per = new Map();                                         // id -> Map(colour -> { count, firstRow })
  for (const [row, ids] of rowIds) {
    const color = colorOfRow.get(row);
    if (color === undefined) continue;
    for (const id of ids) {
      if (!per.has(id)) per.set(id, new Map());
      const m = per.get(id), e = m.get(color);
      if (e) { e.count++; if (row < e.firstRow) e.firstRow = row; } else m.set(color, { count: 1, firstRow: row });
    }
  }
  const out = new Map();
  for (const [id, m] of per) {
    let best = null;
    for (const [color, e] of m) if (!best || e.count > best.count || (e.count === best.count && e.firstRow < best.firstRow)) best = { color, ...e };
    out.set(id, best.color);
  }
  return out;
}

export function batches(list, size = 500) {
  const out = [];
  for (let i = 0; i < list.length; i += size) out.push(list.slice(i, i + size));
  return out;
}

// Answers of api/find for consecutive batches -> one answer; `row` of each batch is an index into that batch's rows, and
// batchRows[b][i].row is the sheet row.  null when any answer is missing.
export function mergeFindAnswers(batchRows, answers) {
  if (answers.some((a) => !a)) return null;
  const files = new Map(), unmatched = [];
  let building = false;
  answers.forEach((a, b) => {
    const sheetRow = (m) => ({ ...m, row: batchRows[b][m.row].row });
    for (const f of a.files || []) {
      if (!files.has(f.id)) files.set(f.id, { ...f, matches: [] });
      files.get(f.id).matches.push(...(f.matches || []).map(sheetRow));
    }
    unmatched.push(...(a.unmatched || []).map(sheetRow));
    if (a.building) building = true;
  });
  return { files: [...files.values()], unmatched, building };
}

// merged.unmatched -> one entry per sheet row, ascending, with the cells found in no model.
export function unmatchedRows(merged) {
  const byRow = new Map();
  for (const { row, attr, value } of merged.unmatched || []) {
    if (!byRow.has(row)) byRow.set(row, []);
    byRow.get(row).push({ attr, value });
  }
  return [...byRow].sort((a, b) => a[0] - b[0]).map(([row, missing]) => ({ row, missing }));
}

// Whether loading `fileCount` files of `bytes` bytes in all asks first: more files than maxFiles (many small files take
// long too) or more bytes than maxBytes.  A limit left out does not count.
export const needsLoadConfirm = (fileCount, bytes, { maxFiles = Infinity, maxBytes = Infinity } = {}) =>
  fileCount > maxFiles || bytes > maxBytes;
