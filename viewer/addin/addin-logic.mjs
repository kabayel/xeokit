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

// Which sheet rows to read for a selection: the selected rows that lie inside the used range, below the header row,
// at most `limit` of them.  sel/used: { rowIndex, rowCount } (absolute, 0-based).  null when nothing is left.
export function selectionWindow(sel, used, headerRow, limit) {
  const start = Math.max(sel.rowIndex, used.rowIndex, headerRow + 1);
  const end = Math.min(sel.rowIndex + sel.rowCount, used.rowIndex + used.rowCount);   // exclusive
  if (end <= start) return null;
  const count = Math.min(end - start, limit);
  return { rowIndex: start, rowCount: count, capped: end - start > limit };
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
