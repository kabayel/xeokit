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

// An object stands for a sheet row when every key cell of the row ({ attr, value }) whose attribute the object carries
// has the object's value (canon comparison).  An object carrying none of the row's attributes does not match.
export function objectMatchesRow(attrs, rowMatches, canonFn = canon) {
  const byName = canonAttrs(attrs, canonFn);
  let carried = 0;
  for (const { attr, value } of rowMatches) {
    const a = canonFn(attr);
    if (!byName.has(a)) continue;
    carried++;
    if (canonFn(byName.get(a)) !== canonFn(value)) return false;
  }
  return carried > 0;
}

// objects: [[id, attrs]] (attrs as in objectMatchesRow); rowMatches: Map(row -> [{ attr, value }]).  Returns the ids that
// match at least one row by objectMatchesRow; a row no object matches that way falls back to objects agreeing with any
// one of its key cells.
export function matchObjectsToRows(objects, rowMatches, canonFn = canon) {
  const rows = new Map();                            // row -> [{ attr, value }] in canon form, without repeats
  const byCell = new Map();                          // "attr\0value" -> Set(row)
  for (const [row, list] of rowMatches) {
    const seen = new Set(), cells = [];
    for (const m of list) {
      const attr = canonFn(m.attr), value = canonFn(m.value), k = attr + "\u0000" + value;
      if (!attr || !value || seen.has(k)) continue;
      seen.add(k);
      cells.push({ attr, value });
      if (!byCell.has(k)) byCell.set(k, new Set());
      byCell.get(k).add(row);
    }
    if (cells.length) rows.set(row, cells);
  }
  const attrNames = new Set([...rows.values()].flat().map((c) => c.attr));
  const strict = new Set(), loose = new Map(), matchedRows = new Set();   // loose: row -> ids agreeing with one cell
  for (const [id, attrs] of objects) {
    const byName = canonAttrs(attrs, canonFn);
    const candidates = new Set();
    for (const a of attrNames) {
      if (!byName.has(a)) continue;
      for (const row of byCell.get(a + "\u0000" + canonFn(byName.get(a))) || []) candidates.add(row);
    }
    for (const row of candidates) {
      if (objectMatchesRow(byName, rows.get(row), canonFn)) { strict.add(id); matchedRows.add(row); }   // canon is idempotent
      else { if (!loose.has(row)) loose.set(row, []); loose.get(row).push(id); }
    }
  }
  for (const [row, ids] of loose) if (!matchedRows.has(row)) for (const id of ids) strict.add(id);
  return [...strict];
}
