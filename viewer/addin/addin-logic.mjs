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
export function findRowIndexes(values, headerRow, picked) {
  const header = values[headerRow] || [];
  const found = new Set();
  for (const pick of picked) {
    const wanted = [];
    for (const [key, value] of Object.entries(pick)) {
      if (text(value) === "") continue;
      const c = canon(key);
      const index = header.findIndex((h) => canon(h) === c);
      if (index >= 0) wanted.push({ index, value: canon(value) });
    }
    if (!wanted.length) continue;
    values.forEach((row, r) => {
      if (r !== headerRow && wanted.every((w) => canon(row[w.index]) === w.value)) found.add(r);
    });
  }
  return [...found].sort((a, b) => a - b);
}

// Rows of the "Ayarlar" sheet -> the server address (B of the row whose A is "Sunucu"), or null.
export function readServerSetting(settingsRows) {
  for (const row of settingsRows || []) {
    if (canon(row[0]) === "SUNUCU") {
      const v = text(row[1]).trim();
      return v === "" ? null : v;
    }
  }
  return null;
}

// Which sheet rows to read for a selection: the selected rows that lie inside the used range, below the header row,
// at most `limit` of them.  sel/used: { rowIndex, rowCount } (absolute, 0-based).  null when nothing is left.
export function selectionWindow(sel, used, headerRow, limit) {
  const start = Math.max(sel.rowIndex, used.rowIndex, headerRow + 1);
  const end = Math.min(sel.rowIndex + sel.rowCount, used.rowIndex + used.rowCount);   // exclusive
  if (end <= start) return null;
  const count = Math.min(end - start, limit);
  return { rowIndex: start, rowCount: count, capped: end - start > limit };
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
