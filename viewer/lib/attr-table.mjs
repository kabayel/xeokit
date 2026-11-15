// Pure helpers of the attribute table dialog (browser + Node).  No imports: the caller passes canon / parseNumber in.

const LC = "tr";                                           // locale of the precomputed lowercase copy

/**
 * Value matrix of the loaded components.
 * objects: [{ id, attrs: { name: value } }]   fields: [{ key, label }]   canonFn: attribute-name canon (addin-logic canon)
 * -> { columns: label[], rows: [{ id, cells: string[], lc: string[] }] }
 * cell = the value of the attribute whose canon equals canon(field.key) ("" when missing); objects without any attribute
 * are skipped.  `lc` is a HIDDEN helper field: the cells lowercased once (Turkish locale) so filterRows does not lowercase
 * ~70 000 x columns strings on every keystroke.  Consumers must not depend on it; filterRows falls back when it is absent.
 */
export function buildRows(objects, fields, canonFn) {
  const wanted = fields.map((f) => canonFn(f.key));
  const canonCache = new Map();                           // attribute name -> canon (names repeat across objects)
  const canonOf = (k) => { let c = canonCache.get(k); if (c === undefined) { c = canonFn(k); canonCache.set(k, c); } return c; };
  const rows = [];
  for (const { id, attrs } of objects) {
    if (!attrs) continue;
    let any = false;
    const cells = new Array(wanted.length).fill("");
    const found = new Array(wanted.length).fill(false);
    for (const k in attrs) {
      any = true;
      const c = canonOf(k);
      for (let i = 0; i < wanted.length; i++) {
        if (!found[i] && c === wanted[i]) { found[i] = true; const v = attrs[k]; cells[i] = v == null ? "" : String(v); }
      }
    }
    if (!any) continue;
    rows.push({ id, cells, lc: cells.map((s) => s.toLocaleLowerCase(LC)) });
  }
  return { columns: fields.map((f) => f.label), rows };
}

/** AND of case-insensitive (Turkish) substring matches per column; empty filters are ignored.  Returns a new array. */
export function filterRows(rows, filters, locale = LC) {
  const active = [];
  filters.forEach((f, i) => { if (f) active.push([i, String(f).toLocaleLowerCase(locale)]); });
  if (!active.length) return rows.slice();
  return rows.filter((r) => {
    const lc = locale === LC ? r.lc : null;
    for (const [i, needle] of active) {
      const hay = lc ? lc[i] : String(r.cells[i] ?? "").toLocaleLowerCase(locale);
      if (hay === undefined || !hay.includes(needle)) return false;
    }
    return true;
  });
}

const collator = new Intl.Collator("tr", { numeric: true });

/**
 * Sorted copy.  column: index.  Numeric when every non-empty value parses with parseNumberFn (-> number | null), else text
 * (localeCompare "tr", numeric).  Empty values last in both directions; stable.
 */
export function sortRows(rows, column, dir, parseNumberFn) {
  const sign = dir === "desc" ? -1 : 1;
  const full = [], empty = [];
  for (const r of rows) {
    const v = r.cells[column];
    (v === "" || v == null ? empty : full).push(r);
  }
  let numbers = true;
  const nums = new Array(full.length);
  for (let i = 0; i < full.length; i++) {
    const n = parseNumberFn(full[i].cells[column]);
    if (n === null || n === undefined || Number.isNaN(n)) { numbers = false; break; }
    nums[i] = n;
  }
  const idx = full.map((_, i) => i);
  idx.sort(numbers
    ? (a, b) => sign * (nums[a] - nums[b]) || a - b      // a - b keeps equal values in input order (stable in both directions)
    : (a, b) => sign * collator.compare(full[a].cells[column], full[b].cells[column]) || a - b);
  const out = idx.map((i) => full[i]);
  for (const r of empty) out.push(r);
  return out;
}

/** Rows to render for a fixed-row-height virtual list: [start, end) including `overscan` rows each side.  A scrollTop
 *  past the end (the rows shrank under a filter before the browser clamped the scroll) is taken as the last page. */
export function visibleWindow(scrollTop, viewportHeight, rowHeight, total, overscan = 10) {
  scrollTop = Math.max(0, Math.min(scrollTop, total * rowHeight - viewportHeight));
  const end = Math.min(total, Math.ceil((scrollTop + viewportHeight) / rowHeight) + overscan);
  const start = Math.min(Math.max(0, Math.floor(scrollTop / rowHeight) - overscan), Math.max(0, end));
  return { start, end: Math.max(start, end) };
}
