// Attribute index over the metadata embedded in .xkt files: which model files contain a given attribute value.
// Only the .xkt header and element 0 (zlib-compressed JSON metadata) are read; the geometry is never loaded.
import fs from "node:fs";
import zlib from "node:zlib";

/** Attribute names and values compare as letters and digits only, upper-cased (same rule as viewer/index.html). */
export const canon = (s) => String(s ?? "").toUpperCase().replace(/[^\p{L}\p{N}]+/gu, "");

/** Reads `{ propertySets, metaObjects }` from the first element of an .xkt file. */
export function readXktMeta(file) {
  const fd = fs.openSync(file, "r");
  try {
    const head = Buffer.alloc(8);
    if (fs.readSync(fd, head, 0, 8, 0) < 8) throw new Error("Not an .xkt file: " + file);
    const n = head.readUInt32LE(4);
    if (n < 1) throw new Error("No elements in .xkt file: " + file);
    const sizes = Buffer.alloc(4 * n);
    if (fs.readSync(fd, sizes, 0, sizes.length, 8) < sizes.length) throw new Error("Truncated .xkt file: " + file);
    const size = sizes.readUInt32LE(0);
    const body = Buffer.alloc(size);
    if (fs.readSync(fd, body, 0, size, 8 + 4 * n) < size) throw new Error("Truncated .xkt file: " + file);
    return JSON.parse(zlib.inflateSync(body).toString("utf8"));
  } finally {
    fs.closeSync(fd);
  }
}

/** Collects [canonAttr, canonValue, displayName] of the key attributes from the property sets the objects use. */
function keyPairs(meta, wanted) {
  const used = new Set();
  for (const o of meta.metaObjects || []) for (const id of o.propertySetIds || []) used.add(id);
  const pairs = [];
  for (const ps of meta.propertySets || []) {
    if (!used.has(ps.id)) continue;
    for (const p of ps.properties || []) {
      const attr = canon(p.name);
      const value = canon(p.value);
      if (wanted.has(attr) && value) pairs.push([attr, value, String(p.name)]);
    }
  }
  return pairs;
}

const sameList = (a, b) => Array.isArray(a) && a.length === b.length && a.every((v, i) => v === b[i]);

/**
 * Builds the index for `files` ([{ id, full, mtime }]). A file whose id and mtime match `previous` is not re-read;
 * `previous` is ignored when the key attributes differ. An unreadable file is recorded as `{ mtime, failed: true }`
 * with no keys, so it is read again only when its mtime changes; one warning line per build counts them.
 */
/** The build in steps, so a synchronous (buildIndex) and a yielding (buildIndexAsync) driver share one implementation. */
function startBuild({ files, keyAttributes, previous }) {
  const wanted = new Set(keyAttributes.map(canon));
  const reuse = previous && sameList(previous.keyAttributes, keyAttributes) ? previous : null;
  const index = { builtAt: new Date().toISOString(), keyAttributes: [...keyAttributes], files: {}, keys: {}, labels: {} };
  const carried = new Map();   // id -> [canonAttr, canonValue][] taken over from the previous index
  const failed = new Set();    // ids that could not be read (now, or before with the same mtime)
  if (reuse) {
    for (const f of files) {
      const old = reuse.files?.[f.id];
      if (old?.mtime !== f.mtime) continue;
      if (old.failed) failed.add(f.id); else carried.set(f.id, []);
    }
    for (const [attr, values] of Object.entries(reuse.keys || {}))
      for (const [value, ids] of Object.entries(values))
        for (const id of ids) carried.get(id)?.push([attr, value]);
    Object.assign(index.labels, reuse.labels);
  }
  const addFile = (f) => {
    let pairs;
    if (failed.has(f.id)) {
      index.files[f.id] = { mtime: f.mtime, failed: true };
      return;
    }
    if (carried.has(f.id)) {
      pairs = carried.get(f.id);
    } else {
      try { pairs = keyPairs(readXktMeta(f.full), wanted); }
      catch { failed.add(f.id); index.files[f.id] = { mtime: f.mtime, failed: true }; return; }
      for (const [attr, , label] of pairs) index.labels[attr] ??= label;
    }
    index.files[f.id] = { mtime: f.mtime };
    for (const [attr, value] of pairs) {
      const ids = ((index.keys[attr] ??= {})[value] ??= []);
      if (!ids.includes(f.id)) ids.push(f.id);
    }
  };
  const finish = () => {
    if (failed.size) console.warn(`attribute index: ${failed.size} unreadable .xkt file(s) skipped (read again when changed)`);
    // stable layout: attributes in keyAttributes order, labels only for attributes that still have entries
    const keys = {}, labels = {};
    for (const attr of wanted) if (index.keys[attr]) { keys[attr] = index.keys[attr]; labels[attr] = index.labels[attr]; }
    return { ...index, keys, labels };
  };
  return { addFile, finish };
}
export function buildIndex(options) {
  const b = startBuild(options);
  for (const f of options.files) b.addFile(f);
  return b.finish();
}
/** The same build, yielding to the event loop every `yieldEvery` files so a server keeps answering requests while
 *  thousands of .xkt files are opened for the first time (a shared host may need minutes for that). */
export async function buildIndexAsync(options, { yieldEvery = 20 } = {}) {
  const b = startBuild(options);
  let n = 0;
  for (const f of options.files) {
    b.addFile(f);
    if (++n % yieldEvery === 0) await new Promise((resolve) => setImmediate(resolve));
  }
  return b.finish();
}

/**
 * True when `index` was built for exactly these key attributes and these files (same ids, same mtimes): a new build
 * would give the same result, so it can be skipped.
 */
export function indexUpToDate(index, files, keyAttributes) {
  if (!index || !index.files || !sameList(index.keyAttributes, keyAttributes)) return false;
  if (Object.keys(index.files).length !== files.length) return false;
  return files.every((f) => index.files[f.id]?.mtime === f.mtime);
}

/**
 * Looks the cells of `rows` (objects keyed by column header) up in the index. Columns that are not key attributes
 * are listed in `ignored`; empty cells are skipped; values found in no model are `unmatched`.
 */
export function find(index, rows) {
  const spelled = new Map((index.keyAttributes || []).map((k) => [canon(k), k]));
  const known = new Set([...Object.keys(index.keys), ...spelled.keys()]);
  const byFile = new Map();
  const unmatched = [];
  const ignored = [];
  rows.forEach((r, row) => {
    for (const [header, cell] of Object.entries(r)) {
      const attr = canon(header);
      if (!known.has(attr)) {
        if (!ignored.includes(header)) ignored.push(header);
        continue;
      }
      const value = cell == null ? "" : String(cell);
      if (!canon(value)) continue;
      const label = index.labels?.[attr] ?? spelled.get(attr) ?? header;
      // The value is looked up under every key attribute, not only the header's: a spool id sits on welds as
      // ISOKEY-Unique and on their pipes under other names, and the viewer matches by value too.
      let found = false;
      for (const [where, byValue] of Object.entries(index.keys)) {
        const ids = byValue[canon(value)];
        if (!ids?.length) continue;
        found = true;
        const name = index.labels?.[where] ?? spelled.get(where) ?? where;
        for (const id of ids) {
          if (!byFile.has(id)) byFile.set(id, []);
          byFile.get(id).push({ row, attr: name, value });
        }
      }
      if (!found) unmatched.push({ row, attr: label, value });
    }
  });
  return { files: [...byFile].map(([id, matches]) => ({ id, matches })), unmatched, ignored };
}

/** Reads a saved index; null when the file is missing or unreadable. */
export function loadIndex(file) {
  try {
    const index = JSON.parse(fs.readFileSync(file, "utf8"));
    return index && typeof index === "object" && index.keys && index.files ? index : null;
  } catch {
    return null;
  }
}

export function saveIndex(file, index) {
  fs.writeFileSync(file, JSON.stringify(index));
}

/**
 * The `api/find` response: `find()` result with every file carrying the tree-item shape `{ id, file, name, bytes, path }`
 * from `fileInfo(id)`. Files `fileInfo` does not know (no longer on disk) are dropped.
 */
export function findResponse(index, rows, fileInfo) {
  const { files, unmatched, ignored } = find(index, rows);
  const known = [];
  for (const f of files) {
    const info = fileInfo(f.id);
    if (info) known.push({ id: f.id, file: info.file, name: info.name, bytes: info.bytes, path: info.path, matches: f.matches });
  }
  return { files: known, unmatched, ignored, builtAt: index.builtAt };
}
