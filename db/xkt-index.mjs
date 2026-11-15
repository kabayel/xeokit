// Attribute index over the metadata embedded in .xkt files: which model files contain a given attribute value.
// Only the .xkt header and element 0 (zlib-compressed JSON metadata) are read; the geometry is never loaded.
import fs from "node:fs";
import zlib from "node:zlib";

/** Attribute names and values compare as letters and digits only, upper-cased (same rule as viewer/index.html). */
export const canon = (s) => String(s ?? "").toUpperCase().replace(/[^\p{L}\p{N}]+/gu, "");

/** Reads `{ propertySets, metaObjects }` from the first element of an .xkt file. */
/** readXktMeta without blocking the event loop: a server keeps answering while thousands of files are opened. */
export async function readXktMetaAsync(file) {
  const fh = await fs.promises.open(file, "r");
  try {
    const head = Buffer.alloc(8);
    if ((await fh.read(head, 0, 8, 0)).bytesRead < 8) throw new Error("Not an .xkt file: " + file);
    const n = head.readUInt32LE(4);
    if (n < 1) throw new Error("No elements in .xkt file: " + file);
    if (8 + 4 * n > (await fh.stat()).size) throw new Error("Truncated .xkt file: " + file);   // a corrupt count must not size a buffer
    const sizes = Buffer.alloc(4 * n);
    if ((await fh.read(sizes, 0, sizes.length, 8)).bytesRead < sizes.length) throw new Error("Truncated .xkt file: " + file);
    const size = sizes.readUInt32LE(0);
    if (8 + 4 * n + size > (await fh.stat()).size) throw new Error("Truncated .xkt file: " + file);
    const body = Buffer.alloc(size);
    if ((await fh.read(body, 0, size, 8 + 4 * n)).bytesRead < size) throw new Error("Truncated .xkt file: " + file);
    const text = await new Promise((resolve, reject) => zlib.inflate(body, (e, out) => (e ? reject(e) : resolve(out))));
    return JSON.parse(text.toString("utf8"));
  } finally {
    await fh.close();
  }
}
export function readXktMeta(file) {
  const fd = fs.openSync(file, "r");
  try {
    const head = Buffer.alloc(8);
    if (fs.readSync(fd, head, 0, 8, 0) < 8) throw new Error("Not an .xkt file: " + file);
    const n = head.readUInt32LE(4);
    if (n < 1) throw new Error("No elements in .xkt file: " + file);
    if (8 + 4 * n > fs.fstatSync(fd).size) throw new Error("Truncated .xkt file: " + file);
    const sizes = Buffer.alloc(4 * n);
    if (fs.readSync(fd, sizes, 0, sizes.length, 8) < sizes.length) throw new Error("Truncated .xkt file: " + file);
    const size = sizes.readUInt32LE(0);
    if (8 + 4 * n + size > fs.fstatSync(fd).size) throw new Error("Truncated .xkt file: " + file);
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
  const needsRead = (f) => !failed.has(f.id) && !carried.has(f.id);
  // meta: undefined = read the file here (synchronously); null = the file could not be read; else its metadata
  const addFile = (f, meta) => {
    let pairs;
    if (failed.has(f.id)) {
      index.files[f.id] = { mtime: f.mtime, failed: true };
      return;
    }
    if (carried.has(f.id)) {
      pairs = carried.get(f.id);
    } else {
      try {
        if (meta === undefined) meta = readXktMeta(f.full);
        if (meta === null) throw new Error("unreadable");
        pairs = keyPairs(meta, wanted);
      } catch { failed.add(f.id); index.files[f.id] = { mtime: f.mtime, failed: true }; return; }
      for (const [attr, , label] of pairs) index.labels[attr] ??= label;
    }
    index.files[f.id] = { mtime: f.mtime };
    for (const [attr, value] of pairs) {
      const ids = ((index.keys[attr] ??= {})[value] ??= []);
      if (!ids.includes(f.id)) ids.push(f.id);
    }
  };
  const finish = ({ quiet = false } = {}) => {
    if (failed.size && !quiet) console.warn(`attribute index: ${failed.size} unreadable .xkt file(s) skipped (read again when changed)`);
    // stable layout: attributes in keyAttributes order, labels only for attributes that still have entries
    const keys = {}, labels = {};
    for (const attr of wanted) if (index.keys[attr]) { keys[attr] = index.keys[attr]; labels[attr] = index.labels[attr]; }
    return { ...index, keys, labels };
  };
  return { addFile, needsRead, finish, snapshot: () => finish({ quiet: true }) };
}
export function buildIndex(options) {
  const b = startBuild(options);
  for (const f of options.files) b.addFile(f);
  return b.finish();
}
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
/** The same build for a running server: files are read asynchronously, the loop yields after every file, waits
 *  while `pauseWhile()` is true (models are being downloaded), and hands a partial index to `checkpoint(partial, n)`
 *  every `checkpointEvery` files so an interrupted build (process recycled) resumes from what was saved: the next
 *  build carries the files already read over from `previous` and reads only the rest. */
export async function buildIndexAsync(options, { pauseWhile = null, checkpoint = null, checkpointEvery = 250 } = {}) {
  const b = startBuild(options);
  let n = 0;
  for (const f of options.files) {
    if (b.needsRead(f)) {
      while (pauseWhile && pauseWhile()) await sleep(500);
      let meta = null;
      try { meta = await readXktMetaAsync(f.full); } catch { meta = null; }
      b.addFile(f, meta);
    } else {
      b.addFile(f);
    }
    n++;
    if (checkpoint && n % checkpointEvery === 0 && n < options.files.length) {
      try { checkpoint(b.snapshot(), n); } catch { /* a failed checkpoint only costs resume time */ }
    }
    await new Promise((resolve) => setImmediate(resolve));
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

/** Number of files in `index` that could not be read (recorded as failed). */
export function failedCount(index) {
  return Object.values(index?.files || {}).filter((f) => f.failed === true).length;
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

/**
 * One page of the values stored under a key attribute (the "Dizin" tab). `attr` is a label or canon key of the index;
 * `q` (canon-folded) filters by substring, or equality with `exact`. Values are in canon form, sorted; `files` carries
 * `{ id, name, path }` from `fileInfo(id)`, files it does not know (gone from disk) are dropped from the rows.
 */
export function queryIndexValues(index, { attr, q = "", exact = false, offset = 0, limit = 100 } = {}, fileInfo) {
  const want = canon(attr);
  let key = want && Object.hasOwn(index.keys, want) ? want : null;
  if (!key) key = Object.keys(index.labels || {}).find((k) => canon(index.labels[k]) === want) ?? null;
  if (!key && want) {
    const spelled = (index.keyAttributes || []).find((k) => canon(k) === want);
    if (spelled) key = canon(spelled);
  }
  if (!key) throw Object.assign(new Error("bilinmeyen öznitelik"), { status: 400 });
  const label = index.labels?.[key] ?? (index.keyAttributes || []).find((k) => canon(k) === key) ?? key;
  const needle = canon(q);
  const rows = [];
  for (const [value, ids] of Object.entries(index.keys[key] || {})) {
    if (needle && (exact ? value !== needle : !value.includes(needle))) continue;
    const files = [];
    for (const id of ids) {
      const info = fileInfo(id);
      if (info) files.push({ id, name: info.name, path: info.path });
    }
    if (files.length) rows.push({ value, count: files.length, files });
  }
  rows.sort((a, b) => a.value.localeCompare(b.value));
  const off = Math.max(0, Math.trunc(Number(offset)) || 0);
  const n = Math.trunc(Number(limit));
  const lim = Number.isFinite(n) ? Math.min(500, Math.max(1, n)) : 100;
  return { attr: label, total: rows.length, offset: off, rows: rows.slice(off, off + lim) };
}
