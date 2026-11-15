import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { buildIndexAsync, readXktMetaAsync, readXktMeta, canon, buildIndex, indexUpToDate, find, findResponse, loadIndex, saveIndex, failedCount, queryIndexValues } from "../db/xkt-index.mjs";

let dir;
before(() => { dir = fs.mkdtempSync(path.join(os.tmpdir(), "xkt-")); });
after(() => { fs.rmSync(dir, { recursive: true, force: true }); });

/** Writes a minimal .xkt: version, element count, size table and the zlib-compressed metadata element. */
function writeXkt(file, meta) {
  const body = zlib.deflateSync(JSON.stringify(meta));
  const head = Buffer.alloc(12);
  head.writeUInt32LE(0x8000000c, 0);
  head.writeUInt32LE(1, 4);
  head.writeUInt32LE(body.length, 8);
  fs.writeFileSync(file, Buffer.concat([head, body]));
}

const metaFor = (props) => ({
  propertySets: [{ id: "ps0", name: "Props", type: "", properties: Object.entries(props).map(([name, value]) => ({ name, value, type: "" })) }],
  metaObjects: [{ id: "o0", name: "root", type: "Group" }, { id: "o1", name: "pipe", type: "Pipe", parent: "o0", propertySetIds: ["ps0"] }],
});

test("readXktMeta returns the embedded metadata", () => {
  const file = path.join(dir, "a.xkt");
  writeXkt(file, metaFor({ UID: "AB-12" }));
  const meta = readXktMeta(file);
  assert.equal(meta.metaObjects.length, 2);
  assert.equal(meta.propertySets[0].id, "ps0");
});

test("buildIndex maps canon values to file ids for key attributes only", () => {
  const full = path.join(dir, "x1.xkt");
  writeXkt(full, metaFor({ UID: "AB-12", Weight: "5" }));
  const index = buildIndex({ files: [{ id: "x1", full, mtime: 1 }], keyAttributes: ["UID"] });
  assert.deepEqual(index.keys.UID.AB12, ["x1"]);
  assert.equal(index.keys.WEIGHT, undefined);
  assert.equal(index.keys.Weight, undefined);
  assert.equal(index.labels.UID, "UID");
  assert.deepEqual(index.files, { x1: { mtime: 1 } });
});

test("buildIndex reuses previous entries with the same mtime", () => {
  const f1 = path.join(dir, "r1.xkt");
  const f2 = path.join(dir, "r2.xkt");
  writeXkt(f1, metaFor({ UID: "R-1" }));
  writeXkt(f2, metaFor({ UID: "R-2" }));
  const files = [{ id: "r1", full: f1, mtime: 5 }, { id: "r2", full: f2, mtime: 6 }];
  const previous = buildIndex({ files, keyAttributes: ["UID"] });
  fs.rmSync(f2);
  const next = buildIndex({ files, keyAttributes: ["UID"], previous });
  assert.deepEqual(next.keys.UID.R2, ["r2"]);
  assert.deepEqual(next.keys.UID.R1, ["r1"]);
  // a dropped file disappears from files and keys
  const dropped = buildIndex({ files: [files[0]], keyAttributes: ["UID"], previous });
  assert.equal(dropped.keys.UID.R2, undefined);
  assert.deepEqual(Object.keys(dropped.files), ["r1"]);
  // a changed mtime forces a re-read; the file is gone, so it is recorded as failed (read again when it changes)
  const changed = buildIndex({ files: [{ ...files[1], mtime: 7 }], keyAttributes: ["UID"], previous });
  assert.deepEqual(changed.files, { r2: { mtime: 7, failed: true } });
  assert.deepEqual(changed.keys, {});
  // different key attributes ignore previous entirely
  const other = buildIndex({ files, keyAttributes: ["UID", "Weight"], previous });
  assert.deepEqual(other.files, { r1: { mtime: 5 }, r2: { mtime: 6, failed: true } });   // r2 was removed from disk
  assert.equal(other.keys.UID.R2, undefined);
});

test("buildIndex records an unreadable file and does not read it again until its mtime changes", () => {
  const full = path.join(dir, "bad.xkt");
  fs.writeFileSync(full, Buffer.from([1, 2, 3]));                       // not an .xkt
  const first = buildIndex({ files: [{ id: "b1", full, mtime: 3 }], keyAttributes: ["UID"] });
  assert.deepEqual(first.files, { b1: { mtime: 3, failed: true } });
  assert.deepEqual(first.keys, {});
  writeXkt(full, metaFor({ UID: "B-1" }));                               // now readable, but the mtime given is the same
  const same = buildIndex({ files: [{ id: "b1", full, mtime: 3 }], keyAttributes: ["UID"], previous: first });
  assert.deepEqual(same.files, { b1: { mtime: 3, failed: true } });     // not read again
  assert.deepEqual(same.keys, {});
  const touched = buildIndex({ files: [{ id: "b1", full, mtime: 4 }], keyAttributes: ["UID"], previous: same });
  assert.deepEqual(touched.files, { b1: { mtime: 4 } });
  assert.deepEqual(touched.keys.UID.B1, ["b1"]);
});

test("indexUpToDate: same key list and same { id, mtime } set, failed files included", () => {
  const index = { keyAttributes: ["UID"], files: { a: { mtime: 1 }, b: { mtime: 2, failed: true } }, keys: {} };
  const files = [{ id: "a", mtime: 1 }, { id: "b", mtime: 2 }];
  assert.equal(indexUpToDate(index, files, ["UID"]), true);
  assert.equal(indexUpToDate(index, files, ["UID", "Name"]), false);         // key list changed
  assert.equal(indexUpToDate(index, [files[0]], ["UID"]), false);            // file removed
  assert.equal(indexUpToDate(index, [files[0], { id: "b", mtime: 3 }], ["UID"]), false);   // touched
  assert.equal(indexUpToDate(index, [...files, { id: "c", mtime: 1 }], ["UID"]), false);   // new
  assert.equal(indexUpToDate(null, files, ["UID"]), false);
});

test("find matches rows by canon header and canon value, numbers included", () => {
  const full = path.join(dir, "f1.xkt");
  writeXkt(full, metaFor({ UID: "12345", Weight: "5" }));
  const index = buildIndex({ files: [{ id: "f1", full, mtime: 1 }], keyAttributes: ["UID"] });
  const hit = find(index, [{ uid: 12345 }]);
  assert.equal(hit.files[0].id, "f1");
  assert.deepEqual(hit.files[0].matches, [{ row: 0, attr: "UID", value: "12345" }]);
  assert.deepEqual(hit.unmatched, []);
  const miss = find(index, [{ Weight: "5" }]);
  assert.deepEqual(miss.ignored, ["Weight"]);
  assert.deepEqual(miss.files, []);
});

test("find looks a value up under every key attribute, not only the header's", () => {
  const full = path.join(dir, "v1.xkt");
  writeXkt(full, metaFor({ Spool: "L-U1", UID: "X9" }));
  const index = buildIndex({ files: [{ id: "v1", full, mtime: 1 }], keyAttributes: ["UID", "Spool"] });
  const hit = find(index, [{ UID: "L-U1" }]);
  assert.equal(hit.files.length, 1);
  assert.deepEqual(hit.files[0].matches, [{ row: 0, attr: "Spool", value: "L-U1" }]);
  assert.deepEqual(hit.unmatched, []);
});

test("buildIndexAsync builds the same index as buildIndex", async () => {
  const full = path.join(dir, "a1.xkt");
  writeXkt(full, metaFor({ UID: "Q1" }));
  const files = [{ id: "a1", full, mtime: 3 }];
  const sync = buildIndex({ files, keyAttributes: ["UID"] });
  const built = await buildIndexAsync({ files, keyAttributes: ["UID"] }, { yieldEvery: 1 });
  assert.deepEqual({ ...built, builtAt: 0 }, { ...sync, builtAt: 0 });
});

test("buildIndexAsync reads asynchronously, pauses on demand and checkpoints partial progress", async () => {
  const files = [1, 2, 3].map((i) => {
    const full = path.join(dir, `b${i}.xkt`);
    writeXkt(full, metaFor({ UID: "B" + i }));
    return { id: "b" + i, full, mtime: i };
  });
  assert.deepEqual(await readXktMetaAsync(files[0].full), readXktMeta(files[0].full));
  const checkpoints = [];
  let pauses = 0;
  const built = await buildIndexAsync({ files, keyAttributes: ["UID"] }, {
    checkpointEvery: 2, checkpoint: (partial, n) => checkpoints.push([n, Object.keys(partial.files).length]),
    pauseWhile: () => pauses++ < 1,
  });
  assert.deepEqual(checkpoints, [[2, 2]]);
  assert.ok(pauses >= 2, "pauseWhile is polled until it clears");
  assert.deepEqual(Object.keys(built.files).sort(), ["b1", "b2", "b3"]);
  // resuming from a checkpoint reads only the rest
  const partial = buildIndex({ files: files.slice(0, 2), keyAttributes: ["UID"] });
  fs.rmSync(files[0].full); fs.rmSync(files[1].full);          // unreadable now, but carried over from the checkpoint
  const resumed = await buildIndexAsync({ files, keyAttributes: ["UID"], previous: partial });
  assert.deepEqual(Object.keys(resumed.keys.UID).sort(), ["B1", "B2", "B3"]);
});

test("find reports unmatched values", () => {
  const full = path.join(dir, "u1.xkt");
  writeXkt(full, metaFor({ UID: "A1" }));
  const index = buildIndex({ files: [{ id: "u1", full, mtime: 1 }], keyAttributes: ["UID"] });
  const res = find(index, [{ UID: "A1" }, { UID: "ZZ" }, { UID: "" }]);
  assert.equal(res.files.length, 1);
  assert.deepEqual(res.unmatched, [{ row: 1, attr: "UID", value: "ZZ" }]);
});

test("loadIndex returns null for a missing or corrupt file", () => {
  assert.equal(loadIndex(path.join(dir, "nope.json")), null);
  const bad = path.join(dir, "bad.json");
  fs.writeFileSync(bad, "{ not json");
  assert.equal(loadIndex(bad), null);
  const good = path.join(dir, "good.json");
  const idx = { builtAt: "t", keyAttributes: [], files: {}, keys: {}, labels: {} };
  saveIndex(good, idx);
  assert.deepEqual(loadIndex(good), idx);
});

test("findResponse adds the tree-item shape to each file and drops files unknown to fileInfo", () => {
  const index = {
    builtAt: "2026-01-01T00:00:00.000Z", keyAttributes: ["UID"],
    files: { x1: { mtime: 1 }, x2: { mtime: 2 } },
    keys: { UID: { A1: ["x1"], B2: ["x2"] } }, labels: { UID: "UID" },
  };
  const info = { x1: { file: "one.xkt", name: "one", bytes: 10, path: "P/one.xkt" } };
  const res = findResponse(index, [{ UID: "a1" }, { UID: "b2" }, { UID: "zz" }, { Other: 1 }], (id) => info[id] ?? null);
  assert.equal(res.builtAt, index.builtAt);
  assert.deepEqual(res.files, [{ id: "x1", file: "one.xkt", name: "one", bytes: 10, path: "P/one.xkt", matches: [{ row: 0, attr: "UID", value: "a1" }] }]);
  assert.deepEqual(res.unmatched, [{ row: 2, attr: "UID", value: "zz" }]);
  assert.deepEqual(res.ignored, ["Other"]);
});

test("failedCount counts the files that could not be read", () => {
  const good = path.join(dir, "fc-good.xkt"), bad = path.join(dir, "fc-bad.xkt");
  writeXkt(good, metaFor({ UID: "AB-12" }));
  fs.writeFileSync(bad, Buffer.from([1, 2, 3]));
  const stat = (f) => fs.statSync(f).mtimeMs;
  const built = buildIndex({ files: [{ id: "g", full: good, mtime: stat(good) }, { id: "b", full: bad, mtime: stat(bad) }], keyAttributes: ["UID"] });
  assert.equal(failedCount(built), 1);
  assert.equal(failedCount(buildIndex({ files: [], keyAttributes: ["UID"] })), 0);
  assert.equal(failedCount(null), 0);
});

test("a corrupt element count or size that runs past the end of the file throws Truncated and the build marks it failed", async () => {
  const counts = path.join(dir, "huge-count.xkt"), size = path.join(dir, "huge-size.xkt");
  const a = Buffer.alloc(12); a.writeUInt32LE(0x8000000c, 0); a.writeUInt32LE(0x7fffffff, 4); fs.writeFileSync(counts, a);
  const b = Buffer.alloc(12); b.writeUInt32LE(0x8000000c, 0); b.writeUInt32LE(1, 4); b.writeUInt32LE(0xfffffff0, 8); fs.writeFileSync(size, b);
  for (const f of [counts, size]) {
    assert.throws(() => readXktMeta(f), /Truncated/);
    await assert.rejects(readXktMetaAsync(f), /Truncated/);
  }
  const files = [{ id: "c1", full: counts, mtime: 1 }, { id: "c2", full: size, mtime: 1 }];
  assert.equal(failedCount(buildIndex({ files, keyAttributes: ["UID"] })), 2);
  assert.equal(failedCount(await buildIndexAsync({ files, keyAttributes: ["UID"] })), 2);
});

// ---- queryIndexValues: the paged value list of the Dizin tab ----
const qIndex = {
  builtAt: "t",
  keyAttributes: ["UID", "CWA"],
  files: {},
  keys: {
    UID: { G0A7111: ["a", "b"], G0A7122: ["a"], ZZ9: ["gone"], B1: ["b"] },
    CWA: { X1: ["a"] },
  },
  labels: { UID: "Unique ID", CWA: "CWA" },
};
const qInfo = (id) => (id === "gone" ? null : { name: "m" + id, path: "dir/" + id + ".xkt" });

test("queryIndexValues: substring over the canon values, sorted, files resolved", () => {
  const r = queryIndexValues(qIndex, { attr: "UID", q: "g0a711" }, qInfo);
  assert.equal(r.attr, "Unique ID");
  assert.equal(r.total, 1);
  assert.deepEqual(r.rows, [{ value: "G0A7111", count: 2, files: [{ id: "a", name: "ma", path: "dir/a.xkt" }, { id: "b", name: "mb", path: "dir/b.xkt" }] }]);
});

test("queryIndexValues: canon q (punctuation, case) finds the value; empty q lists all; unknown files dropped", () => {
  assert.equal(queryIndexValues(qIndex, { attr: "UID", q: "g0-a71" }, qInfo).rows[0].value, "G0A7111");
  const all = queryIndexValues(qIndex, { attr: "UID" }, qInfo);
  assert.deepEqual(all.rows.map((x) => x.value), ["B1", "G0A7111", "G0A7122"]);
  assert.equal(all.total, 3, "a value only in unknown files is dropped");
});

test("queryIndexValues: exact, attr by label or canon key, offset/limit paging with total", () => {
  assert.deepEqual(queryIndexValues(qIndex, { attr: "unique id", q: "g0a7111", exact: true }, qInfo).rows.map((x) => x.value), ["G0A7111"]);
  assert.equal(queryIndexValues(qIndex, { attr: "UID", q: "g0a711", exact: true }, qInfo).total, 0);
  const p = queryIndexValues(qIndex, { attr: "UID", offset: 1, limit: 1 }, qInfo);
  assert.equal(p.total, 3);
  assert.equal(p.offset, 1);
  assert.deepEqual(p.rows.map((x) => x.value), ["G0A7111"]);
});

test("queryIndexValues: unknown attr throws status 400; limit is clamped 1..500", () => {
  assert.throws(() => queryIndexValues(qIndex, { attr: "nope" }, qInfo), (e) => e.status === 400);
  assert.throws(() => queryIndexValues(qIndex, {}, qInfo), (e) => e.status === 400);
  const big = { ...qIndex, keys: { UID: Object.fromEntries(Array.from({ length: 700 }, (_, i) => ["V" + String(i).padStart(4, "0"), ["a"]])) } };
  assert.equal(queryIndexValues(big, { attr: "UID", limit: 9999 }, qInfo).rows.length, 500);
  assert.equal(queryIndexValues(big, { attr: "UID", limit: 0 }, qInfo).rows.length, 1);
  assert.equal(queryIndexValues(big, { attr: "UID", limit: -5 }, qInfo).rows.length, 1);
});
