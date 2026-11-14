import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { etagOf, libFile, planFile } from "../db/static-file.mjs";

const stat = { size: 1000, mtimeMs: 1700000000000, mtime: new Date(1700000000000) };
const ETAG = '"1000-1700000000000"';

test("plain GET: 200 with validators and the whole file", () => {
  const p = planFile(stat, {});
  assert.equal(p.status, 200);
  assert.equal(p.headers["Content-Length"], "1000");
  assert.equal(p.headers.ETag, ETAG);
  assert.equal(p.headers["Last-Modified"], new Date(1700000000000).toUTCString());
  assert.equal(p.headers["Accept-Ranges"], "bytes");
  assert.equal(p.headers["Cache-Control"], "private, no-cache");
  assert.equal(p.start, 0);
  assert.equal(p.end, 999);
  assert.equal(p.body, true);
  assert.equal(etagOf(stat), ETAG);
});

test("If-None-Match hit: 304 without body or Content-Length", () => {
  const p = planFile(stat, { "if-none-match": ETAG });
  assert.equal(p.status, 304);
  assert.equal(p.body, false);
  assert.equal(p.headers["Content-Length"], undefined);
  assert.equal(p.headers.ETag, ETAG);
});

test("If-None-Match with a different size: 200", () => {
  const p = planFile({ ...stat, size: 1001 }, { "if-none-match": ETAG });
  assert.equal(p.status, 200);
});

test("If-Modified-Since: not older 304, older 200", () => {
  assert.equal(planFile(stat, { "if-modified-since": new Date(1700000000000).toUTCString() }).status, 304);
  assert.equal(planFile(stat, { "if-modified-since": new Date(1700000000000 + 5000).toUTCString() }).status, 304);
  assert.equal(planFile(stat, { "if-modified-since": new Date(1700000000000 - 5000).toUTCString() }).status, 200);
});

test("Range bytes=200-299: 206", () => {
  const p = planFile(stat, { range: "bytes=200-299" });
  assert.equal(p.status, 206);
  assert.equal(p.headers["Content-Range"], "bytes 200-299/1000");
  assert.equal(p.headers["Content-Length"], "100");
  assert.equal(p.start, 200);
  assert.equal(p.end, 299);
  assert.equal(p.body, true);
});

test("open-ended and suffix ranges", () => {
  const a = planFile(stat, { range: "bytes=900-" });
  assert.equal(a.status, 206);
  assert.equal(a.end, 999);
  const b = planFile(stat, { range: "bytes=-100" });
  assert.equal(b.status, 206);
  assert.equal(b.start, 900);
  assert.equal(b.end, 999);
});

test("Range past the end: 416", () => {
  const p = planFile(stat, { range: "bytes=999999999-" });
  assert.equal(p.status, 416);
  assert.equal(p.headers["Content-Range"], "bytes */1000");
  assert.equal(p.headers["Content-Length"], "0");
  assert.equal(p.body, false);
});

test("If-Range that does not match the ETag: whole file", () => {
  const p = planFile(stat, { range: "bytes=0-9", "if-range": '"other"' });
  assert.equal(p.status, 200);
  assert.equal(planFile(stat, { range: "bytes=0-9", "if-range": ETAG }).status, 206);
});

test("multiple ranges are ignored: whole file", () => {
  const p = planFile(stat, { range: "bytes=0-1,5-6" });
  assert.equal(p.status, 200);
  assert.equal(p.end, 999);
});

test("HEAD: 200 headers, no body", () => {
  const p = planFile(stat, {}, "HEAD");
  assert.equal(p.status, 200);
  assert.equal(p.headers["Content-Length"], "1000");
  assert.equal(p.body, false);
});

test("If-None-Match takes precedence over If-Modified-Since: an ETag mismatch is 200 even when the date is fresh", () => {
  const p = planFile(stat, { "if-none-match": '"other"', "if-modified-since": new Date(1800000000000).toUTCString() });
  assert.equal(p.status, 200);
  assert.equal(p.body, true);
});

test("reversed range bytes=5-2: the header is ignored, whole file", () => {
  const p = planFile(stat, { range: "bytes=5-2" });
  assert.equal(p.status, 200);
  assert.equal(p.start, 0);
  assert.equal(p.end, 999);
});

test("HEAD with a matching If-None-Match: 304 without body", () => {
  const p = planFile(stat, { "if-none-match": ETAG }, "HEAD");
  assert.equal(p.status, 304);
  assert.equal(p.body, false);
});

test("zero-length file: plain GET is 200 with Content-Length 0, any range is 416", () => {
  const empty = { size: 0, mtimeMs: 1700000000000 };
  const p = planFile(empty, {});
  assert.equal(p.status, 200);
  assert.equal(p.headers["Content-Length"], "0");
  assert.equal(p.body, false);
  for (const range of ["bytes=0-", "bytes=0-0", "bytes=-5", "bytes=10-20"]) {
    const r = planFile(empty, { range });
    assert.equal(r.status, 416, range);
    assert.equal(r.headers["Content-Range"], "bytes */0", range);
    assert.equal(r.body, false, range);
  }
});

test("libFile: serves .mjs/.js inside lib by rule, nothing else", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "libfile-"));
  try {
    fs.mkdirSync(path.join(dir, "lib", "xeokit"), { recursive: true });
    fs.mkdirSync(path.join(dir, "lib", "sub.js"));
    fs.writeFileSync(path.join(dir, "lib", "a.mjs"), "");
    fs.writeFileSync(path.join(dir, "lib", "xeokit", "x.min.es.js"), "");
    fs.writeFileSync(path.join(dir, "lib", "data.json"), "{}");
    fs.writeFileSync(path.join(dir, "secret.mjs"), "");
    assert.equal(libFile(dir, "/lib/a.mjs"), path.join(dir, "lib", "a.mjs"));
    assert.equal(libFile(dir, "/lib/xeokit/x.min.es.js"), path.join(dir, "lib", "xeokit", "x.min.es.js"));
    for (const r of ["/lib/data.json", "/lib/sub.js", "/lib/missing.mjs", "/lib/../secret.mjs",
      "/lib/..\\secret.mjs", "/lib//etc/x.js", "/lib/C:/x.js", "/libx/a.mjs"]) {
      assert.equal(libFile(dir, r), null, r);
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
