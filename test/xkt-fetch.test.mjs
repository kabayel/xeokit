import { test } from "node:test";
import assert from "node:assert/strict";
import { fetchXkt } from "../viewer/lib/xkt-fetch.mjs";

// A fake fetch driven by a script of responses: { status, headers, chunks, failAfter }.
// failAfter: n makes the body stream throw after n chunks have been delivered.
function fakeFetch(script) {
  const requests = [];
  const fn = async (url, init = {}) => {
    const headers = Object.fromEntries(Object.entries(init.headers || {}).map(([k, v]) => [k.toLowerCase(), v]));
    requests.push({ url, headers });
    const step = script[requests.length - 1];
    if (!step) throw new Error("unexpected request " + requests.length);
    const chunks = (step.chunks || []).map((c) => Uint8Array.from(c));
    let i = 0;
    const body = new ReadableStream({
      pull(controller) {
        if (step.failAfter !== undefined && i >= step.failAfter) throw new Error("connection dropped");
        if (i >= chunks.length) return controller.close();
        controller.enqueue(chunks[i++]);
      },
    });
    const map = new Map(Object.entries(step.headers || {}).map(([k, v]) => [k.toLowerCase(), v]));
    return { status: step.status, ok: step.status >= 200 && step.status < 300, headers: { get: (k) => map.get(k.toLowerCase()) ?? null }, body };
  };
  fn.requests = requests;
  return fn;
}
const bytes = (buf) => Array.from(new Uint8Array(buf));

test("whole file in one go", async () => {
  const fetch = fakeFetch([{ status: 200, headers: { "content-length": "6" }, chunks: [[1, 2, 3], [4, 5, 6]] }]);
  const progress = [];
  const buf = await fetchXkt("/m.xkt", { fetch, onProgress: (l, t) => progress.push([l, t]) });
  assert.deepEqual(bytes(buf), [1, 2, 3, 4, 5, 6]);
  assert.deepEqual(progress, [[3, 6], [6, 6]]);
});

test("resume after a dropped connection", async () => {
  const fetch = fakeFetch([
    { status: 200, headers: { "content-length": "6", etag: '"6-1"' }, chunks: [[1, 2, 3]], failAfter: 1 },
    { status: 206, headers: { "content-range": "bytes 3-5/6" }, chunks: [[4, 5, 6]] },
  ]);
  const buf = await fetchXkt("/m.xkt", { fetch });
  assert.deepEqual(bytes(buf), [1, 2, 3, 4, 5, 6]);
  assert.equal(fetch.requests[1].headers.range, "bytes=3-");
  assert.equal(fetch.requests[1].headers["if-range"], '"6-1"');
});

test("a 200 on the retry restarts the buffer", async () => {
  const fetch = fakeFetch([
    { status: 200, headers: { etag: '"6-1"' }, chunks: [[1, 2, 3]], failAfter: 1 },
    { status: 200, headers: { etag: '"6-2"' }, chunks: [[7, 8, 9, 10, 11, 12]] },
  ]);
  const buf = await fetchXkt("/m.xkt", { fetch });
  assert.deepEqual(bytes(buf), [7, 8, 9, 10, 11, 12]);
});

test("gives up after retries", async () => {
  const fetch = fakeFetch([
    { status: 200, chunks: [[1]], failAfter: 1 },
    { status: 206, headers: { "content-range": "bytes 1-2/3" }, chunks: [[2]], failAfter: 1 },
    { status: 206, headers: { "content-range": "bytes 2-2/3" }, chunks: [[3]], failAfter: 1 },
  ]);
  await assert.rejects(fetchXkt("/m.xkt", { fetch, retries: 2 }), /connection dropped/);
  assert.equal(fetch.requests.length, 3);
});

test("non-2xx first response", async () => {
  const fetch = fakeFetch([{ status: 401, chunks: [] }]);
  const seen = [];
  await assert.rejects(fetchXkt("/m.xkt", { fetch, onStatus: (s) => seen.push(s) }), /getXKT error: 401/);
  assert.deepEqual(seen, [401]);
});

test("a fatal status on a retry reaches onStatus and rejects", async () => {
  const fetch = fakeFetch([
    { status: 200, headers: { "content-length": "6" }, chunks: [[1, 2, 3]], failAfter: 1 },
    { status: 401, chunks: [] },
  ]);
  const seen = [];
  await assert.rejects(fetchXkt("/m.xkt", { fetch, onStatus: (s) => seen.push(s) }), /getXKT error: 401/);
  assert.deepEqual(seen, [200, 401]);
  assert.equal(fetch.requests.length, 2);
});

test("a 416 on a retry after every byte arrived completes the download", async () => {
  const fetch = fakeFetch([
    { status: 200, headers: { "content-length": "3" }, chunks: [[1, 2, 3]], failAfter: 1 },
    { status: 416, headers: { "content-range": "bytes */3" }, chunks: [] },
  ]);
  const seen = [];
  const buf = await fetchXkt("/m.xkt", { fetch, onStatus: (s) => seen.push(s) });
  assert.deepEqual(bytes(buf), [1, 2, 3]);
  assert.equal(fetch.requests[1].headers.range, "bytes=3-");
  assert.deepEqual(seen, [200]);
});

test("a 416 on a retry before the end still fails", async () => {
  const fetch = fakeFetch([
    { status: 200, headers: { "content-length": "6" }, chunks: [[1, 2, 3]], failAfter: 1 },
    { status: 416, headers: { "content-range": "bytes */6" }, chunks: [] },
  ]);
  await assert.rejects(fetchXkt("/m.xkt", { fetch }), /getXKT error: 416/);
});

test("a 206 whose Content-Range does not start at the received length rejects", async () => {
  const fetch = fakeFetch([
    { status: 200, headers: { "content-length": "6" }, chunks: [[1, 2, 3]], failAfter: 1 },
    { status: 206, headers: { "content-range": "bytes 0-5/6" }, chunks: [[1, 2, 3, 4, 5, 6]] },
  ]);
  await assert.rejects(fetchXkt("/m.xkt", { fetch }), /getXKT error: range/);
  assert.equal(fetch.requests.length, 2);
});
