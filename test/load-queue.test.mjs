import test from "node:test";
import assert from "node:assert/strict";
import { runQueue } from "../viewer/lib/load-queue.mjs";

const tick = () => new Promise((resolve) => setTimeout(resolve, 1));

test("runQueue: every item, at most `concurrency` at a time", async () => {
  let running = 0, most = 0;
  const seen = [];
  const r = await runQueue([1, 2, 3, 4, 5, 6, 7], async (it) => {
    running++;
    most = Math.max(most, running);
    await tick();
    seen.push(it);
    running--;
  }, { concurrency: 3 });
  assert.deepEqual(r, { done: 7, total: 7, cancelled: false });
  assert.equal(most, 3);
  assert.deepEqual([...seen].sort((a, b) => a - b), [1, 2, 3, 4, 5, 6, 7]);
});

test("runQueue: the default concurrency is 3", async () => {
  let running = 0, most = 0;
  await runQueue(Array.from({ length: 10 }, (_, i) => i), async () => { most = Math.max(most, ++running); await tick(); running--; });
  assert.equal(most, 3);
});

test("runQueue: a cancel stops the queued items, the running ones finish", async () => {
  let cancel = false;
  const started = [], finished = [];
  const r = await runQueue([1, 2, 3, 4, 5, 6, 7, 8, 9], async (it) => {
    started.push(it);
    if (it === 3) cancel = true;               // cancelled while items 1..3 are loading
    await tick();
    finished.push(it);
  }, { concurrency: 3, isCancelled: () => cancel });
  assert.deepEqual(started, [1, 2, 3]);
  assert.deepEqual([...finished].sort(), [1, 2, 3]);
  assert.deepEqual(r, { done: 3, total: 9, cancelled: true });
});

test("runQueue: cancelled before the start loads nothing", async () => {
  let calls = 0;
  const r = await runQueue([1, 2], async () => { calls++; }, { isCancelled: () => true });
  assert.equal(calls, 0);
  assert.deepEqual(r, { done: 0, total: 2, cancelled: true });
});

test("runQueue: a cancel after the last item started is no cancel", async () => {
  let cancel = false;
  const r = await runQueue([1, 2], async (it) => { if (it === 2) cancel = true; await tick(); },
    { concurrency: 3, isCancelled: () => cancel });
  assert.deepEqual(r, { done: 2, total: 2, cancelled: false });
});

test("runQueue: nothing to do", async () => {
  assert.deepEqual(await runQueue([], async () => { throw new Error("no"); }), { done: 0, total: 0, cancelled: false });
});

test("runQueue: a failing item rejects and no new item starts", async () => {
  const started = [];
  await assert.rejects(runQueue([1, 2, 3, 4, 5, 6], async (it) => {
    started.push(it);
    await tick();
    if (it === 1) throw new Error("bad file");
  }, { concurrency: 2 }), /bad file/);
  await tick(); await tick(); await tick();
  assert.ok(started.length <= 3, "started " + started.join(","));
});
