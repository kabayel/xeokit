// The work queue under the viewer's loadMany: `concurrency` workers take the items in order.  A cancel (isCancelled()
// answers true) stops the items not started yet; the ones already running finish.  A failing item rejects the queue
// and no new item starts.  Pure: no DOM, so test/load-queue.test.mjs runs it alone.

/** items -> Promise<{ done, total, cancelled }>: done = items finished, cancelled = some item was never started. */
export async function runQueue(items, worker, { concurrency = 3, isCancelled = () => false } = {}) {
  const list = [...items];
  let next = 0, done = 0, failed = false;
  const run = async () => {
    while (next < list.length && !failed && !isCancelled()) {
      const it = list[next++];
      try { await worker(it); }
      catch (e) { failed = true; throw e; }
      done++;
    }
  };
  await Promise.all(Array.from({ length: Math.max(1, Math.min(concurrency, list.length)) }, run));
  return { done, total: list.length, cancelled: next < list.length };
}
