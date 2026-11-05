import test from "node:test";
import assert from "node:assert/strict";
import { createThrottle, clientAddress } from "../db/login-throttle.mjs";

const MIN = 60 * 1000;
const clock = (start = 1_000_000) => { const c = { t: start, now: () => c.t }; return c; };

test("4 failures do not block, the 5th does, with the whole window as retry time", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  for (let i = 0; i < 4; i++) th.fail("u:ali");
  assert.equal(th.check("u:ali").blocked, false);
  th.fail("u:ali");
  assert.deepEqual(th.check("u:ali"), { blocked: true, retryAfterSeconds: 900 });
});

test("retry time shrinks as the oldest failure ages", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  th.fail("k"); c.t += 5 * MIN;
  for (let i = 0; i < 4; i++) th.fail("k");
  assert.deepEqual(th.check("k"), { blocked: true, retryAfterSeconds: 600 });
});

test("after the window passes the key is free and counting restarts", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  for (let i = 0; i < 5; i++) th.fail("k");
  c.t += 15 * MIN;
  assert.equal(th.check("k").blocked, false);
  for (let i = 0; i < 4; i++) th.fail("k");
  assert.equal(th.check("k").blocked, false);
});

test("clear forgets the failures", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  for (let i = 0; i < 3; i++) th.fail("k");
  th.clear("k");
  for (let i = 0; i < 4; i++) th.fail("k");
  assert.equal(th.check("k").blocked, false);
});

test("sliding window: old failures do not count", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  for (let i = 0; i < 3; i++) th.fail("k");
  c.t += 16 * MIN;
  for (let i = 0; i < 3; i++) th.fail("k");
  assert.equal(th.check("k").blocked, false);
});

test("keys are independent", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  for (let i = 0; i < 5; i++) th.fail("a");
  assert.equal(th.check("b").blocked, false);
});

test("limit and window are configurable", () => {
  const c = clock(), th = createThrottle({ limit: 2, windowMs: 1000, now: c.now });
  th.fail("k"); th.fail("k");
  assert.deepEqual(th.check("k"), { blocked: true, retryAfterSeconds: 1 });
});

test("memory: expired keys are dropped, not kept", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  for (let i = 0; i < 50; i++) th.fail("addr" + i);
  c.t += 16 * MIN;
  th.fail("fresh");
  assert.equal(th.size(), 1);
  th.check("fresh"); c.t += 16 * MIN; th.check("fresh");
  assert.equal(th.size(), 0);
});

test("clientAddress: last x-forwarded-for entry (the nearest proxy's), else the socket address", () => {
  assert.equal(clientAddress({ headers: { "x-forwarded-for": "1.2.3.4, 5.6.7.8" }, socket: { remoteAddress: "9.9.9.9" } }), "5.6.7.8");
  assert.equal(clientAddress({ headers: { "x-forwarded-for": " 5.6.7.8 " }, socket: { remoteAddress: "9.9.9.9" } }), "5.6.7.8");
  assert.equal(clientAddress({ headers: {}, socket: { remoteAddress: "9.9.9.9" } }), "9.9.9.9");
  assert.equal(clientAddress({ headers: {} }), "");
});

test("attempts reserved up front (before any answer) count: a parallel burst is stopped at the limit", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  let letThrough = 0;
  for (let i = 0; i < 20; i++) {
    if (th.check("k").blocked) continue;
    th.fail("k"); // reserved synchronously, as login does before its first await
    letThrough++;
  }
  assert.equal(letThrough, 5);
  th.clear("k"); // a successful login releases the user key
  assert.equal(th.check("k").blocked, false);
});

test("release takes back a reserved attempt: it does not count towards the limit", () => {
  const c = clock(), th = createThrottle({ now: c.now });
  th.fail("a"); th.release("a");
  for (let i = 0; i < 4; i++) th.fail("a");
  assert.equal(th.check("a").blocked, false);
  assert.equal(th.size(), 1);
  th.release("a"); th.release("a"); th.release("a"); th.release("a");
  assert.equal(th.size(), 0);
});

test("release on an empty key is a no-op", () => {
  const th = createThrottle();
  th.release("nobody");
  assert.equal(th.size(), 0);
  assert.equal(th.check("nobody").blocked, false);
});
