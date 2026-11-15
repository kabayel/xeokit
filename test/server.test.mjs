// HTTP tests against a real server.mjs child process, without a database (see test/helpers/server-process.mjs).
import { describe, test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { startServer, basic } from "./helpers/server-process.mjs";
import { createTestDatabase } from "./helpers/test-db.mjs";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const read = (...p) => fs.readFileSync(path.join(root, ...p), "utf8");
const auth = basic("ali", "pw123456");

describe("no database", () => {
  describe("install mode", () => {
    let s;
    before(async () => { s = await startServer({}); });
    after(() => s.stop());

    test("the page redirects to /install, the API says 503", async () => {
      const r = await fetch(s.url, { redirect: "manual" });
      assert.equal(r.status, 302);
      assert.equal(r.headers.get("location"), "/install");
      assert.equal((await fetch(s.url + "api/tree")).status, 503);
    });
  });

  describe("basic mode", () => {
    let s;
    before(async () => { s = await startServer({ args: ["--user", "ali", "--password", "pw123456"] }); });
    after(() => s.stop());
    const get = (p, headers = auth) => fetch(s.url + p.replace(/^\//, ""), { headers });

    test("the page needs the password", async () => {
      const r = await get("/", {});
      assert.equal(r.status, 401);
      assert.ok(r.headers.get("www-authenticate"));
      assert.equal((await get("/")).status, 200);
    });

    test("every lib module the viewer imports is served as JavaScript", async () => {
      const html = read("viewer", "index.html");
      const mods = [...html.matchAll(/(?:from\s*|import\()\s*"(\.\/lib\/[^"]+)"/g)].map((m) => m[1].slice(1));
      assert.ok(mods.length >= 3, "found the imports");
      for (const m of mods) {
        const r = await get(m);
        assert.equal(r.status, 200, m);
        assert.match(r.headers.get("content-type"), /^application\/javascript/, m);
      }
    });

    test("lib does not serve anything else", async () => {
      // fetch() would normalise ".." away before sending, so the raw paths go through node:http
      const raw = (p) => new Promise((resolve, reject) => {
        const u = new URL(s.url);
        http.request({ host: u.hostname, port: u.port, path: p, headers: auth }, (r) => { r.resume(); resolve(r.statusCode); }).on("error", reject).end();
      });
      assert.equal(await raw("/lib/../server.mjs"), 404);
      assert.equal(await raw("/lib/..%5Cserver.mjs"), 404);
      // the server's URL parser drops a literal "..", so these reach libFile with a real script (viewer/addin/taskpane.js) behind them
      assert.equal(await raw("/lib/..%2Faddin%2Ftaskpane.js"), 404);
      assert.equal(await raw("/lib/..%5Caddin%5Ctaskpane.js"), 404);
      assert.equal((await get("/lib/data.json")).status, 404);
    });

    test("the add-in files are behind the password too", async () => {
      assert.equal((await get("/addin/taskpane.html", {})).status, 401);
      assert.equal((await get("/addin/taskpane.html")).status, 200);
    });

    test("every file the task pane loads is in ADDIN_FILES", () => {
      const block = /const ADDIN_FILES = \{([\s\S]*?)\n\};/.exec(read("server.mjs"))[1];
      const served = new Set([...block.matchAll(/"([^"]+)":/g)].map((m) => m[1]));
      const loaded = new Set();
      const html = read("viewer", "addin", "taskpane.html"), js = read("viewer", "addin", "taskpane.js");
      for (const m of html.matchAll(/(?:src|href)="\.\/([^"?#]+)"/g)) loaded.add(m[1]);
      for (const m of js.matchAll(/(?:from\s*|import\()\s*"\.\/([^"]+)"/g)) loaded.add(m[1]);
      assert.ok(loaded.has("taskpane.js") && loaded.has("addin-logic.mjs"));
      for (const f of loaded) assert.ok(served.has(f), `${f} is loaded but not served`);
    });

    test("the model list and a model file with ETag and ranges", async () => {
      const tree = await (await get("/api/tree")).json();
      assert.equal(tree.count, 2);
      const x = tree.items.find((i) => i.file === "x.xkt");
      const first = await get("/api/xkt/" + x.id);
      assert.equal(first.status, 200);
      const etag = first.headers.get("etag");
      assert.ok(etag);
      await first.arrayBuffer();
      assert.equal((await get("/api/xkt/" + x.id, { ...auth, "If-None-Match": etag })).status, 304);
      const part = await get("/api/xkt/" + x.id, { ...auth, Range: "bytes=0-99" });
      assert.equal(part.status, 206);
      assert.equal((await part.arrayBuffer()).byteLength, 100);
    });

    test("POST /api/find refuses a foreign origin and a non-JSON body", async () => {
      const post = (headers) => fetch(s.url + "api/find", { method: "POST", headers: { ...auth, ...headers }, body: "{}" });
      assert.equal((await post({ Origin: "http://evil.example", "Content-Type": "application/json" })).status, 403);
      assert.equal((await post({ "Content-Type": "text/plain" })).status, 415);
    });

    test("GET /api/index/values: 200 shape for a key attribute, 400 for an unknown one", async () => {
      for (let i = 0; i < 100; i++) {          // the fake models fail to parse: the index settles with no keys
        if (!(await (await get("/api/index/status")).json()).building) break;
        await new Promise((r) => setTimeout(r, 100));
      }
      const r = await get("/api/index/values?attr=ISOKEY-Unique&q=g0-a71&limit=5");
      assert.equal(r.status, 200);
      const body = await r.json();
      assert.deepEqual({ ...body, builtAt: null }, { attr: "ISOKEY-Unique", total: 0, offset: 0, rows: [], building: false, builtAt: null });
      assert.equal((await get("/api/index/values?attr=no-such-attr")).status, 400);
      assert.equal((await get("/api/index/values")).status, 400);
      assert.equal((await get("/api/index/values?attr=ISOKEY-Unique", {})).status, 401);
    });

    test("POST /api/find says whether the attribute index is being built", async () => {
      let status;
      for (let i = 0; i < 100; i++) {
        status = await (await get("/api/index/status")).json();
        if (!status.building) break;
        await new Promise((r) => setTimeout(r, 100));
      }
      assert.equal(status.building, false, "the build settles");
      const r = await fetch(s.url + "api/find", {
        method: "POST",
        headers: { ...auth, Origin: new URL(s.url).origin, "Content-Type": "application/json" },
        body: JSON.stringify({ rows: [{ UID: "x" }] }),
      });
      assert.equal(r.status, 200);
      assert.equal((await r.json()).building, false);
    });
  });
});

// ---- database mode: a throwaway PostgreSQL database per describe (test/helpers/test-db.mjs) ----------------------------
const probe = await createTestDatabase();
await probe?.drop();
const noDb = probe ? false : "skipped: no test database";

/** Calls the server like a browser would: JSON, same origin, the session cookie carried by hand. */
function client(url) {
  let cookie = "";
  const call = async (method, p, body) => {
    const headers = { Origin: new URL(url).origin };
    if (cookie) headers.Cookie = cookie;
    if (body !== undefined) headers["Content-Type"] = "application/json";
    const r = await fetch(url + p.replace(/^\//, ""), { method, headers, body: body === undefined ? undefined : JSON.stringify(body), redirect: "manual" });
    const set = r.headers.get("set-cookie");
    if (set) cookie = set.split(";")[0];
    const raw = await r.text();
    let json = null;
    try { json = JSON.parse(raw); } catch { /* not JSON */ }
    return { status: r.status, json, headers: r.headers };
  };
  return { get: (p) => call("GET", p), post: (p, b = {}) => call("POST", p, b), del: (p) => call("DELETE", p),
           cookie: () => cookie, setCookie: (c) => { cookie = c; } };
}
const dbSettings = (db) => ({ host: db.env.PGHOST, port: Number(db.env.PGPORT), database: db.env.PGDATABASE, user: db.env.PGUSER, password: db.env.PGPASSWORD });
const ADMIN = { username: "admin1", password: "Parola123", email: "" };

/** A fresh database and a server installed into it through POST /api/install. */
async function installedServer() {
  const db = await createTestDatabase();
  let s;
  try {
    s = await startServer({});
    const r = await client(s.url).post("/api/install", { db: dbSettings(db), admin: ADMIN });
    assert.equal(r.status, 200, JSON.stringify(r.json) + s.output());
  } catch (e) {
    await s?.stop();
    await db.drop();
    throw e;
  }
  return { db, s, stop: async () => { await s.stop(); await db.drop(); } };
}

describe("database", { skip: noDb }, () => {
  describe("install wizard", () => {
    let db, s;
    before(async () => { db = await createTestDatabase(); s = await startServer({}); });
    after(async () => { await s?.stop(); await db?.drop(); });

    test("POST /api/install sets the database up and writes the settings to the temp .env only", async () => {
      const repoEnv = path.join(root, ".env");
      const mtime = () => (fs.existsSync(repoEnv) ? fs.statSync(repoEnv).mtimeMs : null);
      const was = mtime();
      assert.equal((await fetch(s.url, { redirect: "manual" })).headers.get("location"), "/install");
      const r = await client(s.url).post("/api/install", { db: dbSettings(db), admin: ADMIN });
      assert.equal(r.status, 200, JSON.stringify(r.json));
      const env = fs.readFileSync(path.join(s.dir, ".env"), "utf8");
      assert.match(env, new RegExp(`^PGDATABASE=${db.env.PGDATABASE}$`, "m"));
      assert.equal(mtime(), was);
      assert.equal((await fetch(s.url, { redirect: "manual" })).headers.get("location"), "/login?next=%2F");
    });
  });

  // the throttle counts per user name and per client address (always 127.0.0.1 here): this server is used by nothing else
  describe("login throttle", () => {
    let t;
    before(async () => { t = await installedServer(); });
    after(() => t?.stop());

    test("the sixth try after five wrong passwords answers 429 with Retry-After", async () => {
      const c = client(t.s.url);
      for (let i = 0; i < 5; i++) assert.equal((await c.post("/api/login", { username: "admin1", password: "wrong" + i })).status, 401);
      const r = await c.post("/api/login", { username: "admin1", password: "Parola123" });
      assert.equal(r.status, 429);
      assert.ok(Number(r.headers.get("retry-after")) > 0);
    });
  });

  describe("login and sessions", () => {
    let t;
    before(async () => { t = await installedServer(); });
    after(() => t?.stop());

    test("no session: the API says 401, the page redirects to /login", async () => {
      assert.equal((await fetch(t.s.url + "api/tree")).status, 401);
      const r = await fetch(t.s.url, { redirect: "manual" });
      assert.equal(r.status, 302);
      assert.equal(r.headers.get("location"), "/login?next=%2F");
    });

    test("GET /api/index/values needs a session", async () => {
      assert.equal((await fetch(t.s.url + "api/index/values?attr=UID")).status, 401);
    });

    test("wrong password 401; right password 200 with a cookie; /api/me; logout ends the session", async () => {
      const c = client(t.s.url);
      assert.equal((await c.post("/api/login", { username: "admin1", password: "nope" })).status, 401);
      assert.equal((await c.post("/api/login", { username: "admin1", password: "Parola123" })).status, 200);
      assert.match(c.cookie(), /^xkt_session=\S+/);
      const kept = c.cookie();
      assert.equal((await c.get("/api/me")).json.username, "admin1");
      assert.equal((await c.post("/api/logout")).status, 200);
      c.setCookie(kept);                          // the browser would have dropped it; send the old one anyway
      assert.equal((await c.get("/api/me")).status, 401);
    });
  });

  describe("administration", () => {
    let t, admin, u2, u2id, u2pw;
    before(async () => {
      t = await installedServer();
      admin = client(t.s.url);
      assert.equal((await admin.post("/api/login", { username: "admin1", password: "Parola123" })).status, 200);
    });
    after(() => t?.stop());

    test("create a user, log in as them; a non-admin gets 403", async () => {
      const r = await admin.post("/api/admin/users", { username: "user2", isAdmin: false });
      assert.equal(r.status, 200, JSON.stringify(r.json));
      assert.equal(r.json.mailed, false);
      u2pw = r.json.password;
      u2id = r.json.user.id;
      assert.ok(u2pw);
      u2 = client(t.s.url);
      assert.equal((await u2.post("/api/login", { username: "user2", password: u2pw })).status, 200);
      assert.equal((await u2.get("/api/admin/users")).status, 403);
    });

    test("an administrator resets a password: the new one works, the old one does not", async () => {
      const r = await admin.post(`/api/admin/users/${u2id}/password`, {});
      assert.equal(r.status, 200, JSON.stringify(r.json));
      const fresh = r.json.password;
      assert.ok(fresh && fresh !== u2pw);
      assert.equal((await client(t.s.url).post("/api/login", { username: "user2", password: u2pw })).status, 401);
      assert.equal((await u2.get("/api/me")).status, 401);   // the reset ended the sessions open under the old password
      u2 = client(t.s.url);
      assert.equal((await u2.post("/api/login", { username: "user2", password: fresh })).status, 200);
    });

    test("the session list shows user2, and revoking ends user2's session", async () => {
      const list = await admin.get("/api/admin/sessions");
      assert.equal(list.status, 200);
      assert.ok(list.json.some((x) => x.username === "user2"));
      assert.equal((await u2.get("/api/me")).status, 200);
      const r = await admin.post("/api/admin/sessions/revoke", { userId: u2id });
      assert.equal(r.status, 200);
      assert.ok(r.json.removed >= 1);
      assert.equal((await u2.get("/api/me")).status, 401);
      assert.equal((await admin.get("/api/me")).status, 200);
    });
  });

  describe("shared views", () => {
    let t, c;
    before(async () => {
      t = await installedServer();
      c = client(t.s.url);
      assert.equal((await c.post("/api/login", { username: "admin1", password: "Parola123" })).status, 200);
    });
    after(() => t?.stop());

    test("share, open, list and delete a view", async () => {
      const files = (await c.get("/api/tree")).json.items.map((i) => i.id);
      assert.ok(files.length >= 1);
      const made = await c.post("/api/share", { name: "benim", view: { files } });
      assert.equal(made.status, 200, JSON.stringify(made.json));
      const { token } = made.json;
      const open = await c.get("/api/share/" + token);
      assert.equal(open.status, 200);
      assert.deepEqual(open.json.view.files, files);
      assert.ok((await c.get("/api/views")).json.some((v) => v.token === token));
      assert.equal((await c.del("/api/views/" + token)).status, 200);
      assert.equal((await c.del("/api/views/" + token)).status, 404);
    });
  });
});
