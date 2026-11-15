// HTTP tests against a real server.mjs child process, without a database (see test/helpers/server-process.mjs).
import { describe, test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { startServer, basic } from "./helpers/server-process.mjs";
import pg from "pg";
import { createTestDatabase } from "./helpers/test-db.mjs";
import { JPEG_URL } from "./helpers/tiny-jpeg.mjs";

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
  const call = async (method, p, body, extra = {}) => {
    const headers = { Origin: new URL(url).origin };
    if (cookie) headers.Cookie = cookie;
    if (body !== undefined) headers["Content-Type"] = "application/json";
    Object.assign(headers, extra);
    const r = await fetch(url + p.replace(/^\//, ""), { method, headers, body: body === undefined ? undefined : JSON.stringify(body), redirect: "manual" });
    const set = r.headers.get("set-cookie");
    if (set) cookie = set.split(";")[0];
    const raw = await r.text();
    let json = null;
    try { json = JSON.parse(raw); } catch { /* not JSON */ }
    return { status: r.status, json, headers: r.headers };
  };
  return { get: (p) => call("GET", p), post: (p, b = {}) => call("POST", p, b), del: (p) => call("DELETE", p),
           patch: (p, b = {}) => call("PATCH", p, b), put: (p, b = {}) => call("PUT", p, b), call,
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

  // admin1 owns most views; user2 is the recipient, user3 the stranger (logged in, neither owner nor recipient),
  // user4 an inactive account
  describe("shared views", () => {
    const NOTE = "Boru hatlarının kaynak durumu, CWA renkleri";
    const NOT_SHARED = "Bu görünüm sizinle paylaşılmamış.";
    let t, c, u2, u3, ids = {}, files, adminId;
    const makeUser = async (username, extra = {}) => {
      const r = await c.post("/api/admin/users", { username, isAdmin: false, ...extra });
      assert.equal(r.status, 200, JSON.stringify(r.json));
      return r.json;
    };
    const login = async (username, password) => {
      const u = client(t.s.url);
      assert.equal((await u.post("/api/login", { username, password })).status, 200);
      return u;
    };
    const share = async (who, body) => {
      const r = await who.post("/api/share", { name: "görünüm", note: NOTE, view: { files }, ...body });
      assert.equal(r.status, 200, JSON.stringify(r.json));
      return r.json.token;
    };
    const sql = async (text, params) => {
      const db = new pg.Client({ host: t.db.env.PGHOST, port: Number(t.db.env.PGPORT), user: t.db.env.PGUSER,
                                 password: t.db.env.PGPASSWORD, database: t.db.env.PGDATABASE });
      await db.connect();
      try { return (await db.query(text, params)).rows; } finally { await db.end(); }
    };
    const unread = async (who) => (await who.get("/api/views/unread")).json.count;
    const list = async (who, qs) => {
      const r = await who.get("/api/views?" + qs);
      assert.equal(r.status, 200, JSON.stringify(r.json));
      return r.json;
    };

    before(async () => {
      t = await installedServer();
      c = client(t.s.url);
      assert.equal((await c.post("/api/login", { username: "admin1", password: "Parola123" })).status, 200);
      const two = await makeUser("user2", { displayName: "Ayşe Kaya" }), three = await makeUser("user3");
      const four = await makeUser("user4");
      assert.equal((await c.post(`/api/admin/users/${four.user.id}`, { isActive: false })).status, 200);
      ids = { u2: two.user.id, u3: three.user.id, u4: four.user.id };
      u2 = await login("user2", two.password);
      u3 = await login("user3", three.password);
      adminId = (await c.get("/api/admin/users")).json.users.find((u) => u.username === "admin1").id;
      const tree = (await c.get("/api/tree")).json;             // x.xkt and sub/y.xkt
      files = [...tree.items, ...tree.folders.flatMap((f) => f.items)].map((i) => i.id);
      assert.equal(files.length, 2);
    });
    after(() => t?.stop());

    test("create refuses a short note and user sharing without a valid recipient", async () => {
      const short = await c.post("/api/share", { name: "a", note: "  " + "x".repeat(19) + "  ", view: { files } });
      assert.equal(short.status, 400);
      assert.equal(short.json.error, "Not en az 20 karakter olmalı.");
      assert.equal((await c.post("/api/share", { name: "a", view: { files } })).status, 400);
      assert.equal((await c.post("/api/share", { name: "a", note: NOTE, access: "users", users: [], view: { files } })).status, 400);
      assert.equal((await c.post("/api/share", { name: "a", note: NOTE, access: "users", users: [ids.u4, adminId], view: { files } })).status, 400);
    });

    test("a link view: owner and any user open it, a missing token is 404, the owner deletes it", async () => {
      const token = await share(c, { name: "benim" });
      const open = await c.get("/api/share/" + token);
      assert.equal(open.status, 200);
      assert.deepEqual(open.json.view.files, files);
      assert.equal(open.json.name, "benim");
      assert.equal(open.json.isOwner, true);
      assert.equal(open.json.hasThumb, false);
      assert.ok(open.json.createdAt && open.json.owner);
      const other = await u3.get("/api/share/" + token);
      assert.equal(other.status, 200);
      assert.equal(other.json.isOwner, false);
      assert.equal((await u3.get("/api/share/abcdefghijklmnop")).status, 404);
      assert.ok((await list(c, "scope=mine")).rows.some((v) => v.token === token));
      assert.equal((await u3.del("/api/views/" + token)).status, 404);   // not the owner: as before, no such view of theirs
      assert.equal((await c.del("/api/views/" + token)).status, 200);
      assert.equal((await c.del("/api/views/" + token)).status, 404);
      assert.equal((await c.get("/api/share/" + token)).status, 404);
    });

    test("a users view: owner and recipient open it, the stranger gets 403, also for the thumbnail", async () => {
      const token = await share(c, { access: "users", users: [ids.u2, adminId], thumb: JPEG_URL });
      const own = await c.get("/api/share/" + token);
      assert.equal(own.status, 200);
      assert.equal(own.json.hasThumb, true);
      const before = await unread(u2);
      const got = await u2.get("/api/share/" + token);
      assert.equal(got.status, 200);
      assert.equal(got.json.isOwner, false);
      assert.equal(await unread(u2), before - 1);               // opening it read it
      const no = await u3.get("/api/share/" + token);
      assert.equal(no.status, 403);
      assert.deepEqual(no.json, { error: NOT_SHARED });
      const thumb = await u3.get(`/api/views/${token}/thumb`);
      assert.equal(thumb.status, 403);
      assert.equal(thumb.json.error, NOT_SHARED);
      const img = await u2.get(`/api/views/${token}/thumb`);
      assert.equal(img.status, 200);
      assert.equal(img.headers.get("content-type"), "image/jpeg");
      assert.match(img.headers.get("cache-control"), /private/);
      assert.equal((await u3.get("/api/views/abcdefghijklmnop/thumb")).status, 404);
      const recips = (await list(c, "scope=mine")).rows.find((v) => v.token === token).recipients;
      assert.deepEqual(recips.map((r) => r.username), ["user2"]);   // the owner in `users` is ignored
    });

    test("thumbnails: a bad one is dropped at create; PUT by the owner once (then 409), never by a stranger", async () => {
      const token = await share(c, { access: "users", users: [ids.u2],
                                     thumb: "data:image/jpeg;base64," + Buffer.from("\x89PNG\r\n\x1a\nxxxx", "binary").toString("base64") });
      assert.equal((await c.get("/api/share/" + token)).json.hasThumb, false);
      assert.equal((await c.get(`/api/views/${token}/thumb`)).status, 404);
      assert.equal((await u3.put(`/api/views/${token}/thumb`, { thumb: JPEG_URL })).status, 403);
      assert.equal((await u2.put(`/api/views/${token}/thumb`, { thumb: JPEG_URL })).status, 403);   // a recipient is not the owner
      assert.equal((await c.put(`/api/views/${token}/thumb`, { thumb: "data:text/plain;base64,AAAA" })).status, 400);
      assert.equal((await c.put(`/api/views/${token}/thumb`, null)).status, 400);        // a JSON null body is a missing thumb, not a 500
      assert.equal((await c.put(`/api/views/${token}/thumb`, { thumb: JPEG_URL })).status, 200);
      assert.equal((await c.put(`/api/views/${token}/thumb`, { thumb: JPEG_URL })).status, 409);
      const img = await c.get(`/api/views/${token}/thumb`);
      assert.equal(img.status, 200);
      assert.equal(img.headers.get("content-type"), "image/jpeg");
      assert.equal((await c.put("/api/views/abcdefghijklmnop/thumb", { thumb: JPEG_URL })).status, 404);
    });

    test("the unread count: a new share counts, read-all clears it", async () => {
      await u2.post("/api/views/read-all");
      assert.equal(await unread(u2), 0);
      await share(c, { access: "users", users: [ids.u2] });
      await share(c, { access: "users", users: [ids.u2] });
      assert.equal(await unread(u2), 2);
      assert.equal(await unread(u3), 0);
      assert.equal((await u2.post("/api/views/read-all")).status, 200);
      assert.equal(await unread(u2), 0);
    });

    test("lists: shared with me (isNew), mine with recipients, paging, search", async () => {
      const token = await share(c, { name: "Paylaşılan liste", note: "Zemin kat tesisat görünümü 2026", access: "users", users: [ids.u2] });
      const shared = await list(u2, "scope=shared");
      const row = shared.rows[0];                                   // newest share first
      assert.equal(row.token, token);
      assert.equal(row.isNew, true);
      assert.equal(row.access, "users");
      assert.deepEqual(row.owner, { username: "admin1", displayName: "" });
      assert.ok(row.sharedAt && row.createdAt && row.updatedAt);
      assert.equal(row.fileCount, files.length);
      assert.equal(row.hasThumb, false);
      assert.equal(row.note, "Zemin kat tesisat görünümü 2026");
      assert.equal(shared.offset, 0);
      assert.equal(shared.total, shared.rows.length);
      // a link view of admin1 is not "shared with" user2
      const link = await share(c, { name: "herkese açık" });
      assert.ok(!(await list(u2, "scope=shared")).rows.some((v) => v.token === link));
      assert.equal((await list(u3, "scope=shared")).total, 0);
      // mine: recipients, newest change first
      const mine = await list(c, "scope=mine");
      assert.equal(mine.rows[0].token, link);
      assert.deepEqual(mine.rows.find((v) => v.token === token).recipients.map((r) => [r.username, r.displayName]), [["user2", "Ayşe Kaya"]]);
      // paging
      const page1 = await list(c, "scope=mine&limit=2&offset=0"), page2 = await list(c, "scope=mine&limit=2&offset=2");
      assert.equal(page1.rows.length, 2);
      assert.equal(page1.total, mine.total);
      assert.equal(page2.offset, 2);
      assert.equal(page2.rows[0].token, mine.rows[2].token);
      assert.ok((await list(c, "scope=mine&limit=1000")).rows.length <= 100);
      assert.equal((await c.get("/api/views?scope=everyone")).status, 400);
      // search: the note, the owner's username, a file path
      assert.deepEqual((await list(u2, "scope=shared&q=" + encodeURIComponent("TESİSAT"))).rows.map((v) => v.token), [token]);
      assert.ok((await list(u2, "scope=shared&q=admin1")).total >= 1);
      assert.equal((await list(u3, "scope=shared&q=admin1")).total, 0);
      assert.equal((await list(c, "scope=mine&q=sub/y.xkt")).total, mine.total);   // every view of admin1 has both files
      assert.equal((await list(c, "scope=mine&q=" + encodeURIComponent("başka/dosya.xkt"))).total, 0);
    });

    test("search: wildcards and quotes are literal, I / İ / ı / i find each other", async () => {
      // user2's own views; neither the notes nor user2's name hold an i (the display name is in the search text)
      const plain = "aaaa bbbb cccc dddd eeee";
      const pct = await share(u2, { name: "Kat %50 görünümü", note: plain });
      const ids_ = await share(u2, { name: "Hat id kontrol", note: plain });
      const other = await share(u2, { name: "Kat 50 görünümü", note: plain });
      assert.deepEqual((await list(u2, "scope=mine&q=%25")).rows.map((v) => v.token), [pct]);
      assert.deepEqual((await list(u2, "scope=mine&q=_")).rows.map((v) => v.token), []);
      assert.equal((await list(u2, "scope=mine&q=" + encodeURIComponent("o'clock\"\\"))).total, 0);
      for (const q of ["İ", "I", "ı", "İD", "ID"])
        assert.deepEqual((await list(u2, "scope=mine&q=" + encodeURIComponent(q))).rows.map((v) => v.token), [ids_], q);
      assert.equal((await list(u2, "scope=mine&q=" + encodeURIComponent("KAT 50"))).rows[0].token, other);
    });

    test("PATCH: recipients added and removed, link mode empties them; owner only; the note rule", async () => {
      const token = await share(c, { name: "değişecek", access: "users", users: [ids.u2] });
      await u3.post("/api/views/read-all");
      const r = await c.patch("/api/views/" + token, { access: "users", users: [ids.u3] });
      assert.equal(r.status, 200, JSON.stringify(r.json));
      assert.equal(await unread(u3), 1);                             // the added user has it unread
      assert.equal((await u2.get("/api/share/" + token)).status, 403);   // the removed one lost it
      assert.equal((await u3.get("/api/share/" + token)).status, 200);
      assert.equal((await c.patch("/api/views/" + token, { access: "users", users: [] })).status, 400);
      assert.equal((await u3.patch("/api/views/" + token, { name: "benim oldu" })).status, 403);
      assert.equal((await u2.patch("/api/views/" + token, { access: "link" })).status, 403);
      assert.equal((await c.patch("/api/views/abcdefghijklmnop", { name: "x" })).status, 404);
      const renamed = await c.patch("/api/views/" + token, { name: "yeni ad", access: "link", users: [ids.u2] });
      assert.equal(renamed.status, 200);
      const row = (await list(c, "scope=mine")).rows.find((v) => v.token === token);
      assert.equal(row.name, "yeni ad");
      assert.equal(row.access, "link");
      assert.deepEqual(row.recipients, []);                          // link mode: no recipient rows, users ignored
      assert.ok(!(await list(u3, "scope=shared")).rows.some((v) => v.token === token));
      assert.equal((await u2.get("/api/share/" + token)).status, 200);   // anyone with the link
      assert.equal((await list(c, "scope=mine&q=" + encodeURIComponent("yeni ad"))).rows[0].token, token);
      assert.equal((await list(c, "scope=mine&q=" + encodeURIComponent("değişecek"))).total, 0);
      assert.ok((await list(c, "scope=mine&q=sub/y.xkt")).rows.some((v) => v.token === token));   // the paths were kept
      const short = await c.patch("/api/views/" + token, { note: "kısa" });
      assert.equal(short.status, 400);
      assert.equal(short.json.error, "Not en az 20 karakter olmalı.");
      assert.equal((await c.patch("/api/views/" + token, { note: "Yeni not: zemin kat tesisatı" })).status, 200);
    });

    test("users/pick: active users other than me", async () => {
      const r = await c.get("/api/users/pick");
      assert.equal(r.status, 200);
      const names = r.json.map((u) => u.username);
      assert.ok(names.includes("user2") && names.includes("user3"));
      assert.ok(!names.includes("admin1") && !names.includes("user4"));
      assert.deepEqual(Object.keys(r.json[0]).sort(), ["displayName", "id", "username"]);
      assert.deepEqual((await u3.get("/api/users/pick?q=" + encodeURIComponent("KAYA"))).json.map((u) => u.username), ["user2"]);
      assert.deepEqual((await u3.get("/api/users/pick?q=%25")).json, []);
    });

    test("an old row (only the old columns) lists and opens; a restart adds its file paths to the search text", async () => {
      const file = (await c.get("/api/tree")).json.folders[0].items[0];
      const token = "oldrow" + Date.now().toString(36).padEnd(12, "0");
      await sql("alter table shared_views drop column file_count");      // a database from before the column: the schema adds and fills it
      await sql("insert into shared_views (token, owner_id, name, view) values ($1, $2, $3, $4)",
                [token, adminId, "Eski görünüm", JSON.stringify({ files: [file.id], levels: [], colors: {}, hidden: [], selected: [], xray: false, camera: null })]);
      await sql(read("db", "init", "005-shared-view-sharing.sql"));
      const row = (await list(c, "scope=mine")).rows.find((v) => v.token === token);
      assert.ok(row);
      assert.equal(row.note, "");
      assert.equal(row.access, "link");
      assert.equal(row.fileCount, 1);
      const open = await u3.get("/api/share/" + token);
      assert.equal(open.status, 200);
      assert.deepEqual(open.json.view.files, [file.id]);
      assert.equal((await c.patch("/api/views/" + token, { access: "users", users: [ids.u2] })).status, 400);   // its stored note is short
      assert.equal((await c.patch("/api/views/" + token, { name: "Eski görünüm 2" })).status, 200);           // a rename alone is fine
      const again = await startServer({ env: t.db.env });          // a second start of the server on the same database
      try {
        let text = "";
        for (let i = 0; i < 100 && !text.includes("sub/y.xkt"); i++) {
          text = (await sql("select search_text from shared_views where token = $1", [token]))[0].search_text;
          if (!text.includes("sub/y.xkt")) await new Promise((r) => setTimeout(r, 100));
        }
        assert.match(text, /\nsub\/y\.xkt$/, again.output());
        assert.match(text, /^eski görünüm 2 /);
      } finally { await again.stop(); }
    });

    test("DELETE, PATCH and PUT from a foreign origin are refused; PATCH needs JSON", async () => {
      const token = await share(c, { name: "korunan" });
      const evil = { Origin: "http://evil.example" };
      assert.equal((await c.call("DELETE", "/api/views/" + token, undefined, evil)).status, 403);
      assert.equal((await c.call("PATCH", "/api/views/" + token, { name: "x" }, evil)).status, 403);
      assert.equal((await c.call("PUT", `/api/views/${token}/thumb`, { thumb: JPEG_URL }, evil)).status, 403);
      assert.equal((await c.call("DELETE", "/api/views/" + token, undefined, { "Sec-Fetch-Site": "cross-site" })).status, 403);
      assert.equal((await c.call("PATCH", "/api/views/" + token, { name: "x" }, { "Content-Type": "text/plain" })).status, 415);
      assert.equal((await c.get("/api/share/" + token)).json.name, "korunan");
      assert.equal((await c.get(`/api/views/${token}/thumb`)).status, 404);
    });
  });
});
