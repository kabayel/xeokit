// HTTP tests against a real server.mjs child process, without a database (see test/helpers/server-process.mjs).
import { describe, test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { startServer, basic } from "./helpers/server-process.mjs";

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
  });
});
