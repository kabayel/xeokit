// XKT (xeokit) web viewer server: serves the viewer page and the .xkt files of a folder tree.
//
//   node tools/xkt/server.mjs --models <folder> [--port 3002] [--host 127.0.0.1] [--users <folder>]  (default public/)
//                             [--user ali] [--password ...]     (or PYIVIEWCAD_WEB_PASSWORD)
//                             [--settings <file.json>]          (default <models>/viewer-settings.json)
//                             [--updates <file.json>]           (default <models>/attribute-updates.json)
//
// The models folder may contain sub folders (e.g. DKS/G0-A11, DKS/G0-A71, Train-1/G1-B11) with .xkt files.
// /api/tree lists the tree, the viewer picks any number of files and loads them into one scene
// (/api/xkt/<id>).  Only files found by the tree scan can be fetched and the viewer refers to them by an
// opaque id, never by a path; the only other things served are the viewer page and the xeokit-sdk bundle.
// With --user the whole site asks for HTTP Basic authentication.
// /api/updates keeps the Excel tables added in the viewer (the page reads the Excel file itself and sends the chosen
// columns): every viewer shows them as temporary attributes of their own ("Excel · Status") next to the model's;
// the .xkt files are never changed.
// With a PostgreSQL database (PGHOST, PGPORT, PGDATABASE, PGUSER, PGPASSWORD in .env next to this file or in the
// environment; the pg package, `npm install`) every visitor logs in first (/login, the users table, db/user.mjs adds
// users) and can share what the page shows: "Paylaş" stores the loaded files, grouping, colours, hidden components
// and camera under a random token (shared_views) and /?share=<token> shows it to any logged-in user with the link.
// Without a database no npm package is needed.
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { hashPassword, verifyPassword, DUMMY_HASH } from "./db/password.mjs";
import { applySchema } from "./db/schema.mjs";
import { loadEnv } from "./db/env.mjs";
import { addinOrigin, requestOrigin } from "./db/addin-origin.mjs";
import { libFile, planFile } from "./db/static-file.mjs";
import { createThrottle, clientAddress } from "./db/login-throttle.mjs";
import { buildIndexAsync, indexUpToDate, findResponse, queryIndexValues, loadIndex, saveIndex, failedCount } from "./db/xkt-index.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const args = Object.fromEntries(process.argv.slice(2).map((a, i, all) => a.startsWith("--") ? [a.slice(2), all[i + 1]] : null).filter(Boolean));
// --env <file>: another settings file instead of .env next to this script (tests start the server with one of their own)
const envFile = path.resolve(args.env || path.join(here, ".env"));
loadEnv(envFile);                                // no .env: the environment alone
const mail = await import("./db/mail.mjs");     // after .env: it reads SMTP_* when loaded
const modelsDir = path.resolve(args.models || ".");
// The port: --port, else the PORT environment variable (hosting panels such as Plesk / cPanel / iisnode start the
// app with `npm start` and give it the port that way; iisnode gives a named pipe), else 3002.
const portSetting = String(args.port || process.env.PORT || 3002);
const port = /^\d+$/.test(portSetting) ? Number(portSetting) : portSetting;   // a number, or a pipe / socket path
const host = args.host || "127.0.0.1";
const user = args.user || "";
const password = args.password || process.env.PYIVIEWCAD_WEB_PASSWORD || "";
// Started by the application (--with-parent): it holds our stdin open, and when it ends in any way (Ctrl+C, a closed
// console window, a killed process) the pipe closes; the server must not live on without it, keeping the port.
if ("with-parent" in args) {
  process.stdin.on("end", () => process.exit(0));
  process.stdin.on("error", () => process.exit(0));
  process.stdin.resume();
}

// the page: viewer/ next to this file (self-hosting package), else the app's own viewer folder
const pageDir = [path.join(here, "viewer"), path.join(here, "..", "..", "pyiviewcad", "viewer")]
  .find((d) => fs.existsSync(path.join(d, "index.html")) || fs.existsSync(path.join(d, "xkt.html")));
const pageFile = pageDir && [path.join(pageDir, "index.html"), path.join(pageDir, "xkt.html")].find((f) => fs.existsSync(f));
const sdkFile = pageDir && path.join(pageDir, "lib", "xeokit", "xeokit-sdk.min.es.js");
if (!pageFile || !fs.existsSync(sdkFile)) {
  console.error("viewer page or xeokit-sdk missing (run tools/fetch_viewer_libs.py, or rebuild the package)");
  process.exit(2);
}
if (!fs.existsSync(modelsDir)) {
  console.error(`models folder not found: ${modelsDir}`);
  process.exit(2);
}
if (user && !password) {
  console.error("--user needs a password (--password or PYIVIEWCAD_WEB_PASSWORD)");
  process.exit(2);
}
// the page folder also holds the .xlsx writer and the add-in id, shared with the browser (the Excel add-in templates);
// without them only the template route is off (503), the rest of the server runs
let xlsxWrite = null, ADDIN_ID = null;
{
  const missing = [];
  const load = async (rel) => {
    try { return await import(pathToFileURL(path.join(pageDir, ...rel)).href); }
    catch (e) { missing.push(`${rel.join("/")} (${e.code || e.message})`); return null; }
  };
  xlsxWrite = await load(["lib", "xlsx-write.mjs"]);
  ADDIN_ID = (await load(["addin", "addin-logic.mjs"]))?.ADDIN_ID ?? null;
  if (missing.length) console.warn(`Excel templates off (api/template.xlsx answers 503): cannot load ${missing.join(", ")} from ${pageDir}`);
}
const loginFile = pageDir && path.join(pageDir, "login.html");
const adminFile = pageDir && path.join(pageDir, "admin.html");
const installFile = pageDir && path.join(pageDir, "install.html");

// ------------------------------------------------------------------------------------- users and shares
// pool: the PostgreSQL connection pool when a database is configured.  Without one, and without --user, the server
// is not set up yet: every page shows the install wizard (/install) until it has written .env and made the pool.
let pool = null;
async function openPool(settings) {
  let pg;
  try { pg = (await import("pg")).default; }
  catch { throw new Error("the pg package is missing: run `npm install` next to server.mjs"); }
  const p = new pg.Pool({ ...settings, max: 5 });
  p.on("error", (e) => console.error(`database: ${e.message}`));
  try { await p.query("select 1"); }
  catch (e) { await p.end().catch(() => {}); throw e; }
  return p;
}
// A configured database that cannot be reached does not stop the server (a hosting panel would then only show its
// own "503 temporarily busy" page): the server starts, every page explains the database error, and it tries again
// at most every DB_RETRY_MS until the database answers.
const dbConfigured = () => !!(process.env.PGDATABASE || process.env.DATABASE_URL);
const DB_RETRY_MS = 15000;
let dbError = null, dbTriedAt = 0, dbConnecting = null;
function connectDb() {
  if (pool || dbConnecting) return dbConnecting || Promise.resolve();
  dbTriedAt = Date.now();
  dbConnecting = (async () => {
    try {
      const p = await openPool({ connectionString: process.env.DATABASE_URL, connectionTimeoutMillis: 10000 });
      await applySchema(p);                      // the tables, also the ones a newer version added
      pool = p; dbError = null;
      console.log(`database ready: ${process.env.PGDATABASE || "DATABASE_URL"} [login + sharing]`);
    } catch (e) {
      dbError = String(e.message || e);
      console.error(`cannot use the database (${dbError}); checking again on the next request` +
                    (process.env.PGHOST === "127.0.0.1" && process.env.PGPORT === "5433" ? " (docker compose up -d?)" : ""));
    } finally { dbConnecting = null; }
  })();
  return dbConnecting;
}
/** Waits for the database when one is configured: the first connection, or a new try after a failure. */
async function ensureDb() {
  if (pool || !dbConfigured()) return;
  if (dbConnecting || !dbError || Date.now() - dbTriedAt > DB_RETRY_MS) await connectDb();
}
if (dbConfigured()) connectDb();                 // not awaited: the server listens at once
const installMode = () => !pool && !user && !dbConfigured();

function sendDbErrorPage(res) {
  const html = `<!doctype html><html lang="tr"><head><meta charset="utf-8"><title>XKT görüntüleyici · veritabanı</title>
<style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#202830;font:14px/1.5 "Segoe UI",sans-serif;color:#222}
div{background:#fff;border-radius:8px;padding:16px 20px;max-width:560px;box-shadow:0 2px 8px rgba(0,0,0,.35)}h1{font-size:16px;color:#1f5f8b;margin:0 0 8px}
code{background:#f1f3f5;padding:1px 4px;border-radius:3px}ul{padding-left:18px;color:#555}a{color:#1f5f8b}</style></head><body><div>
<h1>Veritabanına bağlanılamıyor</h1><p><code>${esc(dbError || "bağlanıyor...")}</code></p>
<ul><li>PostgreSQL çalışıyor mu? Sunucunun yanındaki <code>.env</code> dosyasındaki PGHOST, PGPORT, PGDATABASE, PGUSER, PGPASSWORD ve PGSSLMODE doğru mu?</li>
<li>Docker ile: <code>docker compose up -d</code>.</li>
<li>Ayarları yeniden girmek için <code>.env</code> dosyasındaki PG* satırlarını silip sunucuyu yeniden başlatın: kurulum sihirbazı (/install) tekrar açılır.</li></ul>
<p>Sunucu ${DB_RETRY_MS / 1000} saniyede bir yeniden dener. <a href="">Yeniden dene</a></p></div></body></html>`;
  res.writeHead(503, { "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store", "Retry-After": String(DB_RETRY_MS / 1000) });
  res.end(html);
}
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;");

// ------------------------------------------------------------------------------------------- install
// The wizard (viewer/install.html) tries the database and the mail settings, then /api/install writes them to .env,
// creates the tables and the first administrator and switches this running server to database mode.
const DB_KEYS = { host: "PGHOST", port: "PGPORT", database: "PGDATABASE", user: "PGUSER", password: "PGPASSWORD", ssl: "PGSSLMODE" };
const SSL_MODES = ["disable", "no-verify", "require"];   // the PGSSLMODE values pg understands (no-verify: any certificate)
/** host may also be a socket directory (/var/run/postgresql): pg_hba.conf often allows only those "local" connections. */
function cleanDbSettings(d) {
  if (!d || typeof d !== "object") throw bad("veritabanı ayarları eksik");
  const s = { host: text(d.host, 255) || "127.0.0.1", port: Number(d.port) || 5432, database: text(d.database, 64), user: text(d.user, 64),
              password: String(d.password ?? ""), ssl: SSL_MODES.includes(d.ssl) ? d.ssl : "disable" };
  if (!s.database || !s.user) throw bad("Veritabanı adı ve kullanıcı gerekli.");
  return s;
}
/** The pg Pool options for the settings (ssl: the mode as pg wants it). */
const poolOptions = ({ ssl, ...rest }) => ({ ...rest, ssl: ssl === "disable" ? false : ssl === "no-verify" ? { rejectUnauthorized: false } : true });
const cleanMailSettings = (m) => (m && typeof m === "object" && text(m.host, 255)
  ? { host: text(m.host, 255), port: Number(m.port) || 587, secure: m.secure === true, user: text(m.user, 255), pass: String(m.pass ?? ""),
      from: text(m.from, 255) }
  : null);

/** Keeps the other lines of .env (e.g. POSTGRES_PASSWORD of docker-compose) and sets `values` (KEY -> value). */
function writeEnv(values) {
  let lines = [];
  try { lines = fs.readFileSync(envFile, "utf8").split(/\r?\n/); } catch { /* new file */ }
  const quote = (v) => (/[\s#"']/.test(v) ? JSON.stringify(v) : v);
  const left = new Map(Object.entries(values));
  lines = lines.map((l) => {
    const m = /^\s*([A-Z0-9_]+)\s*=/.exec(l);
    if (!m || !left.has(m[1])) return l;
    const v = left.get(m[1]); left.delete(m[1]);
    return `${m[1]}=${quote(v)}`;
  });
  while (lines.length && lines[lines.length - 1] === "") lines.pop();
  if (left.size) lines.push(...(lines.length ? [""] : []), "# written by the install wizard (/install)");
  for (const [k, v] of left) lines.push(`${k}=${quote(v)}`);
  fs.writeFileSync(envFile, lines.join("\n") + "\n");
}

async function installDbTest(req, res) {
  let p = null;
  try {
    p = await openPool(poolOptions(cleanDbSettings(await readBody(req, 4096))));
    const version = (await p.query("show server_version")).rows[0].server_version;
    const hasUsers = (await p.query("select 1 from information_schema.tables where table_schema = 'public' and table_name = 'users'")).rows.length > 0;
    const userCount = hasUsers ? Number((await p.query("select count(*) from users")).rows[0].count) : 0;
    sendJson(res, 200, { version: "PostgreSQL " + version, hasUsers, userCount });
  } catch (e) {
    sendJson(res, e.status || 400, { error: String(e.message || e) });
  } finally {
    if (p) await p.end().catch(() => {});
  }
}

async function installMailTest(req, res) {
  try {
    const body = await readBody(req, 4096);
    const settings = cleanMailSettings(body);
    if (!settings) throw bad("SMTP sunucusu gerekli.");
    await mail.sendTest(settings, text(body.to, 255));
    sendJson(res, 200, {});
  } catch (e) {
    sendJson(res, e.status || 400, { error: String(e.message || e) });
  }
}

async function install(req, res) {
  let p = null;
  try {
    const body = await readBody(req, 16384);
    const db = cleanDbSettings(body.db), smtp = cleanMailSettings(body.mail), admin = body.admin || {};
    const username = text(admin.username, 64);
    if (!/^[A-Za-z0-9._-]{3,64}$/.test(username)) throw bad("Yönetici kullanıcı adı: 3-64 harf, rakam, nokta, alt çizgi veya tire.");
    const password = cleanNewPassword(admin.password), email = cleanEmail(admin.email);
    p = await openPool(poolOptions(db));
    const applied = await applySchema(p);
    const { rows } = await p.query("select 1 from users where lower(username) = lower($1)", [username]);
    if (rows.length) throw bad(`"${username}" adlı kullanıcı bu veritabanında zaten var; başka bir ad seçin ya da giriş yapın.`);
    await p.query("insert into users (username, password_hash, display_name, email, is_admin) values ($1, $2, $3, $4, true)",
                  [username, hashPassword(password), text(admin.displayName, 120), email]);
    const values = Object.fromEntries(Object.entries(DB_KEYS).map(([k, env]) => [env, String(db[k])]));
    const smtpValues = smtp ? { SMTP_HOST: smtp.host, SMTP_PORT: String(smtp.port), SMTP_SECURE: String(smtp.secure), SMTP_USER: smtp.user,
                                SMTP_PASS: smtp.pass, SMTP_FROM: smtp.from }
                            : Object.fromEntries(mail.SMTP_KEYS.map((k) => [k, ""]));
    Object.assign(values, smtpValues);
    writeEnv(values);
    Object.assign(process.env, values);          // this running server: database mode from now on
    pool = p; p = null;
    console.log(`installed: database ${db.database} at ${db.host}:${db.port}, administrator ${username}, settings in ${envFile}`);
    sendJson(res, 200, { applied });
  } catch (e) {
    sendJson(res, e.status || 500, { error: e.code === "EACCES" || e.code === "EPERM" ? `.env yazılamadı (${envFile}): klasör yazılabilir olmalı.`
                                                                                       : String(e.message || e) });
  } finally {
    if (p) await p.end().catch(() => {});
  }
}

// Sessions are rows of the sessions table (db/init/004-sessions.sql), so a restart or a hosting panel recycling the
// process keeps everybody logged in; the Map is a cache in front of it.  The cookie holds a random token.
const SESSION_MS = 12 * 3600 * 1000;
const SESSION_SAVE_MS = 10 * 60 * 1000;   // a session in use is extended; the row is updated at most this often
const SESSION_CHECK_MS = 60 * 1000;       // a cached session is checked against the table at most this often (revoked elsewhere)
const sessions = new Map();          // token -> { userId, username, displayName, email, isAdmin, expires, saved, checked }
const dbQuiet = (sql, params) => pool?.query(sql, params).catch((e) => console.error("session store:", e.message || e));
const dropSessions = (userId) => {
  for (const [t, s] of sessions) if (s.userId === userId) sessions.delete(t);
  dbQuiet("delete from sessions where user_id = $1", [userId]);
};
const sessionRow = (u, expires) => ({ userId: Number(u.id), username: u.username, displayName: u.display_name, email: u.email,
                                      isAdmin: u.is_admin, expires, saved: expires, checked: Date.now() });
const publicUser = (s) => ({ username: s.username, displayName: s.displayName, email: s.email, isAdmin: s.isAdmin });
const cookiesOf = (req) => Object.fromEntries(String(req.headers.cookie || "").split(";")
  .map((c) => c.trim().split("=")).filter(([k, v]) => k && v !== undefined).map(([k, ...v]) => [k, v.join("=")]));
async function sessionOf(req) {
  const token = cookiesOf(req).xkt_session;
  if (!token || !/^[A-Za-z0-9_-]{16,64}$/.test(token)) return null;
  let s = sessions.get(token);
  if (s && s.expires < Date.now()) { sessions.delete(token); s = null; }
  if (s && pool && Date.now() - s.checked > SESSION_CHECK_MS) {   // revoked by another process? the table decides
    try {
      const { rows } = await pool.query("select 1 from sessions where token = $1 and expires_at > now()", [token]);
      if (!rows.length) { sessions.delete(token); return null; }
      s.checked = Date.now();
    } catch (e) { s.checked = Date.now(); console.error("session store:", e.message || e); }   // database unreachable: keep the cached session, retry in a minute
  }
  if (!s && pool) {                              // not cached (another process, or a restart): the table knows it
    try {
      const { rows } = await pool.query(
        `select s.expires_at, u.id, u.username, u.display_name, u.email, u.is_admin, u.is_active
           from sessions s join users u on u.id = s.user_id where s.token = $1`, [token]);
      const r = rows[0];
      if (!r || !r.is_active || new Date(r.expires_at).getTime() < Date.now()) return null;
      s = sessionRow(r, new Date(r.expires_at).getTime());
      sessions.set(token, s);
    } catch (e) { console.error("session store:", e.message || e); return null; }
  }
  if (!s) return null;
  s.expires = Date.now() + SESSION_MS;           // in use: it stays
  if (s.expires - s.saved > SESSION_SAVE_MS) {   // written back now and then, not on every request
    s.saved = s.expires;
    dbQuiet("update sessions set expires_at = to_timestamp($2 / 1000.0) where token = $1", [token, s.expires]);
  }
  return s;
}
function setSessionCookie(req, res, token, maxAge) {
  const secure = String(req.headers["x-forwarded-proto"] || "").split(",")[0].trim() === "https";
  res.setHeader("Set-Cookie", `xkt_session=${token}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${maxAge}${secure ? "; Secure" : ""}`);
}
const delay = (ms) => new Promise((r) => setTimeout(r, ms));

// Login attempt limit: 5 wrong passwords per 15 minutes per user name and per client address, counted in this process
// only (a restart forgets them); further tries answer 429 with Retry-After until the oldest failure leaves the window.
// An attempt is recorded before the password is checked (so parallel requests cannot pass together) and taken back on success.
// A server error after that reservation (the database query or the session insert fails) leaves one counted attempt.
const loginThrottle = createThrottle();
async function login(req, res) {
  try {
    const body = await readBody(req, 4096);
    const username = String(body.username ?? "").trim().slice(0, 64);
    const given = String(body.password ?? "");
    const keys = ["u:" + username.toLowerCase(), "a:" + clientAddress(req)];
    const wait = Math.max(...keys.map((k) => { const c = loginThrottle.check(k); return c.blocked ? c.retryAfterSeconds : 0; }));
    if (wait) {
      res.setHeader("Retry-After", wait);
      return sendJson(res, 429, { error: `Çok fazla deneme: ${Math.ceil(wait / 60)} dakika sonra yeniden deneyin.` });
    }
    keys.forEach((k) => loginThrottle.fail(k)); // reserved before the first await, so a parallel burst cannot slip past the check
    const { rows } = await pool.query(
      "select id, username, display_name, email, is_admin, password_hash, is_active from users where lower(username) = lower($1)", [username]);
    const u = rows[0];
    const ok = u ? verifyPassword(given, u.password_hash) && u.is_active : (verifyPassword(given, DUMMY_HASH), false);
    if (!ok) { await delay(500); return sendJson(res, 401, { error: "Kullanıcı adı veya parola yanlış." }); }
    loginThrottle.clear(keys[0]);
    loginThrottle.release(keys[1]);
    for (const [t, s] of sessions) if (s.expires < Date.now()) sessions.delete(t);
    const token = crypto.randomBytes(24).toString("base64url");
    const session = sessionRow(u, Date.now() + SESSION_MS);
    await pool.query("insert into sessions (token, user_id, expires_at) values ($1, $2, to_timestamp($3 / 1000.0))", [token, session.userId, session.expires]);
    dbQuiet("delete from sessions where expires_at < now()");
    sessions.set(token, session);
    setSessionCookie(req, res, token, SESSION_MS / 1000);
    await pool.query("update users set last_login_at = now() where id = $1", [u.id]);
    sendJson(res, 200, publicUser(session));
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// ----------------------------------------------------------------------------- the user's own account
const cleanEmail = (v) => {
  const e = text(v, 255);
  if (e && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e)) throw bad("E-posta adresi geçersiz.");
  return e;
};
const cleanNewPassword = (v) => {
  const p = String(v ?? "");
  if (p.length < 6 || p.length > 200) throw bad("Parola en az 6 karakter olmalı.");
  return p;
};

/** { displayName, email, newPassword?, password? }: the name and address always; the password only with the current
 *  one (`password`).  Every session of the user learns the new name and address. */
async function updateAccount(req, res, session) {
  try {
    const body = await readBody(req, 4096);
    const displayName = text(body.displayName, 120), email = cleanEmail(body.email);
    const sets = ["display_name = $2", "email = $3"], values = [session.userId, displayName, email];
    if (body.newPassword !== undefined && body.newPassword !== "") {
      const { rows } = await pool.query("select password_hash from users where id = $1", [session.userId]);
      if (!rows.length || !verifyPassword(String(body.password ?? ""), rows[0].password_hash))
        throw Object.assign(new Error("Mevcut parola yanlış."), { status: 403 });
      values.push(hashPassword(cleanNewPassword(body.newPassword)));
      sets.push(`password_hash = $${values.length}`);
    }
    await pool.query(`update users set ${sets.join(", ")} where id = $1`, values);
    for (const s of sessions.values()) if (s.userId === session.userId) Object.assign(s, { displayName, email });
    sendJson(res, 200, publicUser(session));
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// ------------------------------------------------------------------------------------ administrators
// /admin (viewer/admin.html) lists the users; an administrator creates users, enables / disables them, changes their
// details and resets passwords.  A new or reset password is made here and e-mailed to the user (db/mail.mjs); when
// the mail cannot go (no SMTP, an error) the answer carries the password so the administrator can pass it on.
const PASSWORD_CHARS = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789";
const newPassword = () => Array.from(crypto.randomBytes(10), (b) => PASSWORD_CHARS[b % PASSWORD_CHARS.length]).join("");
const siteUrl = (req) => {
  const proto = String(req.headers["x-forwarded-proto"] || "http").split(",")[0].trim();
  const host = String(req.headers["x-forwarded-host"] || req.headers.host || "localhost").split(",")[0].trim();
  return `${proto}://${host}/`;
};
const userRow = (r) => ({ id: Number(r.id), username: r.username, displayName: r.display_name, email: r.email,   // bigint id: text from pg
                          isAdmin: r.is_admin, isActive: r.is_active, createdAt: r.created_at, lastLoginAt: r.last_login_at });
const USER_COLUMNS = "id, username, display_name, email, is_admin, is_active, created_at, last_login_at";

/** Mails the password to the user; the answer says whether it went, and carries the password when it did not. */
async function credentialsResult(req, user, password, reason) {
  try {
    await mail.sendCredentials({ to: user.email, username: user.username, password, siteUrl: siteUrl(req), reason });
    return { user, mailed: true };
  } catch (e) {
    return { user, mailed: false, mailError: String(e.message || e), password };
  }
}

async function listUsers(res) {
  const { rows } = await pool.query(`select ${USER_COLUMNS} from users order by lower(username)`);
  sendJson(res, 200, { users: rows.map(userRow), mailConfigured: mail.configured() });
}

/** { username, displayName, email, isAdmin, password? }: the password is made when not given; it is mailed. */
async function createUser(req, res) {
  try {
    const body = await readBody(req, 4096);
    const username = text(body.username, 64);
    if (!/^[A-Za-z0-9._-]{3,64}$/.test(username)) throw bad("Kullanıcı adı: 3-64 harf, rakam, nokta, alt çizgi veya tire.");
    const email = cleanEmail(body.email);
    const password = body.password ? cleanNewPassword(body.password) : newPassword();
    const { rows } = await pool.query(
      `insert into users (username, password_hash, display_name, email, is_admin) values ($1, $2, $3, $4, $5) returning ${USER_COLUMNS}`,
      [username, hashPassword(password), text(body.displayName, 120), email, body.isAdmin === true]);
    sendJson(res, 200, await credentialsResult(req, userRow(rows[0]), password, "created"));
  } catch (e) {
    if (e.code === "23505") return sendJson(res, 409, { error: "Bu kullanıcı adı zaten var." });
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

/** { displayName?, email?, isActive?, isAdmin? } of user `id`; an administrator cannot disable or demote himself. */
async function updateUser(req, res, session, id) {
  try {
    const body = await readBody(req, 4096);
    const sets = [], values = [id];
    const set = (column, value) => { values.push(value); sets.push(`${column} = $${values.length}`); };
    if (body.displayName !== undefined) set("display_name", text(body.displayName, 120));
    if (body.email !== undefined) set("email", cleanEmail(body.email));
    if (typeof body.isActive === "boolean") set("is_active", body.isActive);
    if (typeof body.isAdmin === "boolean") set("is_admin", body.isAdmin);
    if (!sets.length) throw bad("değiştirilecek alan yok");
    if (id === session.userId && (body.isActive === false || body.isAdmin === false)) throw bad("Kendi hesabınızı pasif yapamaz veya yönetici yetkinizi kaldıramazsınız.");
    const { rows } = await pool.query(`update users set ${sets.join(", ")} where id = $1 returning ${USER_COLUMNS}`, values);
    if (!rows.length) return sendJson(res, 404, { error: "Kullanıcı yok." });
    const u = userRow(rows[0]);
    if (!u.isActive) dropSessions(u.id);
    for (const s of sessions.values()) if (s.userId === u.id) Object.assign(s, { displayName: u.displayName, email: u.email, isAdmin: u.isAdmin });
    sendJson(res, 200, { user: u });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

/** The open sessions of all users (never the tokens); `current` marks the caller's own. */
async function listSessions(req, res) {
  const { rows } = await pool.query(
    `select s.token, s.user_id, s.created_at, s.expires_at, u.username, u.display_name
       from sessions s join users u on u.id = s.user_id where s.expires_at > now()
      order by s.created_at desc`);
  const mine = cookiesOf(req).xkt_session;
  sendJson(res, 200, rows.map((r) => ({ userId: Number(r.user_id), username: r.username, displayName: r.display_name,
    createdAt: r.created_at, expiresAt: r.expires_at, current: r.token === mine })));
}

/** { userId } ends the sessions of that user, { all: true } those of every user; the caller's own session is kept in
 *  both cases. Answers { removed }. */
async function revokeSessions(req, res) {
  try {
    const body = await readBody(req, 1024);
    const mine = cookiesOf(req).xkt_session;
    let result;
    if (body.all === true) {
      result = await pool.query("delete from sessions where token <> $1", [mine]);
      for (const t of [...sessions.keys()]) if (t !== mine) sessions.delete(t);
    } else if (Number.isInteger(body.userId)) {
      result = await pool.query("delete from sessions where user_id = $1 and token <> $2", [body.userId, mine]);
      for (const [t, s] of sessions) if (s.userId === body.userId && t !== mine) sessions.delete(t);
    } else throw bad("userId veya all gerekli");
    sendJson(res, 200, { removed: result.rowCount });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

/** { password? } for user `id`: a new password (made when not given), mailed; the user's sessions end. */
async function resetPassword(req, res, id) {
  try {
    const body = await readBody(req, 4096);
    const password = body.password ? cleanNewPassword(body.password) : newPassword();
    const { rows } = await pool.query(`update users set password_hash = $2 where id = $1 returning ${USER_COLUMNS}`, [id, hashPassword(password)]);
    if (!rows.length) return sendJson(res, 404, { error: "Kullanıcı yok." });
    dropSessions(id);
    sendJson(res, 200, await credentialsResult(req, userRow(rows[0]), password, "reset"));
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

async function logout(req, res) {
  const token = cookiesOf(req).xkt_session;
  if (token) { sessions.delete(token); await dbQuiet("delete from sessions where token = $1", [token]); }   // awaited: the cookie must be dead when the answer arrives
  setSessionCookie(req, res, "", 0);
  sendJson(res, 200, {});
}

/** The shared view, only in its known shape: { files: [file ids], levels: [grouping keys], colors: { "#rrggbb": [ids] },
 *  hidden: [ids], selected: [ids], xray, camera: { eye, look, up, projection } }. */
function cleanView(v) {
  if (!v || typeof v !== "object" || Array.isArray(v)) throw bad("görünüm eksik");
  const ids = (list, max) => (Array.isArray(list) ? list : []).slice(0, max).map((s) => text(s, 300)).filter(Boolean);
  const files = ids(v.files, 500).filter((id) => /^x[0-9a-f]{1,40}$/.test(id));
  if (!files.length) throw bad("yüklü dosya yok: paylaşmak için önce dosya yükleyin");
  const colors = {};
  if (v.colors && typeof v.colors === "object" && !Array.isArray(v.colors)) {
    for (const [hex, list] of Object.entries(v.colors).slice(0, 200)) {
      const l = /^#[0-9a-f]{6}$/.test(hex) ? ids(list, 100000) : [];
      if (l.length) colors[hex] = l;
    }
  }
  const vec = (a) => (Array.isArray(a) && a.length === 3 && a.every(Number.isFinite) ? a.map(Number) : null);
  const cam = v.camera && typeof v.camera === "object" ? v.camera : {};
  const camera = vec(cam.eye) && vec(cam.look) && vec(cam.up)
    ? { eye: vec(cam.eye), look: vec(cam.look), up: vec(cam.up), projection: cam.projection === "ortho" ? "ortho" : "perspective" } : null;
  return { files, levels: ids(v.levels, 10), colors, hidden: ids(v.hidden, 200000), selected: ids(v.selected, 10000),
           xray: v.xray === true, camera };
}

async function createShare(req, res, session) {
  try {
    const body = await readBody(req, 8 * 1024 * 1024);
    const name = text(body.name, 120) || "Paylaşılan görünüm";
    const view = cleanView(body.view);
    const token = crypto.randomBytes(18).toString("base64url");
    await pool.query("insert into shared_views (token, owner_id, name, view) values ($1, $2, $3, $4)", [token, session.userId, name, view]);
    sendJson(res, 200, { token, name, url: "/?share=" + token });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

async function getShare(res, token) {
  const { rows } = await pool.query(
    "select s.name, s.view, s.created_at, coalesce(nullif(u.display_name, ''), u.username) as owner " +
    "from shared_views s join users u on u.id = s.owner_id where s.token = $1", [token]);
  if (!rows.length) return sendJson(res, 404, { error: "Paylaşılan görünüm bulunamadı: bağlantı yanlış ya da silinmiş." });
  const r = rows[0];
  sendJson(res, 200, { name: r.name, owner: r.owner, createdAt: r.created_at, view: r.view });
}

/** The signed-in user's own saved views, newest first. */
async function listViews(res, session) {
  const { rows } = await pool.query(
    "select token, name, created_at from shared_views where owner_id = $1 order by created_at desc limit 200", [session.userId]);
  sendJson(res, 200, rows.map((r) => ({ token: r.token, name: r.name, createdAt: r.created_at, url: "/?share=" + r.token })));
}

/** Deletes one of the signed-in user's own saved views; someone else's (or a missing) token is a 404. */
async function deleteView(res, session, token) {
  const r = await pool.query("delete from shared_views where token = $1 and owner_id = $2", [token, session.userId]);
  if (!r.rowCount) return sendJson(res, 404, { error: "Kayıtlı görünüm bulunamadı." });
  sendJson(res, 200, { ok: true });
}

// ------------------------------------------------------------------------------------------ settings
// the hover information every user sees until he sets his own (same file and shape as the iModel viewer)
const settingsFile = path.resolve(args.settings || path.join(modelsDir, "viewer-settings.json"));

/** Only the known shape is stored: { tooltip: { enabled, hideEmpty, fields: [{ key, label }] },
 *  panel: { hideEmpty, more, fields }, palette: [{ name, color: "#rrggbb" }] } (hover box, attributes panel, the
 *  saved colours of the colour window).  A request may carry any of them; the parts already on the server are kept. */
function cleanFields(t) {
  const fields = (Array.isArray(t.fields) ? t.fields : []).slice(0, 60)
    .map((f) => ({ key: String(f?.key ?? "").trim().slice(0, 120), label: String(f?.label ?? "").trim().slice(0, 120) }))
    .filter((f) => f.key).map((f) => ({ key: f.key, label: f.label || f.key }));
  return { enabled: t.enabled !== false, hideEmpty: t.hideEmpty !== false, more: t.more === true, fields };
}
/** Names of the attributes the Excel add-in looks models up by: trimmed, at most 64 characters, no duplicates, at most 50. */
function cleanKeyAttributes(list) {
  const tooBig = Object.assign(new Error("keyAttributes: en çok 50 ad, her biri en çok 64 karakter"), { status: 400 });
  if (list.some((n) => typeof n !== "string")) throw tooBig;
  const names = [...new Set(list.map((n) => n.trim()).filter(Boolean))];
  if (names.length > 50 || names.some((n) => n.length > 64)) throw tooBig;
  if (!names.length) throw Object.assign(new Error("keyAttributes needs at least one name"), { status: 400 });
  return names;
}
/** The Excel add-in: { store } is the shared-folder catalog (a UNC path such as \\server\addins) the catalog
 *  template points Excel at; trimmed, at most 255 characters, may be empty (no catalog: sideload templates only). */
function cleanAddin(v) {
  const store = v.store ?? "";
  if (typeof store !== "string" || store.trim().length > 255)
    throw Object.assign(new Error("addin.store: metin, en çok 255 karakter"), { status: 400 });
  return { store: store.trim() };
}
function cleanPalette(list) {
  return list.slice(0, 200)
    .map((c) => ({ name: String(c?.name ?? "").trim().slice(0, 80), color: String(c?.color ?? "").trim().toLowerCase() }))
    .filter((c) => /^#[0-9a-f]{6}$/.test(c.color)).map((c) => ({ name: c.name || c.color, color: c.color }));
}
const SETTING_PARTS = {
  tooltip: { given: (v) => !!v && typeof v === "object" && !Array.isArray(v), clean: cleanFields },
  panel: { given: (v) => !!v && typeof v === "object" && !Array.isArray(v), clean: cleanFields },
  palette: { given: Array.isArray, clean: cleanPalette },
  keyAttributes: { given: Array.isArray, clean: cleanKeyAttributes },
  addin: { given: (v) => !!v && typeof v === "object" && !Array.isArray(v), clean: cleanAddin },
};
function cleanSettings(body, saved) {
  const out = {};
  for (const [part, { given, clean }] of Object.entries(SETTING_PARTS)) {
    if (given(body?.[part])) out[part] = clean(body[part]);
    else if (given(saved?.[part])) out[part] = clean(saved[part]);
  }
  if (!Object.entries(SETTING_PARTS).some(([part, { given }]) => given(body?.[part])))
    throw Object.assign(new Error("tooltip, panel, palette, keyAttributes or addin settings expected"), { status: 400 });
  if (out.tooltip) delete out.tooltip.more;
  return out;
}
const readSaved = () => { try { return JSON.parse(fs.readFileSync(settingsFile, "utf8")); } catch { return {}; } };

// ---------------------------------------------------------------------------------------- attribute index
// Which model files contain a given attribute value (db/xkt-index.mjs); kept fresh with every scan of the folder.
const DEFAULT_KEY_ATTRIBUTES = ["Pipeline Reference", "Unique Spool", "SpoolNumber", "ISOKEY-Unique", "ISOKEY-SPL", "TestPackage",
  "UniqueNumbers", "Test Company", "Montage Company", "CWA"];
const indexFile = path.resolve(args.index || path.join(modelsDir, "attribute-index.json"));
const keyAttributes = () => { const k = readSaved().keyAttributes; return Array.isArray(k) && k.length ? k : DEFAULT_KEY_ATTRIBUTES; };
let attrIndex = loadIndex(indexFile);
let lastIndexMs = 0;
const MAX_FIND_ROWS = 500;

/** Files in the index that were read (unreadable ones are recorded too, as failed). */
const indexedCount = () => Object.values(attrIndex?.files || {}).filter((f) => !f.failed).length;

/** Brings the index up to date with the scanned files.  Nothing is built or saved when the key list and the files
 *  (ids and mtimes) are those of the current index; `full` reads every file again.  A build runs in the background
 *  (yielding to requests; one at a time) and replaces the index when done: returns its promise, or null when nothing
 *  had to be built.  Requests keep using the previous index meanwhile; api/find answers 503 while there is none. */
let indexBuild = null;
let indexProgress = null;            // { done, total } while a build runs
let lastModelRequest = 0;            // a model download in the last seconds pauses the build (the disk is theirs)
function refreshIndex({ full = false } = {}) {
  const files = [...index].map(([id, e]) => ({ id, full: e.full, mtime: e.mtime }));
  const keys = keyAttributes();
  if (!full && indexUpToDate(attrIndex, files, keys)) return null;
  if (indexBuild) return indexBuild;           // a later change is picked up by the next scan
  const t0 = Date.now();
  const total = files.length;
  indexBuild = buildIndexAsync({ files, keyAttributes: keys, previous: full ? undefined : attrIndex }, {
    pauseWhile: () => Date.now() - lastModelRequest < 2000,
    checkpoint: (partial, n) => {                // saved and used at once; an interrupted build resumes from here
      attrIndex = partial;
      indexProgress = { done: n, total };
      try { saveIndex(indexFile, partial); } catch (e) { console.error("cannot save the attribute index:", e.message || e); }
      console.log(`attribute index: ${n} / ${total} files...`);
    },
  })
    .then((built) => {
      attrIndex = built;
      try { saveIndex(indexFile, attrIndex); } catch (e) { console.error("cannot save the attribute index:", e.message || e); }
      lastIndexMs = Date.now() - t0;
      console.log(`attribute index: ${indexedCount()} files, ${lastIndexMs} ms`);
    })
    .catch((e) => console.error("attribute index failed:", e.message || e))
    .finally(() => { indexBuild = null; indexProgress = null; });
  return indexBuild;
}

/** What the admin page shows: the files indexed, whether a build runs (and how far), when the index was built. */
const indexStatus = () => ({
  files: indexedCount(), total: index.size, building: !!indexBuild, progress: indexProgress,
  builtAt: attrIndex?.builtAt ?? null, ms: lastIndexMs, failed: attrIndex ? failedCount(attrIndex) : 0,
});

// ------------------------------------------------------------------------- attribute updates from Excel
const updatesFile = path.resolve(args.updates || path.join(modelsDir, "attribute-updates.json"));
const text = (v, n) => String(v ?? "").trim().slice(0, n);
const bad = (message) => Object.assign(new Error(message), { status: 400 });

/** { updates: [{ name, file, sheet, date, prefix, keys: [{ column, attr }], fields: [{ column, attr }], rows }] }:
 *  keys name model attributes, fields the attributes the viewer adds ("<prefix> · <column>"); a row holds the key
 *  cells and then the field cells, in that order, as text. */
function cleanUpdates(body) {
  if (!Array.isArray(body?.updates)) throw bad("updates expected");
  if (body.updates.length > 50) throw bad("at most 50 updates");
  const pairs = (list, max) => (Array.isArray(list) ? list : []).slice(0, max)
    .map((p) => ({ column: text(p?.column, 200), attr: text(p?.attr, 120) })).filter((p) => p.column && p.attr);
  return {
    updates: body.updates.map((u, i) => {
      const keys = pairs(u?.keys, 5), fields = pairs(u?.fields, 300);
      if (!keys.length || !fields.length) throw bad(`update ${i + 1}: key and attribute columns expected`);
      const width = keys.length + fields.length;
      const rows = (Array.isArray(u.rows) ? u.rows : []).filter(Array.isArray)
        .map((r) => Array.from({ length: width }, (_, j) => text(r[j], 4000)));
      return { name: text(u.name, 200) || `Excel ${i + 1}`, file: text(u.file, 260), sheet: text(u.sheet, 120),
               date: text(u.date, 40), prefix: text(u.prefix, 60) || "Excel", keys, fields, rows };
    }),
  };
}
const readUpdates = () => { try { return JSON.parse(fs.readFileSync(updatesFile, "utf8")); } catch { return { updates: [] }; } };

/** Writes `data` as JSON through a temporary file (a reader never sees half a file). */
function writeJson(file, data) {
  const tmp = file + ".tmp";
  try {
    fs.writeFileSync(tmp, JSON.stringify(data, null, 1));
    fs.renameSync(tmp, file);
  } catch (e) {
    throw Object.assign(new Error(`cannot write ${path.basename(file)} (${e.code || e.message}); is the folder read-only?`), { status: 500 });
  }
}

function readBody(req, limit) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const parts = [];
    req.on("data", (chunk) => {
      size += chunk.length;
      if (size > limit) { reject(Object.assign(new Error("request too large"), { status: 413 })); req.destroy(); return; }
      parts.push(chunk);
    });
    req.on("end", () => {
      try { resolve(JSON.parse(Buffer.concat(parts).toString("utf8") || "{}")); }
      catch { reject(Object.assign(new Error("JSON expected"), { status: 400 })); }
    });
    req.on("error", reject);
  });
}

async function saveUpdates(req, res) {
  try {
    const clean = cleanUpdates(await readBody(req, 64 * 1024 * 1024));
    writeJson(updatesFile, clean);
    sendJson(res, 200, { ...clean, scope: "all" });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// With a login every user has a folder of their own on the server, <users dir>/<username>/ (--users, USERS_DIR, default
// public/ next to server.mjs), and the Excel list is kept there as attribute-updates.json; scope tells the viewer which
// list it got.  The folder is made on the first save; a .htaccess in the users dir keeps Apache from serving the files.
const usersDir = path.resolve(args.users || process.env.USERS_DIR || path.join(here, "public"));
function userFile(session, name) {
  const dir = path.join(usersDir, session.username.toLowerCase());
  if (!dir.startsWith(usersDir + path.sep)) throw Object.assign(new Error("bad user folder"), { status: 400 });
  fs.mkdirSync(dir, { recursive: true });
  const deny = path.join(usersDir, ".htaccess");
  if (!fs.existsSync(deny)) fs.writeFileSync(deny, "Require all denied\n");
  return path.join(dir, name);
}
function getUserUpdates(res, session) {
  try {
    let saved = { updates: [] };
    try { saved = JSON.parse(fs.readFileSync(userFile(session, "attribute-updates.json"), "utf8")); } catch { /* none yet */ }
    sendJson(res, 200, { updates: Array.isArray(saved.updates) ? saved.updates : [], scope: "user" });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}
async function saveUserUpdates(req, res, session) {
  try {
    const clean = cleanUpdates(await readBody(req, 64 * 1024 * 1024));
    writeJson(userFile(session, "attribute-updates.json"), clean);
    sendJson(res, 200, { ...clean, scope: "user" });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// With a database, the key list and the add-in settings (they change what every user's Excel matches) are for
// administrators only; the other settings keep their old rule.
async function saveSettings(req, res, session) {
  try {
    const body = await readBody(req, 256 * 1024);
    const guarded = body && typeof body === "object" && (Object.hasOwn(body, "keyAttributes") || Object.hasOwn(body, "addin"));
    if (pool && guarded && !session?.isAdmin) return sendJson(res, 403, { error: "yönetici yetkisi gerekli" });
    const clean = cleanSettings(body, readSaved());
    writeJson(settingsFile, clean);
    try { refreshIndex(); }              // a changed key list rebuilds the index (previous is ignored by buildIndex)
    catch (e) { console.error("cannot refresh the attribute index:", e.message || e); }
    sendJson(res, 200, clean);
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// ---------------------------------------------------------------------------------------------- tree
const MAX_DEPTH = 10;
const sha = (text, n) => crypto.createHash("sha1").update(text).digest("hex").slice(0, n);
const index = new Map();            // id -> { full, rel, bytes, mtime }  (every .xkt found by the last scan)

/** Scans the models folder: { name, path, folders: [...], items: [{ id, file, name, bytes }], bytes, count }. */
function scan({ full = false, index: withIndex = true } = {}) {
  index.clear();
  const walk = (dir, rel, depth) => {
    const node = { name: rel ? path.basename(dir) : "", path: rel, folders: [], items: [], bytes: 0, count: 0 };
    let entries = [];
    try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch { return node; }
    for (const e of entries.sort((a, b) => a.name.localeCompare(b.name, "tr"))) {
      if (e.name.startsWith(".") || e.name === "node_modules") continue;
      const full = path.join(dir, e.name);
      const childRel = rel ? `${rel}/${e.name}` : e.name;
      if (e.isDirectory() && depth < MAX_DEPTH) {
        const child = walk(full, childRel, depth + 1);
        if (child.count) { node.folders.push(child); node.bytes += child.bytes; node.count += child.count; }
      } else if (e.isFile() && e.name.toLowerCase().endsWith(".xkt")) {
        const id = "x" + sha(childRel, 14);
        const stat = fs.statSync(full);
        const bytes = stat.size;
        index.set(id, { full, rel: childRel, bytes, mtime: stat.mtimeMs });
        node.items.push({ id, file: e.name, name: e.name.replace(/\.xkt$/i, ""), bytes });
        node.bytes += bytes; node.count++;
      }
    }
    return node;
  };
  const tree = walk(modelsDir, "", 0);
  if (withIndex) refreshIndex({ full });
  return tree;
}
// The tree is scanned before the server listens; the attribute index (every .xkt is opened once on a fresh server)
// is built right after, so a hosting panel waiting for the port (Passenger) does not time out on a large model folder.
let lastTree = scan({ index: false });
function buildIndexAfterStart() {
  try { if (!refreshIndex()) console.log(`attribute index: ${indexedCount()} files (saved index is current)`); }
  catch (e) { console.error("attribute index failed:", e.message || e); }
}

const fileInfo = (id) => {
  const e = index.get(id);
  const file = e && path.basename(e.full);
  return e && { file, name: file.replace(/.xkt$/i, ""), bytes: e.bytes, path: e.rel };
};

// POST /api/find { rows: [{ header: cell, ... }] }: the model files containing the rows' key attribute values
async function findFiles(req, res) {
  try {
    const body = await readBody(req, 8 * 1024 * 1024);
    if (!Array.isArray(body.rows)) return sendJson(res, 400, { error: "rows dizisi gerekli" });
    if (body.rows.length > MAX_FIND_ROWS) return sendJson(res, 413, { error: `en çok ${MAX_FIND_ROWS} satır` });
    const rows = body.rows.map((r) => (r && typeof r === "object" && !Array.isArray(r) ? r : {}));
    const info = (id) => {
      const e = index.get(id);
      const file = e && path.basename(e.full);
      return e && { file, name: file.replace(/\.xkt$/i, ""), bytes: e.bytes, path: e.rel };
    };
    if (!attrIndex) return sendJson(res, 503, { error: "öznitelik dizini hazırlanıyor, az sonra yeniden deneyin" });
    sendJson(res, 200, { ...findResponse(attrIndex, rows, info), building: !!indexBuild });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// GET /api/index/values?attr=&q=&exact=&offset=&limit=: one page of the values stored under a key attribute
function indexValues(res, url) {
  try {
    if (!attrIndex) return sendJson(res, 503, { error: "öznitelik dizini hazırlanıyor, az sonra yeniden deneyin" });
    const p = url.searchParams;
    const page = queryIndexValues(attrIndex, {
      attr: p.get("attr") ?? "", q: p.get("q") ?? "", exact: p.get("exact") === "1" || p.get("exact") === "true",
      offset: p.get("offset") ?? 0, limit: p.get("limit") ?? 100,
    }, fileInfo);
    sendJson(res, 200, { ...page, building: !!indexBuild, builtAt: attrIndex.builtAt });
  } catch (e) {
    sendJson(res, e.status || 500, { error: String(e.message || e) });
  }
}

// POST /api/index/rebuild: reads every model again (no reuse of the saved index)
function rebuildIndex(res) {
  try {
    lastTree = scan({ index: false });   // the tree stays current too
    refreshIndex({ full: true });        // runs in the background (one already running is kept); poll /api/index/status
    sendJson(res, 202, { ...indexStatus(), building: true });
  } catch (e) {
    sendJson(res, 500, { error: String(e.message || e) });
  }
}

// GET /api/template.xlsx?mode=catalog|central|sideload: an empty workbook for the Excel add-in, a "Veri" sheet headed by the key
// attributes and the Ayarlar sheet with this server's address as the caller reached it (its real scheme: the XLL add-in also
// works over plain http); "catalog" also opens the task pane from addin.store.
async function sendTemplate(req, res, mode) {
  const files = { catalog: "model-sablon-katalog.xlsx", central: "model-sablon-merkezi.xlsx", sideload: "model-sablon.xlsx" };
  if (!xlsxWrite || (mode !== "sideload" && !ADDIN_ID)) return sendJson(res, 503, { error: "şablon modülü yok" });
  if (!files[mode]) return sendJson(res, 400, { error: "mode: catalog, central ya da sideload" });
  const { xlsxBlob, addinParts, settingsSheet } = xlsxWrite;
  const store = String(readSaved().addin?.store ?? "").trim();
  if (mode === "catalog" && !store) return sendJson(res, 400, { error: "katalog yolu ayarlı değil" });
  const blob = await xlsxBlob({
    sheets: [{ name: "Veri", rows: [keyAttributes()] }, settingsSheet(requestOrigin(req.headers, Boolean(req.socket?.encrypted)))],
    ...(mode === "catalog" ? addinParts({ store, manifestId: ADDIN_ID })
      : mode === "central" ? addinParts({ store: "EXCatalog", storeType: "EXCatalog", manifestId: ADDIN_ID }) : {}),
  });
  const body = Buffer.from(await blob.arrayBuffer());
  res.writeHead(200, { "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Content-Length": body.length,
                       "Content-Disposition": `attachment; filename="${files[mode]}"`,
                       "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff" });
  res.end(req.method === "HEAD" ? undefined : body);
}

// ------------------------------------------------------------------------------------------------ http
const sameText = (a, b) => {
  const ha = crypto.createHash("sha256").update(a).digest();
  const hb = crypto.createHash("sha256").update(b).digest();
  return crypto.timingSafeEqual(ha, hb);
};

function authorized(req) {
  const header = req.headers.authorization || "";
  if (!header.startsWith("Basic ")) return false;
  const [u, ...rest] = Buffer.from(header.slice(6), "base64").toString("utf8").split(":");
  return sameText(u, user) && sameText(rest.join(":"), password);
}

function sendFile(req, res, file, type, headers = {}) {
  const plan = planFile(fs.statSync(file), req.headers, req.method);
  res.writeHead(plan.status, { ...plan.headers, "Content-Type": type, "X-Content-Type-Options": "nosniff", ...headers });
  if (!plan.body) return res.end();
  fs.createReadStream(file, { start: plan.start, end: plan.end }).on("error", () => res.destroy()).pipe(res);
}

const sendJson = (res, status, body) => {
  const text = JSON.stringify(body);
  res.writeHead(status, { "Content-Type": "application/json; charset=utf-8", "Content-Length": Buffer.byteLength(text), "Cache-Control": "no-store" });
  res.end(text);
};

// Saving is for this site's own page only: another site open in the user's browser must not change what the server
// keeps.  The browser names the requester itself (Sec-Fetch-Site), which a proxy in front of this server (IIS, Plesk,
// nginx, iisnode) leaves alone even when it changes the Host; without it (an older browser, a tool) the Origin's host
// must be this host or the proxy's X-Forwarded-Host.  The body must be JSON too: a foreign page can send JSON only
// after a preflight, which this server never allows.
function sameOrigin(req) {
  const site = req.headers["sec-fetch-site"];
  if (site) return site === "same-origin";
  const origin = req.headers.origin;
  if (!origin) return true;
  let host;
  try { host = new URL(origin).host; } catch { return false; }
  return [req.headers.host, req.headers["x-forwarded-host"]].some((h) => h && String(h).split(",")[0].trim() === host);
}

const redirect = (res, to) => { res.writeHead(302, { Location: to, "Cache-Control": "no-store" }); res.end(); };

// ---- Excel add-in files (viewer/addin) ------------------------------------------------------------------------------
// A fixed allow-list, so no path from the request ever reaches the file system.  The manifest is the only file that is
// filled in: {{ORIGIN}} becomes the host the caller used, always https except for this machine (db/addin-origin.mjs).
const ADDIN_FILES = {
  "taskpane.html": "text/html; charset=utf-8", "taskpane.js": "application/javascript; charset=utf-8",
  "addin-logic.mjs": "application/javascript; charset=utf-8",
  "icon-16.png": "image/png", "icon-32.png": "image/png", "icon-64.png": "image/png", "icon-80.png": "image/png",
};
// Downloads, kept in viewer/addin/dist: the manifest-free (XLL) add-in that addin-xll/build.bat packs.
const ADDIN_DOWNLOADS = {
  "K-Tech_addons.zip": { file: path.join("dist", "K-Tech_addons.zip"), type: "application/zip" },
  // The version of that package, one line like "1.1.0": the viewer inside the add-in compares it with its own (inline, no download).
  "version.txt": { file: path.join("dist", "version.txt"), type: "text/plain; charset=utf-8", inline: true },
};
const xmlEscape = (v) => String(v).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
function serveAddin(req, res, route) {
  const name = route.slice("/addin/".length);
  if (name === "manifest.xml") {
    const xml = fs.readFileSync(path.join(pageDir, "addin", "manifest.xml"), "utf8").replaceAll("{{ORIGIN}}", xmlEscape(addinOrigin(req.headers)));
    res.writeHead(200, { "Content-Type": "application/xml; charset=utf-8", "Content-Length": Buffer.byteLength(xml),
                         "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff" });
    res.end(req.method === "HEAD" ? undefined : xml);
    return true;
  }
  if (Object.hasOwn(ADDIN_DOWNLOADS, name)) {
    const { file, type, inline } = ADDIN_DOWNLOADS[name], full = path.join(pageDir, "addin", file);
    if (!fs.existsSync(full)) { sendJson(res, 404, { error: "paket yok" }); return true; }
    sendFile(req, res, full, type, inline ? { "Cache-Control": "no-store" } : { "Content-Disposition": `attachment; filename="${name}"` });
    return true;
  }
  if (!Object.hasOwn(ADDIN_FILES, name)) return false;
  sendFile(req, res, path.join(pageDir, "addin", name), ADDIN_FILES[name]);
  return true;
}

const server = http.createServer(async (req, res) => {
  if (user && !authorized(req)) {
    setTimeout(() => { res.writeHead(401, { "WWW-Authenticate": 'Basic realm="pyiviewcad"' }); res.end(); }, 500);
    return;
  }
  const url = new URL(req.url, "http://localhost");
  const route = decodeURIComponent(url.pathname);
  if (req.method === "POST") {                   // every POST: this site's own page, JSON
    if (!sameOrigin(req)) return sendJson(res, 403, { error: "foreign origin" });
    if (!/^application\/json(;|$)/i.test(req.headers["content-type"] || "")) return sendJson(res, 415, { error: "JSON expected" });
  }
  if (route === "/i18n.js" && req.method !== "POST")   // the languages: every page, also the login and install pages
    return sendFile(req, res, path.join(pageDir, "i18n.js"), "application/javascript; charset=utf-8");
  if (route.startsWith("/addin/") && (req.method === "GET" || req.method === "HEAD")) {   // Excel add-in: manifest and task pane, no session, no data
    const sent = serveAddin(req, res, route);
    if (sent) return;
  }
  await ensureDb();
  if (!pool && dbConfigured()) {                 // configured, not reachable: say so instead of a bare error
    if (route.startsWith("/api/")) return sendJson(res, 503, { error: "Veritabanına bağlanılamıyor: " + (dbError || "bağlanıyor") });
    return sendDbErrorPage(res);
  }
  if (installMode()) {                           // not set up yet: only the wizard
    if (route === "/install") return sendFile(req, res, installFile, "text/html; charset=utf-8");
    if (req.method === "POST" && route === "/api/install/db") return installDbTest(req, res);
    if (req.method === "POST" && route === "/api/install/mail") return installMailTest(req, res);
    if (req.method === "POST" && route === "/api/install") return install(req, res);
    if (route.startsWith("/api/")) return sendJson(res, 503, { error: "kurulum yapılmadı: /install" });
    return redirect(res, "/install");
  }
  if (pool) {                                    // database: log in first, then the viewer and the shares
    const session = await sessionOf(req);
    if (route === "/install") return redirect(res, "/");
    if (route === "/login") return session ? redirect(res, "/") : sendFile(req, res, loginFile, "text/html; charset=utf-8");
    if (req.method === "POST" && route === "/api/login") return login(req, res);
    if (!session) {
      if (route.startsWith("/api/")) return sendJson(res, 401, { error: "giriş gerekli" });
      return redirect(res, "/login?next=" + encodeURIComponent(req.url));
    }
    if (req.method === "POST" && route === "/api/logout") return logout(req, res);
    if (req.method === "POST" && route === "/api/share") return createShare(req, res, session);
    if (req.method === "POST" && route === "/api/find") return findFiles(req, res);
    if (req.method === "GET" && route === "/api/index/values") return indexValues(res, url);
    if (req.method === "POST" && route === "/api/settings") return saveSettings(req, res, session);
    if (req.method === "POST" && route === "/api/index/rebuild")
      return session.isAdmin ? rebuildIndex(res) : sendJson(res, 403, { error: "yönetici yetkisi gerekli" });
    if (route === "/api/index/status") {      // every method: a non-admin never reaches the open handler below
      if (!session.isAdmin) return sendJson(res, 403, { error: "yönetici yetkisi gerekli" });
      if (req.method === "GET") return sendJson(res, 200, indexStatus());
    }
    if (route === "/api/me") return sendJson(res, 200, publicUser(session));
    if (route === "/api/updates") return req.method === "POST" ? saveUserUpdates(req, res, session) : getUserUpdates(res, session);
    if (req.method === "POST" && route === "/api/account") return updateAccount(req, res, session);
    if (route === "/admin") return session.isAdmin ? sendFile(req, res, adminFile, "text/html; charset=utf-8") : redirect(res, "/");
    if (route.startsWith("/api/admin/")) {
      if (!session.isAdmin) return sendJson(res, 403, { error: "yönetici yetkisi gerekli" });
      if (route === "/api/admin/sessions") {
        if (req.method !== "GET") return sendJson(res, 405, { error: "method" });
        try { return await listSessions(req, res); } catch (e) { return sendJson(res, 500, { error: String(e.message || e) }); }
      }
      if (route === "/api/admin/sessions/revoke") return req.method === "POST" ? revokeSessions(req, res) : sendJson(res, 405, { error: "method" });
      const hit = /^\/api\/admin\/users(?:\/(\d{1,12})(\/password)?)?$/.exec(route);
      if (!hit) return sendJson(res, 404, { error: "not found" });
      const [, id, pw] = hit;
      if (!id && req.method === "GET") { try { return await listUsers(res); } catch (e) { return sendJson(res, 500, { error: String(e.message || e) }); } }
      if (!id && req.method === "POST") return createUser(req, res);
      if (id && req.method === "POST") return pw ? resetPassword(req, res, Number(id)) : updateUser(req, res, session, Number(id));
      return sendJson(res, 405, { error: "method" });
    }
    if (route === "/api/views" && req.method === "GET") {
      try { return await listViews(res, session); }
      catch (e) { return sendJson(res, 500, { error: String(e.message || e) }); }
    }
    const view = /^\/api\/views\/([A-Za-z0-9_-]{10,40})$/.exec(route);
    if (view && req.method === "DELETE") {
      try { return await deleteView(res, session, view[1]); }
      catch (e) { return sendJson(res, 500, { error: String(e.message || e) }); }
    }
    const share = /^\/api\/share\/([A-Za-z0-9_-]{10,40})$/.exec(route);
    if (share && req.method === "GET") {
      try { return await getShare(res, share[1]); }
      catch (e) { return sendJson(res, 500, { error: String(e.message || e) }); }
    }
  }
  if (req.method === "POST" && route === "/api/find") return findFiles(req, res);
  if (req.method === "GET" && route === "/api/index/values") return indexValues(res, url);
  if (req.method === "POST" && route === "/api/index/rebuild") return rebuildIndex(res);
  if (req.method === "POST" && (route === "/api/settings" || route === "/api/updates"))
    return route === "/api/settings" ? saveSettings(req, res) : saveUpdates(req, res);
  if (req.method !== "GET" && req.method !== "HEAD") { res.writeHead(405).end(); return; }
  try {
    if (route === "/api/settings") {
      const saved = readSaved();
      return sendJson(res, 200, { ...saved, keyAttributes: keyAttributes(), addin: { store: String(saved.addin?.store ?? "") } });
    }
    if (route === "/api/updates") return sendJson(res, 200, { ...readUpdates(), scope: "all" });
    if (route === "/" || route === "/index.html") return sendFile(req, res, pageFile, "text/html; charset=utf-8");
    if (route.startsWith("/lib/")) {
      const f = libFile(pageDir, route);
      return f ? sendFile(req, res, f, "application/javascript; charset=utf-8") : sendJson(res, 404, { error: "not found" });
    }
    if (route === "/api/template.xlsx") return await sendTemplate(req, res, url.searchParams.get("mode"));
    if (route === "/api/index/status") return sendJson(res, 200, indexStatus());
    if (route === "/api/tree") { lastTree = scan(); return sendJson(res, 200, lastTree); }
    const hit = /^\/api\/xkt\/(x[0-9a-f]+)$/.exec(route);
    if (hit) {
      lastModelRequest = Date.now();
      if (!index.size) scan();
      const entry = index.get(hit[1]);
      if (!entry || !fs.existsSync(entry.full)) return sendJson(res, 404, { error: "unknown file (refresh the list)" });
      return sendFile(req, res, entry.full, "application/octet-stream");
    }
    sendJson(res, 404, { error: "not found" });
  } catch (e) {
    if (!res.headersSent) sendJson(res, 500, { error: String(e.message || e) });
  }
});
server.on("error", (e) => { console.error(`cannot listen on ${host}:${port}: ${e.code || e.message}`); process.exit(1); });
const listening = () => {
  const where = typeof port === "number" ? `http://${host === "0.0.0.0" ? "127.0.0.1" : host}:${server.address().port}/` : `pipe ${port}`;
  console.log(`XKT viewer: ${where}  (${lastTree.count} .xkt in ${modelsDir})` +
    (user ? "  [password protected]" : "") + (pool ? "  [database: login + sharing]" : "") +
    (dbConfigured() && !pool ? "  [database: connecting...]" : "") +
    (installMode() ? `\n  not set up yet: open ${where}install in the browser (database, e-mail, first administrator)` : ""));
};
if (typeof port === "number") server.listen(port, host, listening);
else server.listen(port, listening);
setImmediate(buildIndexAfterStart);
