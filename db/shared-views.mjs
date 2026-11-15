// Shared views ("Görünümü kaydet / paylaş", "Paylaşımlar"): the rules and the SQL, used by server.mjs's routes.
// A view is shared by link (access 'link': any logged-in user with /?share=<token>) or with chosen users (access
// 'users': the owner and the rows of shared_view_users).  mayOpen is the one access rule every route goes through.
// Search: shared_views.search_text holds name, note, owner name and username folded the same way as the query
// (foldSearch), a newline, then the relative paths of the view's files; queries are LIKE '%q%' with q's wildcards
// escaped.  No PostgreSQL extension is needed (a sequential scan over a few thousand rows is fast enough).
// Errors carry { status, message } like server.mjs's bad().
import crypto from "node:crypto";

export const NOT_SHARED = "Bu görünüm sizinle paylaşılmamış.";
export const NOT_FOUND = "Paylaşılan görünüm bulunamadı: bağlantı yanlış ya da silinmiş.";
export const NOTE_SHORT = "Not en az 20 karakter olmalı.";
const NO_USERS = "Kullanıcılarla paylaşmak için en az bir etkin kullanıcı seçin.";
const NOTE_MIN = 20, NOTE_MAX = 2000, NAME_MAX = 120;
const THUMB_MAX = 200 * 1024;
const PAGE = 50, PAGE_MAX = 100;
const FILL_BATCH = 200;

const fail = (status, message) => Object.assign(new Error(message), { status });
const text = (v, n) => String(v ?? "").trim().slice(0, n);

// ------------------------------------------------------------------------------------------- pure rules
/** Lower case with I, İ, ı and i all made i (Turkish and English spellings find each other); null -> "". */
export function foldSearch(s) {
  return String(s ?? "").normalize("NFC").replace(/[Iİı]/g, "i").toLowerCase().replace(/i̇/g, "i");
}

/** The LIKE pattern for a search box text: folded, spaces collapsed, %, _ and \ escaped (\ is LIKE's default escape),
 *  wrapped in %. */
export function likePattern(q) {
  return "%" + foldSearch(q).trim().replace(/\s+/g, " ").replace(/[\\%_]/g, (c) => "\\" + c) + "%";
}

/** The note rule: at least 20 characters once trimmed. */
export const noteOk = (note) => typeof note === "string" && Array.from(note.trim()).length >= NOTE_MIN;

/** A thumbnail sent by the page: "data:image/jpeg;base64,..." of at most 200 KB starting with the JPEG magic bytes
 *  FF D8 FF; anything else is null (the view is then saved without one). */
export function parseThumb(dataUrl) {
  const m = typeof dataUrl === "string" && /^data:image\/jpeg;base64,([A-Za-z0-9+/=\s]+)$/.exec(dataUrl);
  if (!m || m[1].length > Math.ceil(THUMB_MAX / 3) * 4 + 1024) return null;     // too long to be <= 200 KB: not decoded
  const buf = Buffer.from(m[1], "base64");
  if (buf.length < 4 || buf.length > THUMB_MAX || buf[0] !== 0xff || buf[1] !== 0xd8 || buf[2] !== 0xff) return null;
  return buf;
}

/** search_text: the folded name, note, owner display name and username on one line, a newline, then the paths (one
 *  per line).  The first line never holds a newline, so keepPaths finds the path part again. */
export function searchText({ name, note, ownerName, username }, paths) {
  const head = foldSearch([name, note, ownerName, username].map((s) => String(s ?? "")).join(" ")).replace(/\s+/g, " ").trim();
  return head + "\n" + (paths || []).filter(Boolean).map(foldSearch).join("\n");
}

/** The path part of a stored search_text ("" when it has none). */
export function keepPaths(oldText) {
  const s = String(oldText ?? ""), i = s.indexOf("\n");
  return i < 0 ? "" : s.slice(i + 1);
}

/** The shared view, only in its known shape: { files: [file ids], levels: [grouping keys], colors: { "#rrggbb": [ids] },
 *  hidden: [ids], selected: [ids], xray, camera: { eye, look, up, projection } }. */
export function cleanView(v) {
  if (!v || typeof v !== "object" || Array.isArray(v)) throw fail(400, "görünüm eksik");
  const ids = (list, max) => (Array.isArray(list) ? list : []).slice(0, max).map((s) => text(s, 300)).filter(Boolean);
  const files = ids(v.files, 500).filter((id) => /^x[0-9a-f]{1,40}$/.test(id));
  if (!files.length) throw fail(400, "yüklü dosya yok: paylaşmak için önce dosya yükleyin");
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

// ---------------------------------------------------------------------------------------------- the SQL
// Every value from a request reaches the SQL as a $n parameter; only fixed text is put together here.
const DEFAULT_NAME = "Paylaşılan görünüm";
const OWNER_ONLY = "Bu görünümü yalnız sahibi değiştirebilir.";
const BAD_THUMB = "Önizleme: en çok 200 KB'lık bir JPEG (data:image/jpeg;base64,...) olmalı.";
const int = (v, min, max, dflt) => { const n = Number.parseInt(v, 10); return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : dflt; };
const accessOf = (v) => {
  if (v === undefined || v === null || v === "link") return "link";
  if (v === "users") return "users";
  throw fail(400, "access: link ya da users");
};
const thumbExists = "exists (select 1 from shared_view_thumbs t where t.view_id = s.id)";

/** Runs `work(client)` in one transaction. */
async function inTransaction(pool, work) {
  const db = await pool.connect();
  try {
    await db.query("begin");
    const out = await work(db);
    await db.query("commit");
    return out;
  } catch (e) {
    await db.query("rollback").catch(() => {});
    throw e;
  } finally { db.release(); }
}

/** The ids in `list` that are active users other than the caller (at most 500 asked). */
async function activeRecipients(db, session, list) {
  const wanted = [...new Set((Array.isArray(list) ? list : []).slice(0, 500).map(Number)
    .filter((n) => Number.isSafeInteger(n) && n > 0 && n !== session.userId))];
  if (!wanted.length) return [];
  const { rows } = await db.query("select id from users where id = any($1::bigint[]) and is_active", [wanted]);
  return rows.map((r) => Number(r.id));
}

/** The access rule, the only one: the owner, anyone for an access 'link' view, a recipient for an access 'users' view.
 *  { id, isOwner, recipient }; a missing token throws 404, anyone else 403. */
export async function mayOpen(pool, userId, token) {
  const { rows } = await pool.query(
    "select s.id, s.owner_id, s.access, " +
    "exists (select 1 from shared_view_users r where r.view_id = s.id and r.user_id = $2) as recipient " +
    "from shared_views s where s.token = $1", [String(token), Number(userId)]);
  if (!rows.length) throw fail(404, NOT_FOUND);
  const r = rows[0], isOwner = Number(r.owner_id) === Number(userId);
  if (!isOwner && r.access !== "link" && !r.recipient) throw fail(403, NOT_SHARED);
  return { id: Number(r.id), isOwner, recipient: r.recipient === true };
}

/** POST /api/share { name, note, access, users, view, thumb }: { token, name, url }.  pathsOf(file ids) gives the
 *  relative paths of the files that exist now (for the search text). */
export async function createView(pool, session, body, pathsOf) {
  body = body && typeof body === "object" ? body : {};
  const name = text(body.name, NAME_MAX) || DEFAULT_NAME;
  const note = text(body.note, NOTE_MAX);
  if (!noteOk(note)) throw fail(400, NOTE_SHORT);
  const access = accessOf(body.access);
  const view = cleanView(body.view);
  const thumb = parseThumb(body.thumb);                       // a bad one: saved without (the owner's next open adds one)
  const search = searchText({ name, note, ownerName: session.displayName, username: session.username }, pathsOf(view.files));
  const token = crypto.randomBytes(18).toString("base64url");
  await inTransaction(pool, async (db) => {
    const users = access === "users" ? await activeRecipients(db, session, body.users) : [];
    if (access === "users" && !users.length) throw fail(400, NO_USERS);
    const { rows } = await db.query(
      "insert into shared_views (token, owner_id, name, view, note, access, search_text, file_count) values ($1, $2, $3, $4, $5, $6, $7, $8) returning id",
      [token, session.userId, name, view, note, access, search, view.files.length]);
    const id = rows[0].id;
    if (users.length)
      await db.query("insert into shared_view_users (view_id, user_id) select $1::bigint, u from unnest($2::bigint[]) as u", [id, users]);
    if (thumb) await db.query("insert into shared_view_thumbs (view_id, image) values ($1, $2)", [id, thumb]);
  });
  return { token, name, url: "/?share=" + token };
}

/** GET /api/share/<token>: { name, owner, createdAt, view, isOwner, hasThumb }.  A recipient's first open marks the
 *  view read (also when its files turn out to be gone on the page). */
export async function openView(pool, session, token) {
  const v = await mayOpen(pool, session.userId, token);
  const { rows } = await pool.query(
    "select s.name, s.view, s.created_at, coalesce(nullif(u.display_name, ''), u.username) as owner, " + thumbExists + " as has_thumb " +
    "from shared_views s join users u on u.id = s.owner_id where s.id = $1", [v.id]);
  if (!rows.length) throw fail(404, NOT_FOUND);              // deleted in the meantime
  if (v.recipient && !v.isOwner)
    await pool.query("update shared_view_users set opened_at = now() where view_id = $1 and user_id = $2 and opened_at is null",
                     [v.id, session.userId]);
  const r = rows[0];
  return { name: r.name, owner: r.owner, createdAt: r.created_at, view: r.view, isOwner: v.isOwner, hasThumb: r.has_thumb };
}

/** GET /api/views?scope=mine|shared&q=&offset=&limit=: { total, offset, rows }.  mine: the caller's views, newest change
 *  first, with their recipients; shared: the views the caller is a recipient of, newest share first, isNew = unread. */
export async function listViews(pool, session, { scope, q, offset, limit } = {}) {
  scope = scope || "mine";
  if (scope !== "mine" && scope !== "shared") throw fail(400, "scope: mine ya da shared");
  const mine = scope === "mine";
  const off = int(offset, 0, 1e9, 0), lim = int(limit, 1, PAGE_MAX, PAGE);
  const from = mine ? "shared_views s" : "shared_view_users r join shared_views s on s.id = r.view_id";
  const params = [session.userId];
  let where = mine ? "s.owner_id = $1" : "r.user_id = $1";
  const query = text(q, 200);
  if (query) { params.push(likePattern(query)); where += " and s.search_text like $2"; }     // \ is LIKE's default escape
  const { rows: [{ n }] } = await pool.query(`select count(*) as n from ${from} where ${where}`, params);
  const { rows } = await pool.query(
    "select s.id, s.token, s.name, s.note, s.access, s.created_at, s.updated_at, u.username, u.display_name, " +
    "s.file_count, " + thumbExists + " as has_thumb" +
    (mine ? "" : ", r.shared_at, r.opened_at") +
    ` from ${from} join users u on u.id = s.owner_id where ${where}` +
    (mine ? " order by s.updated_at desc, s.id desc" : " order by r.shared_at desc, s.id desc") +
    ` limit $${params.length + 1} offset $${params.length + 2}`, [...params, lim, off]);
  const recipients = new Map(rows.map((r) => [String(r.id), []]));
  if (mine && rows.length) {
    const rec = await pool.query(
      "select r.view_id, u.id, u.username, u.display_name from shared_view_users r join users u on u.id = r.user_id " +
      "where r.view_id = any($1::bigint[]) order by lower(coalesce(nullif(u.display_name, ''), u.username)), lower(u.username)",
      [rows.map((r) => r.id)]);
    for (const r of rec.rows) recipients.get(String(r.view_id))?.push({ id: Number(r.id), username: r.username, displayName: r.display_name });
  }
  return {
    total: Number(n), offset: off,
    rows: rows.map((r) => ({
      token: r.token, name: r.name, note: r.note, access: r.access, owner: { username: r.username, displayName: r.display_name },
      createdAt: r.created_at, updatedAt: r.updated_at, fileCount: Number(r.file_count) || 0, hasThumb: r.has_thumb,
      ...(mine ? { recipients: recipients.get(String(r.id)) } : { sharedAt: r.shared_at, isNew: r.opened_at === null }),
    })),
  };
}

/** PATCH /api/views/<token> { name?, note?, access?, users? }, the owner only.  The note rule applies when note, access or
 *  users is given (the stored note counts when note is not).  'users': users given (or a switch from 'link') sets the
 *  recipients, new ones unread, removed ones lose the view; 'link': every recipient row goes, users is ignored.
 *  search_text: the first line is made again, the stored paths are kept (a row the start fill has not reached yet keeps
 *  only its first line, so the fill still finds it). */
export async function patchView(pool, session, token, body) {
  body = body && typeof body === "object" ? body : {};
  const has = (k) => body[k] !== undefined;
  return inTransaction(pool, async (db) => {
    const { rows } = await db.query("select id, owner_id, name, note, access, search_text from shared_views where token = $1 for update", [String(token)]);
    if (!rows.length) throw fail(404, NOT_FOUND);
    const v = rows[0];
    if (Number(v.owner_id) !== session.userId) throw fail(403, OWNER_ONLY);
    const name = has("name") ? text(body.name, NAME_MAX) || DEFAULT_NAME : v.name;
    const note = has("note") ? text(body.note, NOTE_MAX) : v.note;
    if ((has("note") || has("access") || has("users")) && !noteOk(note)) throw fail(400, NOTE_SHORT);
    const access = has("access") ? accessOf(body.access) : v.access;
    if (access === "link") await db.query("delete from shared_view_users where view_id = $1", [v.id]);
    else if (has("users") || v.access !== "users") {
      const users = await activeRecipients(db, session, body.users);
      if (!users.length) throw fail(400, NO_USERS);
      await db.query("delete from shared_view_users where view_id = $1 and not (user_id = any($2::bigint[]))", [v.id, users]);
      await db.query("insert into shared_view_users (view_id, user_id) select $1::bigint, u from unnest($2::bigint[]) as u " +
                     "where not exists (select 1 from shared_view_users r where r.view_id = $1::bigint and r.user_id = u)", [v.id, users]);
    }
    const head = searchText({ name, note, ownerName: session.displayName, username: session.username }, []).slice(0, -1);
    const search = v.search_text.includes("\n") ? head + "\n" + keepPaths(v.search_text) : head;
    await db.query("update shared_views set name = $2, note = $3, access = $4, search_text = $5, updated_at = now() where id = $1",
                   [v.id, name, note, access, search]);
    return { token: String(token), name, note, access };
  });
}

/** DELETE /api/views/<token>: the owner's own view (recipients and thumbnail go with it); anyone else's is a 404. */
export async function deleteView(pool, session, token) {
  const r = await pool.query("delete from shared_views where token = $1 and owner_id = $2", [String(token), session.userId]);
  if (!r.rowCount) throw fail(404, "Kayıtlı görünüm bulunamadı.");
  return { ok: true };
}

/** GET /api/views/<token>/thumb: the JPEG bytes, after the access rule; 404 without one. */
export async function getThumb(pool, session, token) {
  const v = await mayOpen(pool, session.userId, token);
  const { rows } = await pool.query("select image from shared_view_thumbs where view_id = $1", [v.id]);
  if (!rows.length) throw fail(404, "Önizleme yok.");
  return rows[0].image;
}

/** PUT /api/views/<token>/thumb { thumb }: the owner adds the thumbnail of a view that has none (403 / 409 otherwise). */
export async function putThumb(pool, session, token, dataUrl) {
  const { rows } = await pool.query("select id, owner_id from shared_views where token = $1", [String(token)]);
  if (!rows.length) throw fail(404, NOT_FOUND);
  if (Number(rows[0].owner_id) !== session.userId) throw fail(403, OWNER_ONLY);
  const image = parseThumb(dataUrl);
  if (!image) throw fail(400, BAD_THUMB);
  let r;
  try {
    r = await pool.query("insert into shared_view_thumbs (view_id, image) select $1::bigint, $2::bytea " +
                         "where not exists (select 1 from shared_view_thumbs where view_id = $1::bigint)", [rows[0].id, image]);
  } catch (e) {
    if (e.code === "23505") r = { rowCount: 0 };                // added by a parallel request
    else throw e;
  }
  if (!r.rowCount) throw fail(409, "Bu görünümün önizlemesi zaten var.");
  return { ok: true };
}

/** GET /api/views/unread: the views shared with the user that they have not opened yet. */
export async function unreadCount(pool, userId) {
  const { rows } = await pool.query("select count(*) as n from shared_view_users where user_id = $1 and opened_at is null", [userId]);
  return Number(rows[0].n);
}

/** POST /api/views/read-all: every view shared with the user counts as opened. */
export async function readAll(pool, userId) {
  const r = await pool.query("update shared_view_users set opened_at = now() where user_id = $1 and opened_at is null", [userId]);
  return r.rowCount;
}

/** GET /api/users/pick?q=: active users other than the caller, [{ id, username, displayName }], by display name, at most
 *  50.  Matched here with foldSearch (the database's lower() depends on its locale); the user list is small. */
export async function pickUsers(pool, userId, q) {
  const { rows } = await pool.query(
    "select id, username, display_name from users where is_active and id <> $1 " +
    "order by lower(coalesce(nullif(display_name, ''), username)), lower(username)", [userId]);
  const want = foldSearch(text(q, 120)).replace(/\s+/g, " ");
  return rows.filter((r) => !want || foldSearch(r.username).includes(want) || foldSearch(r.display_name).includes(want))
    .slice(0, 50).map((r) => ({ id: Number(r.id), username: r.username, displayName: r.display_name }));
}

/** The one-time fill at start: rows without a path part (saved before search_text existed) get their search text, with
 *  the paths of the files that exist now (none when all are gone: found by name and owner only), in batches.  Returns
 *  how many rows were filled. */
export async function fillSearchPaths(pool, pathsOf) {
  let last = 0, filled = 0;
  for (;;) {
    const { rows } = await pool.query(
      "select s.id, s.name, s.note, s.view -> 'files' as files, u.username, u.display_name " +
      "from shared_views s join users u on u.id = s.owner_id " +
      "where s.id > $1 and strpos(s.search_text, chr(10)) = 0 order by s.id limit $2", [last, FILL_BATCH]);
    for (const r of rows) {
      const files = Array.isArray(r.files) ? r.files.map(String) : [];
      const search = searchText({ name: r.name, note: r.note, ownerName: r.display_name, username: r.username }, pathsOf(files));
      // name and note must still be the ones read above: a PATCH in between wrote its own search text, keep it
      const u = await pool.query("update shared_views set search_text = $2 where id = $1 and name = $3 and note = $4 and strpos(search_text, chr(10)) = 0",
                                 [r.id, search, r.name, r.note]);
      filled += u.rowCount;
    }
    if (rows.length < FILL_BATCH) return filled;
    last = rows[rows.length - 1].id;
  }
}
