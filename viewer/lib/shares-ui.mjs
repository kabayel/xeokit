// The shared views of the viewer (database mode): spec docs/superpowers/specs/2026-11-16-shared-views-design.md.
//   openSave()       "Paylaş": the save dialog (#shareDlg): name, a note of at least NOTE_MIN characters, the sharing
//                    ("Bağlantıya sahip herkes" / "Kullanıcılarla paylaş" with a user picker), a thumbnail taken when the
//                    dialog opens; "Kaydet" (POST api/share) is refused until the rules hold, then the link row shows.
//   openEdit(row)    the same dialog for one of my views (a row of GET api/views?scope=mine): name, note, mode and
//                    recipients filled in, "Kaydet" sends PATCH api/views/<token> (the view and its thumbnail stay).
//   openToken(token) opens a saved view (?share=<token>, "Aç"): 403 / 404 / 401 answered, the view applied by the page's
//                    openShared; the owner's view without a thumbnail gets one (PUT api/views/<token>/thumb).
//   openList()       "Paylaşımlar": the list dialog (#sharesDlg): the tabs "Benimle paylaşılanlar" / "Yalnız benimkiler",
//                    a server search, pages of LIST_PAGE rows ("Daha fazla"), thumbnails (lazy, larger on a click), Aç,
//                    Bağlantıyı kopyala, and for mine Paylaşımı düzenle and Sil; "Tümünü okundu say".
//   refreshBadge()   the unread count on the "Paylaşımlar" button (#sharesBadge): read at start, every POLL_MS while the
//                    page is visible, and after a view is opened.
// Every text from the server or a user goes into the DOM by textContent.  The page hands its internals in through `ctx`
// (see installShares).
import { NOTE_MIN, noteLength, shareUrl, badgeText, listUrl, startTab } from "./shares.mjs";

const PICK_MS = 250;                                       // user search debounce (a server request)
const SEARCH_MS = 300;                                     // list search debounce (a server request)
const POLL_MS = 120000;                                    // the unread badge, while the page is visible
const TAB_KEY = "pyiviewcad.xkt.shares.tab";               // localStorage: the list tab used last

const el = (tag, cls, text) => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text != null) e.textContent = text;
  return e;
};
const $ = (id) => document.getElementById(id);
const userLabel = (u) => (u.displayName ? u.displayName + " (" + u.username + ")" : u.username);
const sameIds = (a, b) => a.length === b.length && [...a].sort().join() === [...b].sort().join();

/**
 * ctx: { tx, status(text), toLogin(), me (api/me or null), hasModels() -> bool, describe() -> string (what a save
 * keeps: "n dosya, m eleman"), captureView() -> view, makeThumb() -> Promise<data URL | null>, openShared(s) ->
 * Promise<bool> (true when the view was applied), copyText(text) -> Promise<bool> }.
 */
export function installShares(ctx) {
  const { tx } = ctx;
  const dlg = $("shareDlg");
  const nameIn = $("shareName"), noteIn = $("shareNote"), count = $("shareNoteCount");
  const userQ = $("shareUserQ"), userList = $("shareUserList"), chips = $("shareChips");
  const msg = $("shareMsg"), make = $("shareMake");
  let mode = "save";             // "save" (a new view) | "edit" (one of mine, `editing` = its row)
  let editing = null;
  let chosen = new Map();        // user id -> { id, username, displayName }
  let thumbP = null;             // the thumbnail of the view being saved (taken when the dialog opens)
  let saved = false;             // a new view was saved: the form is done, the link row shows
  let busy = false;
  let pickTimer = 0, pickSeq = 0, openSeq = 0;

  /** { status, data } of a JSON request (data {} when the answer has none); status 0 when the server is unreachable. */
  async function request(method, url, body) {
    const init = { method };
    if (body !== undefined) { init.headers = { "Content-Type": "application/json" }; init.body = JSON.stringify(body); }
    let resp;
    try { resp = await fetch(url, init); } catch { return { status: 0, data: {} }; }
    if (resp.status === 401) ctx.toLogin();
    const data = await resp.json().catch(() => ({}));
    return { status: resp.status, ok: resp.ok, data: data && typeof data === "object" ? data : {} };
  }
  const access = () => (document.querySelector('input[name="shareAccess"]:checked')?.value === "users" ? "users" : "link");
  const setAccess = (v) => { for (const r of document.querySelectorAll('input[name="shareAccess"]')) r.checked = r.value === v; };

  // ---------------------------------------------------------------------------------------------- the form
  /** What the form would send now; for an edit only what changed (a rename alone is not a change of the sharing, so
   *  the note rule does not apply to it).  null: nothing to send. */
  function payload() {
    const name = nameIn.value.trim(), note = noteIn.value.trim(), a = access(), users = [...chosen.keys()];
    if (mode === "save") return { name, note, access: a, users: a === "users" ? users : [] };
    const r = editing;
    const sharing = note !== (r.note || "").trim() || a !== (r.access || "link") ||
                    (a === "users" && !sameIds(users, (r.recipients || []).map((u) => u.id)));
    if (sharing) return { name, note, access: a, users: a === "users" ? users : [] };
    return name !== r.name ? { name } : null;
  }
  /** The rules: files loaded (a new view), the note, a user in user mode. */
  function valid(p) {
    if (!p) return false;
    if (mode === "save" && !ctx.hasModels()) return false;
    if (!("note" in p)) return true;                                // an edit that only renames
    return noteLength(p.note) >= NOTE_MIN && (p.access !== "users" || p.users.length > 0);
  }
  function refresh() {
    const n = noteLength(noteIn.value);
    count.textContent = tx("{n} / {min} karakter", { n, min: NOTE_MIN });
    count.classList.toggle("ok", n >= NOTE_MIN);
    const users = access() === "users";
    $("sharePicker").hidden = !users;
    $("shareNeedUser").hidden = !users || chosen.size > 0;
    make.disabled = busy || saved || !valid(payload());
  }
  function renderChips() {
    chips.replaceChildren(...[...chosen.values()].map((u) => {
      const chip = el("span", "sh-chip");
      chip.title = u.username;
      chip.append(el("span", null, u.displayName || u.username));
      const x = el("button", null, "×");
      x.type = "button";
      x.title = tx("Çıkar");
      x.setAttribute("aria-label", tx("Çıkar") + ": " + (u.displayName || u.username));
      x.onclick = () => { chosen.delete(u.id); renderChips(); refresh(); };
      chip.append(x);
      return chip;
    }));
  }
  function showLink(token) {
    $("shareLink").value = shareUrl(location, token);
    $("shareLinkRow").hidden = false;
  }
  /** The dialog in its empty state; `title`, the intro and the preview are set by the caller. */
  function reset() {
    openSeq++;
    clearTimeout(pickTimer);
    pickSeq++;
    saved = false;
    busy = false;
    thumbP = null;
    chosen = new Map();
    nameIn.value = "";
    noteIn.value = "";
    setAccess("link");
    userQ.value = "";
    userList.hidden = true;
    userList.replaceChildren();
    renderChips();
    $("shareForm").disabled = false;
    $("shareLink").value = "";
    $("shareLinkRow").hidden = true;
    make.hidden = false;
    msg.textContent = "";
  }
  function showPreview(src) {
    const img = $("sharePreview");
    $("sharePrevNone").hidden = !!src;
    img.hidden = !src;
    if (src) img.src = src; else img.removeAttribute("src");
  }

  function openSave() {
    reset();
    mode = "save";
    editing = null;
    $("shareTitle").textContent = tx("Görünümü kaydet / paylaş");
    $("shareIntro").hidden = false;
    msg.textContent = ctx.hasModels() ? ctx.describe() : tx("Önce dosya yükleyin.");
    $("sharePrevRow").hidden = false;
    showPreview(null);
    $("sharePrevNone").textContent = tx("Önizleme hazırlanıyor...");
    if (ctx.hasModels()) {
      const seq = openSeq;
      thumbP = ctx.makeThumb().catch(() => null);
      thumbP.then((t) => {
        if (seq !== openSeq) return;
        showPreview(t);
        if (!t) $("sharePrevNone").textContent = tx("Önizleme alınamadı: görünüm önizlemesiz kaydedilir.");
      });
    } else $("sharePrevNone").textContent = tx("Önizleme yok.");
    dlg.hidden = false;
    refresh();
    nameIn.focus();
  }

  /** row: one of GET api/views?scope=mine { token, name, note, access, recipients, hasThumb }. */
  function openEdit(row) {
    reset();
    mode = "edit";
    editing = row;
    $("shareTitle").textContent = tx("Paylaşımı düzenle");
    $("shareIntro").hidden = true;
    nameIn.value = row.name || "";
    noteIn.value = row.note || "";
    setAccess(row.access === "users" ? "users" : "link");
    for (const u of row.recipients || []) chosen.set(u.id, u);
    renderChips();
    $("sharePrevRow").hidden = !row.hasThumb;
    showPreview(row.hasThumb ? "api/views/" + encodeURIComponent(row.token) + "/thumb" : null);
    showLink(row.token);
    msg.textContent = tx("Görünümün kendisi (dosyalar, renkler, kamera) değişmez; ad, not ve paylaşım değiştirilebilir.");
    dlg.hidden = false;
    refresh();
    noteIn.focus();
  }

  async function save() {
    const p = payload();
    if (!valid(p) || busy) return;
    busy = true;
    refresh();
    msg.textContent = tx("Kaydediliyor...");
    const seq = openSeq;
    try {
      if (mode === "save") {
        const thumb = (await thumbP) || undefined;
        const r = await request("POST", "api/share", { ...p, view: ctx.captureView(), thumb });
        if (seq !== openSeq) return;
        if (!r.ok) throw new Error(r.data.error || (r.status ? "HTTP " + r.status : tx("sunucuya ulaşılamadı")));
        saved = true;
        $("shareForm").disabled = true;
        make.hidden = true;
        showLink(r.data.token);
        msg.textContent = p.access === "users"
          ? tx("\"{name}\" kaydedildi ve {n} kullanıcıyla paylaşıldı.", { name: r.data.name, n: p.users.length })
          : tx("\"{name}\" kaydedildi. Bağlantıyı kopyalayıp gönderin.", { name: r.data.name });
        $("shareLink").select();
      } else {
        const r = await request("PATCH", "api/views/" + encodeURIComponent(editing.token), p);
        if (seq !== openSeq) return;
        if (!r.ok) throw new Error(r.data.error || (r.status ? "HTTP " + r.status : tx("sunucuya ulaşılamadı")));
        const name = r.data.name ?? p.name ?? editing.name;
        editing = { ...editing, name, note: p.note ?? editing.note, access: p.access ?? editing.access,
                    recipients: p.access === undefined ? editing.recipients : p.access === "users" ? [...chosen.values()] : [] };
        nameIn.value = name;
        msg.textContent = tx("\"{name}\" güncellendi.", { name });
        rowChanged(editing);                                        // the open list shows the new state
      }
    } catch (e) {
      if (seq === openSeq) msg.textContent = (mode === "save" ? tx("Paylaşılamadı: ") : tx("Kaydedilemedi: ")) + e.message;
    } finally {
      if (seq === openSeq) { busy = false; refresh(); }
    }
  }

  // ---------------------------------------------------------------------------------------------- the user picker
  function renderUsers(list) {
    const free = list.filter((u) => !chosen.has(u.id));
    if (!free.length) {
      userList.replaceChildren(el("li", "none", list.length ? tx("Hepsi seçildi.") : tx("Kullanıcı bulunamadı.")));
    } else {
      userList.replaceChildren(...free.map((u) => {
        const li = el("li", null, userLabel(u));
        li.tabIndex = -1;
        li.onmousedown = (e) => e.preventDefault();                  // the search box keeps the focus
        li.onclick = () => pick(u);
        return li;
      }));
    }
    userList.hidden = false;
  }
  function pick(u) {
    chosen.set(u.id, u);
    renderChips();
    userQ.value = "";
    userList.hidden = true;
    userList.replaceChildren();
    refresh();
    userQ.focus();
  }
  async function searchUsers() {
    const seq = ++pickSeq;
    const r = await request("GET", "api/users/pick?q=" + encodeURIComponent(userQ.value.trim()));
    if (seq !== pickSeq || dlg.hidden) return;
    if (!r.ok || !Array.isArray(r.data)) { userList.replaceChildren(el("li", "none", tx("Kullanıcılar alınamadı."))); userList.hidden = false; return; }
    renderUsers(r.data);
  }
  userQ.addEventListener("input", () => { clearTimeout(pickTimer); pickTimer = setTimeout(searchUsers, PICK_MS); });
  userQ.addEventListener("focus", () => { if (userList.hidden) { clearTimeout(pickTimer); pickTimer = setTimeout(searchUsers, 0); } });
  userQ.addEventListener("blur", () => { clearTimeout(pickTimer); pickSeq++; userList.hidden = true; });
  userQ.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !userList.hidden) { e.stopPropagation(); e.preventDefault(); userList.hidden = true; }
    else if (e.key === "Enter") { e.preventDefault(); if (!userList.hidden) userList.querySelector("li:not(.none)")?.click(); }
  });

  // ---------------------------------------------------------------------------------------------- wiring
  nameIn.addEventListener("input", refresh);
  noteIn.addEventListener("input", refresh);
  for (const r of document.querySelectorAll('input[name="shareAccess"]')) r.addEventListener("change", refresh);
  make.onclick = save;
  $("shareClose").onclick = () => { openSeq++; dlg.hidden = true; };
  $("shareCopy").onclick = async () => {
    const ok = await ctx.copyText($("shareLink").value);
    if (!ok) $("shareLink").select();
    msg.textContent = ok ? tx("Bağlantı kopyalandı.") : tx("Kopyalanamadı: bağlantıyı seçip Ctrl+C ile kopyalayın.");
  };

  // ---------------------------------------------------------------------------------------------- opening
  /** Opens the saved view `token` (?share=<token>, "Aç").  The answer is read here (the page's get hides the status). */
  async function openToken(token) {
    const r = await request("GET", "api/share/" + encodeURIComponent(token));
    if (r.status === 401) return;                                   // toLogin is on its way
    if (r.status === 403) ctx.status(tx("Bu görünüm sizinle paylaşılmamış."));
    else if (r.status === 404) ctx.status(tx("Paylaşılan görünüm bulunamadı: bağlantı yanlış ya da silinmiş."));
    else if (!r.ok || !r.data.view) ctx.status(tx("Paylaşılan görünüm açılamadı: ") + (r.data.error || (r.status ? "HTTP " + r.status : tx("sunucuya ulaşılamadı"))));
    else {
      const s = r.data;
      const applied = await ctx.openShared(s);
      if (applied && s.isOwner && !s.hasThumb) await backfillThumb(token);
    }
    refreshBadge();
  }
  /** The owner's view saved without a thumbnail gets one now that it is shown (after one frame); quietly. */
  async function backfillThumb(token) {
    try {
      await new Promise((resolve) => requestAnimationFrame(() => resolve()));
      const thumb = await ctx.makeThumb();
      if (!thumb) { console.warn("shared view thumbnail: none could be made"); return; }
      const r = await request("PUT", "api/views/" + encodeURIComponent(token) + "/thumb", { thumb });
      if (!r.ok) console.warn("shared view thumbnail not stored:", r.status, r.data.error || "");
    } catch (e) { console.warn("shared view thumbnail failed:", e); }
  }

  // ---------------------------------------------------------------------------------------------- the list ("Paylaşımlar")
  const list = $("sharesDlg"), listBox = $("sharesList"), listQ = $("sharesQ"), listMsg = $("sharesMsg");
  const more = $("sharesMore"), big = $("sharesBig");
  let scope = "shared";          // the tab: "shared" (views shared with me) | "mine"
  let rows = [];                 // the rows shown, in order (pages appended)
  let total = 0;                 // the rows the server has for this tab and search
  let rowEls = new Map();        // token -> its row element
  let listSeq = 0, searchTimer = 0, loaded = false;

  const enc = encodeURIComponent;
  const who = (u) => (u ? u.displayName || u.username || "" : "");
  const day = (iso) => {
    const d = iso ? new Date(iso) : null;
    return d && !isNaN(d) ? d.toLocaleDateString(document.documentElement.lang || "tr") : "";
  };
  const failText = (r) => r.data.error || (r.status ? "HTTP " + r.status : tx("sunucuya ulaşılamadı"));
  function button(text, onclick) {
    const b = el("button", null, text);
    b.type = "button";
    b.onclick = onclick;
    return b;
  }
  function storedTab() { try { return localStorage.getItem(TAB_KEY); } catch { return null; } }
  function storeTab(v) { try { localStorage.setItem(TAB_KEY, v); } catch { /* storage off: the tab is not kept */ } }

  function setTab(s) {
    scope = s;
    for (const [id, v] of [["sharesTabShared", "shared"], ["sharesTabMine", "mine"]]) {
      $(id).classList.toggle("on", v === s);
      $(id).setAttribute("aria-selected", String(v === s));
    }
    $("sharesReadAll").hidden = s !== "shared";
  }

  function openList() {
    if (!ctx.me) return;
    setTab(startTab(unread, storedTab()));
    listMsg.replaceChildren();
    clearTimeout(searchTimer);
    listQ.value = "";                                               // a reopened list does not sit under an old query
    big.hidden = true;
    list.hidden = false;
    load(true);
    refreshBadge();
    listQ.focus();
  }
  function closeList() {
    listSeq++;                                                      // an answer still on its way is dropped
    clearTimeout(searchTimer);
    big.hidden = true;
    list.hidden = true;
  }

  /** Page one of the tab and search (`fresh`), or the next page ("Daha fazla").  An older request's late answer is
   *  dropped (listSeq). */
  async function load(fresh) {
    clearTimeout(searchTimer);
    if (list.hidden) return;
    const seq = ++listSeq;
    if (fresh) {
      rows = [];
      rowEls = new Map();
      total = 0;
      loaded = false;
      listBox.replaceChildren(el("div", "shl-empty", tx("Yükleniyor...")));
      listBox.scrollTop = 0;
    }
    more.disabled = true;
    const r = await request("GET", listUrl(scope, listQ.value, rows.length));
    if (seq !== listSeq || list.hidden) return;
    more.disabled = false;
    if (!r.ok || !Array.isArray(r.data.rows)) {
      if (fresh) listBox.replaceChildren(el("div", "shl-empty", tx("Liste alınamadı: ") + failText(r)));
      else listMsg.textContent = tx("Liste alınamadı: ") + failText(r);
      return;
    }
    if (fresh) listBox.replaceChildren();
    loaded = true;
    total = Number(r.data.total) || 0;
    for (const row of r.data.rows) {
      if (!row || rowEls.has(row.token)) continue;                  // shifted by a view saved meanwhile: shown once
      rows.push(row);
      const e = rowEl(row);
      rowEls.set(row.token, e);
      listBox.append(e);
    }
    renderFoot();
  }
  function renderFoot() {
    if (loaded && !rows.length) {
      const text = listQ.value.trim() ? tx("Aramaya uyan görünüm yok.")
                 : scope === "mine" ? tx("Kayıtlı görünümünüz yok.") : tx("Sizinle paylaşılan görünüm yok.");
      listBox.replaceChildren(el("div", "shl-empty", text));
    }
    $("sharesCount").textContent = loaded ? rows.length + " / " + Math.max(total, rows.length) : "";
    more.hidden = !loaded || rows.length >= total;
  }

  /** One row: thumbnail, name ("YENİ" when unread), note, owner · date · files, for mine the sharing, the buttons. */
  function rowEl(row) {
    const mine = scope === "mine";
    const div = el("div", "shl-row");
    let pic = el("div", "shl-nopic", tx("görüntü yok"));
    if (row.hasThumb) {
      const img = el("img");
      img.loading = "lazy";
      img.decoding = "async";
      img.alt = "";
      img.src = "api/views/" + enc(row.token) + "/thumb";
      const b = button(null, () => showBig(img.src));
      b.className = "shl-pic";
      b.title = tx("Önizlemeyi büyüt");
      b.append(img);
      img.onerror = () => b.replaceWith(el("div", "shl-nopic", tx("görüntü yok")));
      pic = b;
    }
    const body = el("div", "shl-body");
    const head = el("div", "shl-head");
    const name = el("span", "shl-name", row.name);
    name.title = row.name;
    head.append(name);
    if (row.isNew) head.append(el("span", "shl-new", tx("YENİ")));
    body.append(head);
    if (row.note) {
      const note = el("div", "shl-note", row.note);
      note.title = row.note;
      body.append(note);
    }
    const meta = [who(row.owner), day(mine ? row.updatedAt : row.sharedAt || row.createdAt),
                  tx("{n} dosya", { n: Number(row.fileCount) || 0 })].filter(Boolean).join(" · ");
    body.append(el("div", "shl-meta", meta));
    if (mine) {
      const names = (row.recipients || []).map(who).join(", ");
      const how = el("div", "shl-meta", row.access === "users" ? tx("Kullanıcılar: {names}", { names }) : tx("Bağlantıya sahip herkes"));
      how.title = how.textContent;
      body.append(how);
    }
    const acts = el("div", "shl-acts");
    acts.append(button(tx("Aç"), () => { closeList(); openToken(row.token); }),
                button(tx("Bağlantıyı kopyala"), () => copyLink(row)));
    if (mine) acts.append(button(tx("Paylaşımı düzenle"), () => openEdit(row)), button(tx("Sil"), () => remove(row)));
    body.append(acts);
    div.append(pic, body);
    return div;
  }
  /** A row of mine changed in the save dialog (edit mode): shown again with its new name, note and sharing. */
  function rowChanged(row) {
    if (list.hidden || scope !== "mine") return;
    const i = rows.findIndex((r) => r.token === row.token);
    if (i < 0) return;
    rows[i] = { ...rows[i], ...row };
    const e = rowEl(rows[i]);
    rowEls.get(row.token)?.replaceWith(e);
    rowEls.set(row.token, e);
  }

  function showBig(src) {
    big.querySelector("img").src = src;
    big.hidden = false;
  }
  big.onclick = () => { big.hidden = true; };

  async function copyLink(row) {
    const url = shareUrl(location, row.token);
    if (await ctx.copyText(url)) { listMsg.textContent = tx("Bağlantı kopyalandı."); return; }
    const box = el("input");                                        // no clipboard: the link to copy by hand
    box.type = "text";
    box.readOnly = true;
    box.value = url;
    listMsg.replaceChildren(el("div", null, tx("Kopyalanamadı: bağlantıyı seçip Ctrl+C ile kopyalayın.")), box);
    box.select();
  }
  async function remove(row) {
    if (!confirm(tx("\"{name}\" silinsin mi? Gönderilmiş bağlantılar da çalışmaz.", { name: row.name }))) return;
    const r = await request("DELETE", "api/views/" + enc(row.token));
    if (!r.ok) { if (r.status !== 401) listMsg.textContent = tx("Silinemedi.") + " " + failText(r); return; }
    if (rowEls.has(row.token)) {                                    // (gone already when the list was loaded again)
      rows = rows.filter((x) => x.token !== row.token);
      rowEls.get(row.token).remove();
      rowEls.delete(row.token);
      total = Math.max(0, total - 1);
      renderFoot();
    }
    listMsg.textContent = tx("\"{name}\" silindi.", { name: row.name });
  }
  async function readAll() {
    $("sharesReadAll").disabled = true;
    const r = await request("POST", "api/views/read-all", {});
    $("sharesReadAll").disabled = false;
    if (!r.ok) { if (r.status !== 401) listMsg.textContent = tx("Okundu sayılamadı: ") + failText(r); return; }
    badgeSeq++;                                                     // a count read before this is out of date
    setUnread(0);
    for (const x of rows) x.isNew = false;
    for (const e of listBox.querySelectorAll(".shl-new")) e.remove();
    listMsg.textContent = tx("Tümü okundu sayıldı.");
  }

  for (const [id, v] of [["sharesTabShared", "shared"], ["sharesTabMine", "mine"]]) {
    $(id).onclick = () => {
      if (scope === v) return;
      setTab(v);
      storeTab(v);
      listMsg.replaceChildren();
      load(true);
    };
  }
  listQ.addEventListener("input", () => { clearTimeout(searchTimer); searchTimer = setTimeout(() => load(true), SEARCH_MS); });
  listQ.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); load(true); } });
  more.onclick = () => load(false);
  $("sharesReadAll").onclick = readAll;
  $("sharesClose").onclick = closeList;

  // ---------------------------------------------------------------------------------------------- the unread badge
  const badgeBtn = $("shares"), badge = $("sharesBadge");
  const baseTip = badgeBtn.dataset.tip || badgeBtn.title || tx("Paylaşımlar");
  let unread = 0, badgeSeq = 0, pollTimer = 0;
  function setUnread(n) {
    unread = Math.max(0, Number(n) || 0);
    const text = badgeText(unread);
    badge.textContent = text;
    badge.hidden = !text;
    const tip = baseTip + (unread ? " (" + tx("{n} yeni", { n: unread }) + ")" : "");
    badgeBtn.dataset.tip = tip;
    badgeBtn.setAttribute("aria-label", tip);
    $("sharesTabCount").textContent = unread ? "(" + unread + ")" : "";
  }
  /** Reads the count (GET api/views/unread).  Quiet: a failure keeps the last count, an expired login stops the poll
   *  (the page goes to the login page on the user's next action, not on a timer). */
  async function refreshBadge() {
    if (!ctx.me) return;
    const seq = ++badgeSeq;
    let resp;
    try { resp = await fetch("api/views/unread"); } catch { return; }
    if (resp.status === 401) { stopPoll(); return; }
    const data = resp.ok ? await resp.json().catch(() => null) : null;
    if (seq !== badgeSeq || !data || typeof data.count !== "number") return;
    setUnread(data.count);
  }
  function stopPoll() { clearInterval(pollTimer); pollTimer = 0; }
  function startPoll() {
    stopPoll();
    if (document.visibilityState === "visible") pollTimer = setInterval(refreshBadge, POLL_MS);
  }
  if (ctx.me) {
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState !== "visible") { stopPoll(); return; }
      refreshBadge();
      startPoll();
    });
    refreshBadge();
    startPoll();
  }

  return { openSave, openEdit, openList, refreshBadge, openToken };
}
