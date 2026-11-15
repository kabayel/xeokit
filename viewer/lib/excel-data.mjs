// Excel data requests of the add-in page (spec "Message protocol (pane ↔ page), additions", E1-E3): colouring the model
// from sheet rows (colorize / uncolor, with a legend), clearing the selection, and the shared step that finds, loads and
// matches the files of sheet rows.  The page hands its internals in through `ctx` (see installExcelData).
//
// Requests: one data request (colorize, fetch, check) at a time.  A new data request replaces the one still running or
// waiting (its question closes and the host gets `cancelled { of }`); a running load is never cut, the replaced request
// only stops applying its result and the new one waits for the load to end.  `show` never cancels a data request: it
// waits on busy() before each of its loads, and a data request waits for the show load in flight (ctx.showIdle).
import { matchRowsExact, colorOfObjects, batches, mergeFindAnswers } from "../addin/addin-logic.mjs";

export const FEATURES = ["colorize", "fetch", "check", "clear", "update"];
const FIND_BATCH = 500;                                   // api/find takes at most this many rows (MAX_FIND_ROWS)
const INDEX_BUILDING = "Öznitelik dizini hazırlanıyor, az sonra yeniden deneyin.";

const normHex = (c) => {
  const s = String(c ?? "").trim().toLowerCase();
  return /^#[0-9a-f]{6}$/.test(s) ? s : null;
};
const rgbOf = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);

/** ctx = { post, status, tx, toLogin, canon, items, models, loadMany(list), fileItem(id), askLoad(n, bytes), confirmBytes,
 *  attributesOf(id), scene, reapplyColors(), setSelection(ids), showSelection(), refreshAfterLoad(), closeQuestion(),
 *  showIdle() -> Promise (the show load in flight), findStub() -> fn | null (test harness), xrayOthersOff() }.
 *  Returns { onMessage, features, busy, coloringXray(selectedSet), reapplyColoring() } (the last two: see below). */
export function installExcelData(ctx) {
  const { post, status, tx, scene } = ctx;

  // ---- request queue -----------------------------------------------------------------------------------------------
  let chain = Promise.resolve();       // the latest data request's task; each one starts after the previous has ended
  let active = null;                   // { type, stale, onCancel } of the data request running or waiting
  let slot = null;                     // { done } while a data request waits for or does a load: show loads wait for it

  function cancelActive() {
    if (!active) return;
    const req = active;
    active = null;
    req.stale = true;
    if (req.onCancel) req.onCancel();
    post({ type: "cancelled", of: req.type });
  }

  // run({ req, isStale, release }) does the request; release() lets show loads go on before run ends (e.g. a dialog).
  function startData(type, run) {
    cancelActive();
    ctx.closeQuestion();               // the replaced request's question, or the show question that was open
    const req = { type, stale: false, onCancel: null };
    active = req;
    let free;
    const mine = { done: new Promise((resolve) => { free = resolve; }) };
    slot = mine;
    const release = () => { if (slot === mine) slot = null; free(); };
    const isStale = () => req.stale;
    const prev = chain;
    chain = (async () => {
      await prev;
      if (isStale()) return;
      await ctx.showIdle();
      if (isStale()) return;
      await run({ req, isStale, release });
    })().catch((e) => { if (!isStale()) status(tx("Hata: ") + (e && e.message || e)); })
      .finally(() => { release(); if (active === req) active = null; });
  }

  async function busy() {
    while (slot) await slot.done;
  }

  // ---- find, load, match -------------------------------------------------------------------------------------------
  async function find(rows) {
    const stub = ctx.findStub && ctx.findStub();
    if (stub) return { status: 200, body: await stub(rows) };
    const r = await fetch("api/find", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ rows }) });
    return { status: r.status, body: r.ok ? await r.json() : null };
  }

  // rows: [{ row, keys }] -> { rowIds: Map(row -> ids), unmatchedRows: [row], building } or null (stale, failed, declined;
  // the status line says why, a declined load also posts `cancelled { of }`).
  async function loadAndMatch(rows, isStale, of) {
    const batchRows = batches(rows, FIND_BATCH);
    const answers = [];
    for (const batch of batchRows) {
      let r;
      try { r = await find(batch.map((x) => x.keys || {})); } catch { r = null; }
      if (isStale()) return null;
      if (r && r.status === 401) { ctx.toLogin(); return null; }
      if (r && r.status === 503) { status(tx(INDEX_BUILDING)); return null; }
      if (!r || !r.body) { status(tx("Satırlar aranamadı: sunucuya ulaşılamadı.")); return null; }
      answers.push(r.body);
    }
    const merged = mergeFindAnswers(batchRows, answers);
    if (!merged) { status(tx("Satırlar aranamadı: sunucuya ulaşılamadı.")); return null; }
    const files = merged.files.filter((f) => ctx.items.has(f.id));
    const missing = files.map((f) => f.id).filter((id) => !ctx.models.has(id));
    if (missing.length) {
      const bytes = missing.reduce((s, id) => s + (ctx.items.get(id)?.bytes || 0), 0);
      if (bytes > ctx.confirmBytes) {
        const ok = await ctx.askLoad(missing.length, bytes);
        if (isStale()) return null;                      // replaced: the newer request reports
        if (!ok) { status(tx("Yükleme iptal edildi.")); post({ type: "cancelled", of }); return null; }
      }
      status(tx("{n} dosya yükleniyor...", { n: missing.length }));
      try { await ctx.loadMany(missing.map(ctx.fileItem)); }
      catch (e) {
        const box = document.getElementById("loadBox");
        if (box) box.hidden = true;
        status(tx("Dosyalar yüklenemedi: ") + (e && e.message || e));
        return null;
      }
      ctx.refreshAfterLoad();
      if (isStale()) return null;
    }
    // a row's cells: its matches in every file plus its values found in no model, so a mistyped value matches nothing
    const rowMatches = new Map();
    const addCell = (m) => { if (!rowMatches.has(m.row)) rowMatches.set(m.row, []); rowMatches.get(m.row).push(m); };
    for (const f of files) for (const m of f.matches || []) addCell(m);
    for (const m of merged.unmatched || []) if (rowMatches.has(m.row)) addCell(m);
    const objects = [];
    for (const f of files) {
      const model = ctx.models.get(f.id);
      if (!model) continue;
      for (const id of Object.keys(model.objects)) {
        objects.push([id, new Map(Object.entries(ctx.attributesOf(id)).map(([k, v]) => [ctx.canon(k), v]))]);
      }
    }
    const rowIds = matchRowsExact(objects, rowMatches, ctx.canon);
    return { rowIds, unmatchedRows: rows.map((r) => r.row).filter((row) => !rowIds.has(row)), building: !!merged.building };
  }

  // ---- E1: colouring and legend ------------------------------------------------------------------------------------
  // While a colouring is shown it owns the scene's x-ray: the page's showSelection() asks coloringXray() after its own
  // reset, and a model load calls reapplyColoring() after the tree's group colours (E1 colours win).
  let coloring = null;                 // { colorOf: Map(id -> hex), idsOf: Map(hex -> ids) } of the colouring shown

  // ids in plain loops: a colour group can hold a whole site, too many for spread arguments
  const presentOf = (ids) => { const out = []; for (const id of ids) if (scene.objects[id]) out.push(id); return out; };

  function paintColoring() {
    for (const [hex, ids] of coloring.idsOf) scene.setObjectsColorized(presentOf(ids), rgbOf(hex));
  }
  function removeColoring() {
    if (!coloring) return;
    const ids = presentOf(coloring.colorOf.keys());
    coloring = null;
    scene.setObjectsColorized(ids, null);              // the model's own colours, then the tree's group colours
    ctx.reapplyColors();
  }
  /** Called by showSelection after it has cleared the x-ray: x-rays the loaded components no row coloured, except the
   *  selected ones.  False when no colouring is shown. */
  function coloringXray(selected) {
    if (!coloring) return false;
    const ids = [];
    for (const id of scene.objectIds) if (!coloring.colorOf.has(id) && !(selected && selected.has(id))) ids.push(id);
    scene.setObjectsXRayed(ids, true);
    return true;
  }
  /** After a model load (the page has re-applied the tree's group colours): the colouring's colours again.  True when
   *  a colouring is shown, so the page re-applies the x-ray through showSelection. */
  function reapplyColoring() {
    if (!coloring) return false;
    paintColoring();
    return true;
  }

  function showLegend(lines) {
    const box = document.getElementById("legend"), body = document.getElementById("legendBody");
    if (!box || !body) return;
    body.textContent = "";
    for (const { color, label, rows, objects } of lines) {
      const line = document.createElement("div");
      line.className = "lgLine";
      const swatch = document.createElement("span");
      swatch.className = "lgSwatch";
      swatch.style.background = color;
      const name = document.createElement("span");
      name.className = "lgLabel";
      name.textContent = label;
      name.title = label;
      const count = document.createElement("span");
      count.className = "hint";
      count.textContent = tx("{r} satır · {c} bileşen", { r: rows, c: objects });
      line.append(swatch, name, count);
      body.append(line);
    }
    const close = document.getElementById("legendClose");
    if (close) close.onclick = () => uncolor();
    box.hidden = false;
  }
  function hideLegend() {
    const box = document.getElementById("legend");
    if (box) box.hidden = true;
  }

  async function colorize(msg, { isStale }) {
    // groups by colour (a colour sent twice is one legend line); a row takes the colour of the first group it is in
    const byColor = new Map();          // hex (lower case) -> { color, sent: the host's spelling, labels: Set, rows: [] }
    const colorOfRow = new Map(), rows = [];
    for (const g of Array.isArray(msg.groups) ? msg.groups : []) {
      const color = normHex(g && g.color);
      if (!color) continue;
      if (!byColor.has(color)) byColor.set(color, { color, sent: String(g.color).trim(), labels: new Set(), rows: [] });
      const group = byColor.get(color);
      group.labels.add(String(g.label ?? "").trim());
      for (const r of Array.isArray(g.rows) ? g.rows : []) {
        if (!r || !Number.isFinite(r.row) || colorOfRow.has(r.row)) continue;
        colorOfRow.set(r.row, color);
        group.rows.push(r.row);
        rows.push({ row: r.row, keys: r.keys || {} });
      }
    }
    const found = await loadAndMatch(rows, isStale, "colorize");
    if (!found) return;
    removeColoring();                                    // a new colorize replaces the previous one
    const colorOf = colorOfObjects(found.rowIds, colorOfRow);
    const idsOf = new Map();                             // hex -> object ids shown in it
    for (const [id, hex] of colorOf) {
      if (!scene.objects[id]) continue;
      if (!idsOf.has(hex)) idsOf.set(hex, []);
      idsOf.get(hex).push(id);
    }
    coloring = { colorOf, idsOf };                       // set first: uncolor can always take back what was painted
    paintColoring();
    // components matched by no row go transparent, so white ones still stand out against the background
    ctx.showSelection();
    let colored = 0;
    for (const ids of idsOf.values()) colored += ids.length;
    const groups = [...byColor.values()].map((g) => ({ color: g.sent, rows: g.rows.length, objects: (idsOf.get(g.color) || []).length }));
    showLegend([...byColor.values()].map((g, i) => {
      const labels = [...g.labels];
      const label = labels.length === 1 && labels[0] ? labels[0] : g.color === "#ffffff" ? tx("Renksiz") : g.color.toUpperCase();
      return { ...groups[i], color: g.color, label };
    }));
    const unmatched = found.unmatchedRows.length;
    post({ type: "colorized", groups, unmatchedRows: unmatched });
    status(tx("{n} bileşen renklendirildi, {m} satır modelde bulunamadı", { n: colored, m: unmatched }));
  }

  function uncolor() {
    if (active && active.type === "colorize") cancelActive();   // a colouring still loading is not applied either
    const had = !!coloring;
    removeColoring();
    ctx.showSelection();                                // x-ray off, or the selection's "x-ray the others" as it was
    hideLegend();
    if (had) status(tx("Renkler kaldırıldı."));
  }

  // ---- messages ----------------------------------------------------------------------------------------------------
  // fetch / check: Task 7 fills these in; until then the request is queued like the others and answered `cancelled`.
  const notYet = (type) => async () => { post({ type: "cancelled", of: type }); };
  const onUpdateProgress = () => {};    // E6 (Task 8)

  function onMessage(data) {
    switch (data && data.type) {
      case "colorize": startData("colorize", (job) => colorize(data, job)); return true;
      case "fetch": case "check": startData(data.type, notYet(data.type)); return true;
      case "uncolor": uncolor(); return true;
      case "clear": ctx.xrayOthersOff(); ctx.setSelection([]); return true;   // no selection: nothing to x-ray around
      case "update-progress": onUpdateProgress(data); return true;
      default: return false;
    }
  }

  return { onMessage, features: FEATURES, busy, coloringXray, reapplyColoring };
}
