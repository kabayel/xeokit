// Excel data requests of the add-in page (spec "Message protocol (pane ↔ page), additions", E1-E3): colouring the model
// from sheet rows (colorize / uncolor, with a legend), clearing the selection, and the shared step that finds, loads and
// matches the files of sheet rows.  The page hands its internals in through `ctx` (see installExcelData).
//
// Requests: one data request (colorize, fetch, check) at a time.  A new data request replaces the one still running or
// waiting (its question or attribute dialog closes and the host gets `cancelled { of }`); its running load takes no new
// files (the ones loading finish), it applies no result and the new request waits for that load to end.  `show` never cancels a data request: it
// waits on busy() before each of its loads, and a data request waits for the show load in flight (ctx.showIdle).
// The load box's İptal button ends the data request whose files are loading: no result goes to the host, only
// `cancelled { of }`; the files already loaded stay.
import { matchRowsExact, colorOfObjects, batches, mergeFindAnswers, aggregateRows, defaultMode, unmatchedRows, needsLoadConfirm }
  from "../addin/addin-logic.mjs";

export const FEATURES = ["colorize", "fetch", "check", "clear", "update"];
const FIND_BATCH = 500;                                   // api/find takes at most this many rows (MAX_FIND_ROWS)
const INDEX_BUILDING = "Öznitelik dizini hazırlanıyor, az sonra yeniden deneyin.";               // api/find 503: no index yet
const INDEX_PARTIAL = "Öznitelik dizini kuruluyor, birkaç dakika sonra yeniden deneyin.";        // building: a partial index
const COLS_KEY = "pyiviewcad.xkt.fetchCols";              // localStorage: { [canon name]: { on, mode } } of the E2 dialog

const normHex = (c) => {
  const s = String(c ?? "").trim().toLowerCase();
  return /^#[0-9a-f]{6}$/.test(s) ? s : null;
};
const rgbOf = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);

/** ctx = { post, status, tx, toLogin, canon, items, models, loadMany(list, { isCancelled }) -> { done, total, cancelled },
 *  fileItem(id),
 *  askLoad(n, bytes), confirmBytes, confirmFiles (the question comes above either),
 *  attributesOf(id), scene, reapplyColors(), setSelection(ids), showSelection(), refreshAfterLoad(), closeQuestion(),
 *  showIdle() -> Promise (the show load in flight), findStub() -> fn | null (test harness), xrayOthersOff(),
 *  keyAttributes() -> [name] }.
 *  Returns { onMessage, features, busy, isBusy, coloringXray(selectedSet), reapplyColoring(), cancelFetch() } (see below). */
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
  /** True while a data request runs or waits (its load, its question or its dialog): other loads must not start. */
  const isBusy = () => !!active || !!slot;

  // ---- find, load, match -------------------------------------------------------------------------------------------
  async function find(rows) {
    const stub = ctx.findStub && ctx.findStub();
    if (stub) return { status: 200, body: await stub(rows) };
    const r = await fetch("api/find", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ rows }) });
    return { status: r.status, body: r.ok ? await r.json() : null };
  }

  // rows: [{ row, keys }] -> the merged api/find answer (sheet row numbers), or null (stale or failed: the status line
  // says why).  No model is loaded.
  async function findRows(rows, isStale) {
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
    if (!merged) status(tx("Satırlar aranamadı: sunucuya ulaşılamadı."));
    return merged;
  }

  // rows: [{ row, keys }] -> { rowIds: Map(row -> ids), unmatchedRows: [row], building } or null (stale, failed, declined
  // or cancelled with İptal; the status line says why, a declined or cancelled load also posts `cancelled { of }`).
  async function loadAndMatch(rows, isStale, of) {
    const merged = await findRows(rows, isStale);
    if (!merged) return null;
    const files = merged.files.filter((f) => ctx.items.has(f.id));
    const missing = files.map((f) => f.id).filter((id) => !ctx.models.has(id));
    if (missing.length) {
      const bytes = missing.reduce((s, id) => s + (ctx.items.get(id)?.bytes || 0), 0);
      if (needsLoadConfirm(missing.length, bytes, { maxFiles: ctx.confirmFiles, maxBytes: ctx.confirmBytes })) {
        const ok = await ctx.askLoad(missing.length, bytes);
        if (isStale()) return null;                      // replaced: the newer request reports
        if (!ok) { status(tx("Yükleme iptal edildi.")); post({ type: "cancelled", of }); return null; }
      }
      status(tx("{n} dosya yükleniyor...", { n: missing.length }));
      let loaded;
      try { loaded = await ctx.loadMany(missing.map(ctx.fileItem), { isCancelled: isStale }); }   // replaced: no new files
      catch (e) {
        const box = document.getElementById("loadBox");
        if (box) box.hidden = true;
        status(tx("Dosyalar yüklenemedi: ") + (e && e.message || e));
        return null;
      }
      ctx.refreshAfterLoad();
      if (isStale()) return null;
      if (loaded && loaded.cancelled) {                  // İptal: the request ends, no partial result goes to the host
        status(tx("Yükleme iptal edildi ({n}/{m} dosya).", { n: loaded.done, m: loaded.total }));
        post({ type: "cancelled", of });
        return null;
      }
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

  // the host's rows: [{ row, keys }] with a sheet row number
  const rowsOf = (msg) => (Array.isArray(msg.rows) ? msg.rows : [])
    .filter((r) => r && Number.isFinite(r.row)).map((r) => ({ row: r.row, keys: r.keys || {} }));

  // ---- E2: model attributes into the sheet -------------------------------------------------------------------------
  const readChoices = () => {
    try {
      const all = JSON.parse(localStorage.getItem(COLS_KEY) || "{}");
      return all && typeof all === "object" && !Array.isArray(all) ? all : {};
    } catch { return {}; }
  };
  const saveChoice = (c, choice) => {
    try { const all = readChoices(); all[c] = choice; localStorage.setItem(COLS_KEY, JSON.stringify(all)); } catch { /* storage off */ }
  };

  let closeDialog = null;              // ends the open attribute dialog (with null = closed without writing)

  // entries: [{ canon, name, on, mode }] in list order -> Promise of the chosen columns [{ name, mode }], or null
  function askColumns(entries, info) {
    const dlg = document.getElementById("fetchDlg"), list = document.getElementById("fetchList");
    const filter = document.getElementById("fetchFilter"), write = document.getElementById("fetchWrite");
    document.getElementById("fetchInfo").textContent = info;
    filter.value = "";
    list.textContent = "";
    const refresh = () => { write.disabled = !entries.some((e) => e.on); };
    for (const e of entries) {
      const line = document.createElement("div");
      line.className = "fd-line";
      const label = document.createElement("label");
      const box = document.createElement("input");
      box.type = "checkbox";
      box.checked = e.on;
      const name = document.createElement("span");
      name.textContent = e.name;
      name.title = e.name;
      label.append(box, name);
      const mode = document.createElement("select");
      for (const [value, text] of [["sum", tx("Toplam")], ["list", tx("Liste")]]) mode.add(new Option(text, value, false, e.mode === value));
      const remember = () => { saveChoice(e.canon, { on: e.on, mode: e.mode }); refresh(); };
      box.onchange = () => { e.on = box.checked; remember(); };
      mode.onchange = () => { e.mode = mode.value; remember(); };
      line.append(label, mode);
      e.line = line;
      list.append(line);
    }
    if (!entries.length) {
      const none = document.createElement("div");
      none.className = "hint";
      none.textContent = tx("Bu bileşenlerde Excel'e yazılabilecek öznitelik yok.");
      list.append(none);
    }
    filter.oninput = () => {
      const text = filter.value.trim().toLocaleLowerCase("tr");
      for (const e of entries) e.line.hidden = !!text && !e.name.toLocaleLowerCase("tr").includes(text);
    };
    refresh();
    return new Promise((resolve) => {
      const finish = (columns) => {
        if (closeDialog !== finish) return;
        closeDialog = null;
        dlg.hidden = true;
        resolve(columns);
      };
      closeDialog = finish;
      write.onclick = () => finish(entries.filter((e) => e.on).map((e) => ({ name: e.name, mode: e.mode })));
      document.getElementById("fetchCancel").onclick = cancelFetch;
      dlg.hidden = false;
      filter.focus();
    });
  }

  /** "Vazgeç" / Esc in the attribute dialog: the fetch ends and the host gets `cancelled { of: "fetch" }`. */
  function cancelFetch() {
    if (!active || active.type !== "fetch") return;
    cancelActive();                                      // closes the dialog (onCancel)
    status(tx("Modelden getirme iptal edildi."));
  }

  async function fetchAttributes(msg, { req, isStale, release }) {
    const rows = rowsOf(msg);
    const found = await loadAndMatch(rows, isStale, "fetch");
    if (!found) return;
    const seen = new Set();                              // matched components, each read once
    for (const ids of found.rowIds.values()) for (const id of ids) seen.add(id);
    if (!found.rowIds.size) {                            // nothing to choose from: the host reports the rows not found
      status(tx("Eşleşen bileşen yok: {m} satır modelde bulunamadı.", { m: found.unmatchedRows.length }));
      post({ type: "attributes", columns: [], rows: [], skipped: 0, unmatchedRows: found.unmatchedRows });
      return;
    }
    // key columns are never written: neither the key attributes nor the headers the host sent as keys are offered
    const hidden = new Set((ctx.keyAttributes ? ctx.keyAttributes() : []).map(ctx.canon));
    for (const r of rows) for (const k of Object.keys(r.keys)) hidden.add(ctx.canon(k));
    const byName = new Map();                            // canon name -> { name: first spelling, values: Set }
    for (const id of seen) {
      for (const [k, v] of Object.entries(ctx.attributesOf(id) || {})) {
        const c = ctx.canon(k);
        if (!c || hidden.has(c)) continue;
        if (!byName.has(c)) byName.set(c, { name: k, values: new Set() });
        if (v !== undefined && v !== null) byName.get(c).values.add(v);
      }
    }
    const saved = readChoices();
    const entries = [...byName].map(([c, { name, values }]) => {
      const s = saved[c] && typeof saved[c] === "object" ? saved[c] : {};
      return { canon: c, name, on: s.on === true, mode: s.mode === "sum" || s.mode === "list" ? s.mode : defaultMode([...values]) };
    }).sort((a, b) => a.name.localeCompare(b.name, "tr"));
    req.onCancel = () => { if (closeDialog) closeDialog(null); };
    release();                                           // show requests go on while the dialog is open
    const columns = await askColumns(entries, tx("{r} satır {c} bileşenle eşleşti; {m} satır modelde bulunamadı.",
      { r: found.rowIds.size, c: seen.size, m: found.unmatchedRows.length }));
    if (!columns || isStale()) return;
    const { rows: values, skipped } = aggregateRows(found.rowIds, ctx.attributesOf, columns);
    post({ type: "attributes", columns, rows: values, skipped, unmatchedRows: found.unmatchedRows });
    status(tx("{n} satır için {c} öznitelik Excel'e gönderildi.", { n: values.length, c: columns.length }));
  }

  // ---- E3: rows not found in any model (no model is loaded) --------------------------------------------------------
  async function check(msg, { isStale }) {
    const rows = rowsOf(msg);
    const merged = await findRows(rows, isStale);
    if (isStale()) return;                               // replaced: `cancelled` went out already
    if (!merged) { post({ type: "cancelled", of: "check" }); return; }
    if (merged.building) {                               // a partial index would report rows that do exist
      status(tx(INDEX_PARTIAL));
      post({ type: "cancelled", of: "check" });
      return;
    }
    const missing = unmatchedRows(merged);
    post({ type: "checked", total: rows.length, rows: missing });
    status(tx("{m} / {n} satır modelde bulunamadı.", { m: missing.length, n: rows.length }));
  }

  // ---- messages ----------------------------------------------------------------------------------------------------
  const onUpdateProgress = (data) => { if (ctx.updateProgress) ctx.updateProgress(data); };   // the page owns the update bar

  function onMessage(data) {
    switch (data && data.type) {
      case "colorize": startData("colorize", (job) => colorize(data, job)); return true;
      case "fetch": startData("fetch", (job) => fetchAttributes(data, job)); return true;
      case "check": startData("check", (job) => check(data, job)); return true;
      case "uncolor": uncolor(); return true;
      case "clear": ctx.xrayOthersOff(); ctx.setSelection([]); return true;   // no selection: nothing to x-ray around
      case "update-progress": onUpdateProgress(data); return true;
      default: return false;
    }
  }

  return { onMessage, features: FEATURES, busy, isBusy, coloringXray, reapplyColoring, cancelFetch };
}
