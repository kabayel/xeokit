// The attribute table dialog (#attrTable, ☰ in the "Öznitelikler" panel header): spec
// docs/superpowers/specs/2026-11-15-attribute-table-design.md.  Two tabs:
//   "Yüklü bileşenler"  one row per loaded component with attributes, one column per panel field ("Gösterilecek alanlar");
//                       column filters (AND, Turkish case-insensitive substring), header sort (asc → desc → off), rows
//                       select / fit in the model, "Süzülenleri seç", Excel export of the filtered + sorted rows.
//   "Dizin"             the key attribute values of attribute-index.json (GET api/index/values, paged); a row click loads
//                       the files holding that value.
// The dialog does not cover the whole page: the model stays visible (and clickable) around it.  It opens docked above
// the bottom toolbar; its title row moves it, its lower right corner sizes it (CSS resize), a double click on the title
// row puts it back.  Columns start as wide as their longest value (up to FIT_MAX); a header edge drags one column wider
// or narrower, a double click on it fits the column again.  Place, size and dragged widths are kept in localStorage
// (apart for the Excel pane).  Only the visible rows are in
// the DOM (fixed row height, a spacer, re-render on scroll).  Every text from the model or the server goes in by textContent.
// The page hands its internals in through `ctx` (see installAttrTable).
import { buildRows, filterRows, sortRows, visibleWindow } from "./attr-table.mjs";
import { parseNumber, needsLoadConfirm } from "../addin/addin-logic.mjs";

const TAB_KEY = "pyiviewcad.xkt.attrTable.tab";          // localStorage: the tab shown last ("loaded" | "index")
const ROW_H = 22;                                          // px, fixed: the virtual list depends on it (CSS .at-row too)
const FILTER_MS = 150;                                     // column filter debounce
const SEARCH_MS = 300;                                     // index search debounce (a server request)
const PAGE = 100;                                          // index rows per request ("Daha fazla" fetches the next page)
const CHUNK = 500;                                         // components read per step while the table is built (a pause every ~40 ms)
const BOX_KEY = "pyiviewcad.xkt.attrTable.box";           // localStorage (+ ".addin" in the Excel pane): { left, top, width, height }
const COLS_KEY = "pyiviewcad.xkt.attrTable.cols.";        // localStorage (+ grid name, + ".addin"): { column label: px } dragged
const FIT_MIN = 60, FIT_MAX = 520;                         // px: a column fitted to its content
const COL_MIN = 40, COL_MAX = 1600;                        // px: a column dragged by its header edge
const FIT_SAMPLES = 200;                                   // the longest values measured per column (by length first)
const MARGIN = 8;                                          // px the dialog keeps from the window edges

const fmt = (n) => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, " ");    // 69 086
const el = (tag, cls, text) => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text != null) e.textContent = text;
  return e;
};
const pause = () => new Promise((resolve) => setTimeout(resolve, 0));
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
function readJson(key) {
  try { const v = JSON.parse(localStorage.getItem(key) || "null"); return v && typeof v === "object" ? v : null; } catch { return null; }
}
function writeJson(key, v) { try { localStorage.setItem(key, JSON.stringify(v)); } catch { /* storage off */ } }
let measureCtx = null;
/** px width of each text in the computed font of `ref`. */
function textWidth(ref, texts) {
  measureCtx = measureCtx || document.createElement("canvas").getContext("2d");
  const cs = getComputedStyle(ref);
  measureCtx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
  let w = 0;
  for (const t of texts) w = Math.max(w, measureCtx.measureText(t).width);
  return w;
}

/**
 * A fixed-row-height virtual grid inside `host` (an element that scrolls).  rows: [{ cells: string[] }] (not copied).
 * opts: { filters: bool, sortable: bool, emptyText() -> string, onRowClick(index, event), onFilter(col, text),
 *         onSort(col), rowClass(index) -> string, cellTitle(row, col) -> string, widthKey (localStorage key of the
 *         dragged column widths), tx }
 */
function virtualGrid(host, opts) {
  const inner = el("div", "at-inner");
  const head = el("div", "at-head");
  const hrow = el("div", "at-hrow");
  const frow = el("div", "at-frow");
  const body = el("div", "at-body");
  const box = el("div", "at-rows");
  const empty = el("div", "at-empty");
  head.append(hrow);
  if (opts.filters) head.append(frow);
  body.append(box);
  inner.append(head, body, empty);
  host.replaceChildren(inner);
  let rows = [], heads = [], shown = "", frame = 0;
  let labels = [], widths = [], fitRows = [];              // fitRows: the rows the columns were last fitted to
  const dragged = readJson(opts.widthKey) || {};           // label -> px, the widths set by hand

  /** Every column its own width; the last one also takes what is left of the grid; wider than the grid: it scrolls. */
  function applyWidths() {
    const n = widths.length;
    inner.style.setProperty("--at-cols", widths.map((w, i) => (i === n - 1 ? `minmax(${w}px, 1fr)` : w + "px")).join(" "));
    inner.style.minWidth = widths.reduce((sum, w) => sum + w, 0) + "px";
  }
  /** Width of column c fitted to its header and its longest values among `list` (the longest by length are measured). */
  function fitWidth(c, list) {
    let longest = 0;
    for (const r of list) { const n = (r.cells[c] || "").length; if (n > longest) longest = n; }
    const texts = [];
    if (longest) {
      const cut = Math.floor(longest * 0.7);
      for (const r of list) {
        const v = r.cells[c] || "";
        if (v.length >= cut) { texts.push(v); if (texts.length >= FIT_SAMPLES) break; }
      }
    }
    const cellW = texts.length ? textWidth(host, texts) + 14 : 0;            // padding 6 + 6, border, rounding
    const headW = heads[c] ? textWidth(heads[c], [labels[c] + " ▲"]) + 22 : 0; // + the resize edge
    return Math.ceil(clamp(Math.max(cellW, headW), FIT_MIN, FIT_MAX));
  }
  /** The columns not set by hand take the width of their content in `list`. */
  function fitColumns(list) {
    fitRows = list;
    widths = labels.map((label, c) => dragged[label] || fitWidth(c, list));
    applyWidths();
  }
  function saveDragged() { if (opts.widthKey) writeJson(opts.widthKey, dragged); }
  /** The drag edge at the right of header i: drag = width, double click = fitted to the content again. */
  function resizeEdge(i) {
    const edge = el("span", "at-rz");
    edge.title = opts.tx ? opts.tx("Sürükleyin: sütun genişliği · çift tık: içeriğe sığdır") : "";
    edge.addEventListener("click", (e) => e.stopPropagation());              // not a sort
    edge.addEventListener("pointerdown", (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      edge.setPointerCapture(e.pointerId);
      edge.classList.add("on");
      const x0 = e.clientX, w0 = widths[i];
      const move = (m) => { widths[i] = Math.round(clamp(w0 + m.clientX - x0, COL_MIN, COL_MAX)); applyWidths(); };
      const up = () => {
        edge.removeEventListener("pointermove", move);
        edge.classList.remove("on");
        if (widths[i] !== w0) { dragged[labels[i]] = widths[i]; saveDragged(); }
      };
      edge.addEventListener("pointermove", move);
      edge.addEventListener("pointerup", up, { once: true });
      edge.addEventListener("pointercancel", up, { once: true });
    });
    edge.addEventListener("dblclick", (e) => {
      e.stopPropagation();
      delete dragged[labels[i]];
      saveDragged();
      widths[i] = fitWidth(i, fitRows);
      applyWidths();
    });
    return edge;
  }

  function setColumns(next, minWidth = 110) {
    labels = next;
    heads = labels.map((label, i) => {
      const h = el("div", "at-h");
      h.append(el("span", "", label), el("span", "at-arrow"), resizeEdge(i));
      h.title = label;
      if (opts.sortable) h.onclick = () => opts.onSort(i);
      return h;
    });
    widths = labels.map((label) => dragged[label] || minWidth);
    fitRows = [];
    applyWidths();
    hrow.replaceChildren(...heads);
    frow.replaceChildren(...labels.map((label, i) => {
      const cell = el("div");
      const input = el("input");
      input.type = "text";
      input.autocomplete = "off";
      input.placeholder = opts.filterPlaceholder || "";
      input.addEventListener("input", () => opts.onFilter(i, input.value));
      cell.append(input);
      return cell;
    }));
  }
  /** ▲ / ▼ on the sorted column (dir "asc" | "desc" | null). */
  function setSort(col, dir) {
    heads.forEach((h, i) => { h.querySelector(".at-arrow").textContent = i === col && dir ? (dir === "asc" ? " ▲" : " ▼") : ""; });
  }
  function setRows(next) {
    rows = next;
    body.style.height = rows.length * ROW_H + "px";
    empty.hidden = rows.length > 0;
    empty.textContent = rows.length ? "" : (opts.emptyText ? opts.emptyText() : "");
    render(true);
  }
  function render(force = false) {
    const vh = Math.max(0, host.clientHeight - head.offsetHeight);
    const { start, end } = visibleWindow(host.scrollTop, vh, ROW_H, rows.length);
    const key = start + ":" + end;
    if (!force && key === shown) return;
    shown = key;
    box.style.top = start * ROW_H + "px";
    const out = [];
    for (let i = start; i < end; i++) {
      const r = rows[i];
      const line = el("div", "at-row");
      const extra = opts.rowClass ? opts.rowClass(i) : "";
      if (extra) line.classList.add(extra);
      line.dataset.i = String(i);
      r.cells.forEach((v, c) => {
        const cell = el("div", "", v);
        const title = opts.cellTitle ? opts.cellTitle(r, c) : v;
        if (title) cell.title = title;
        line.append(cell);
      });
      out.push(line);
    }
    box.replaceChildren(...out);
  }
  const schedule = () => { if (!frame) frame = requestAnimationFrame(() => { frame = 0; render(); }); };
  host.addEventListener("scroll", schedule, { passive: true });
  new ResizeObserver(schedule).observe(host);
  box.addEventListener("mousedown", (e) => { if (e.shiftKey) e.preventDefault(); });   // a shift range, not a text selection
  box.addEventListener("click", (e) => {
    const line = e.target instanceof Element ? e.target.closest(".at-row") : null;
    if (line) opts.onRowClick(Number(line.dataset.i), e);
  });
  const filterInputs = () => [...frow.querySelectorAll("input")];
  return { setColumns, fitColumns, setSort, setRows, render, filterInputs, scrollTop: () => { host.scrollTop = 0; host.scrollLeft = 0; } };
}

/**
 * ctx = { tx, status, toLogin, canon, scene, attributesOf(id), fields() -> [{ key, label }] (the panel's fields),
 *   picked3d (Set), setSelection(ids), fitSelection() (into the part of the view the dialog leaves free), xlsxBlob, items (file id -> tree item), isLoaded(fileId),
 *   loadBusy() -> bool (a load, a show request, a load question or an Excel data request is going on), loadFiles(ids) -> { done, total, cancelled } (ticks them in the tree, loads
 *   with the progress box and its İptal), askLoad(n, bytes) -> Promise<bool>, confirmBytes, confirmFiles,
 *   keyAttributes() -> [name], hasIndex (the XKT server's api/index/values is there), openFields() (the ⚙ dialog),
 *   addinMode (bool: the place, size and widths are kept apart), dockBottom() -> px (the default place: above the toolbar) }.
 * Returns { open(), close(), isOpen(), selectionChanged(), fieldsChanged() }.
 */
export function installAttrTable(ctx) {
  const { tx, status } = ctx;
  const $ = (id) => document.getElementById(id);
  const dlg = $("attrTable");
  let tab = "loaded";
  try { const saved = localStorage.getItem(TAB_KEY); if (saved === "loaded" || saved === "index") tab = saved; } catch { /* storage off */ }
  if (!ctx.hasIndex) { tab = "loaded"; dlg.querySelector('[data-tab="index"]').hidden = true; }
  const suffix = ctx.addinMode ? ".addin" : "";

  // ---- "Yüklü bileşenler" ------------------------------------------------------------------------------------------
  let scope = "all";                   // "all" | "selected" (a snapshot of picked3d taken when the table is built)
  let columns = [], fieldsKey = "";
  let base = [], sorted = [], view = [];   // the built rows; sorted by the sort column; filtered (what is shown)
  let filters = [];
  let sort = { col: -1, dir: null };
  let built = false, building = false, buildToken = 0;
  let anchorId = null;                 // the row last clicked without Shift: the start of a Shift range
  let ownSelection = false;            // a selection made here (not "Seçim değişti")
  let filterTimer = 0;

  const grid = virtualGrid($("atGrid"), {
    filters: true, sortable: true, filterPlaceholder: tx("Süz..."), widthKey: COLS_KEY + "loaded" + suffix, tx,
    emptyText: () => (building ? tx("Hazırlanıyor...") : base.length ? tx("Süzgece uyan satır yok.")
      : scope === "selected" ? tx("Seçili bileşen yok.") : tx("Yüklü bileşen yok.")),
    rowClass: (i) => (ctx.picked3d.has(view[i].id) ? "sel" : ""),
    onSort: (col) => {
      if (sort.col !== col) sort = { col, dir: "asc" };
      else sort = sort.dir === "asc" ? { col, dir: "desc" } : { col: -1, dir: null };
      resort();
    },
    onFilter: (col, text) => {
      filters[col] = text.trim();
      clearTimeout(filterTimer);
      filterTimer = setTimeout(applyView, FILTER_MS);
    },
    onRowClick: (i, e) => {
      const row = view[i];
      if (!row) return;
      if (e.shiftKey && anchorId !== null) {
        const a = view.findIndex((r) => r.id === anchorId);
        if (a >= 0) {
          const ids = new Set(e.ctrlKey || e.metaKey ? ctx.picked3d : []);
          for (let k = Math.min(a, i); k <= Math.max(a, i); k++) ids.add(view[k].id);
          select(ids, false);
          return;
        }
      }
      anchorId = row.id;
      if (e.ctrlKey || e.metaKey) {
        const ids = new Set(ctx.picked3d);
        if (ids.has(row.id)) ids.delete(row.id); else ids.add(row.id);
        select(ids, false);
      } else select([row.id], true);
    },
  });

  function select(ids, fit) {
    ownSelection = true;
    try { ctx.setSelection(ids); } finally { ownSelection = false; }
    if (fit) ctx.fitSelection();
    grid.render(true);
  }
  function setCount() {
    $("atCount").textContent = building ? tx("Hazırlanıyor...")
      : view.length === base.length ? tx("{n} satır", { n: fmt(base.length) })
      : tx("{n} / {m} satır", { n: fmt(view.length), m: fmt(base.length) });
  }
  function applyView() {
    clearTimeout(filterTimer);
    view = filterRows(sorted, filters);
    setCount();
    grid.setRows(view);
  }
  function resort() {
    sorted = sort.col < 0 ? base : sortRows(base, sort.col, sort.dir, parseNumber);
    grid.setSort(sort.col, sort.dir);
    applyView();
  }
  function hasValue(attrs) {
    for (const k in attrs) { const v = attrs[k]; if (v !== "" && v != null) return true; }
    return false;
  }
  function markStale(text) {
    $("atStaleText").textContent = text + " — ";
    $("atStale").hidden = false;
  }
  /** Reads the components into the value matrix in slices (the page stays responsive with ~70 000 of them).  The
   *  filters and the sort stay when the columns did not change (Yenile, scope), else they are reset. */
  async function build() {
    const token = ++buildToken;
    const fields = ctx.fields();
    const key = JSON.stringify(fields.map((f) => [f.key, f.label]));
    $("atStale").hidden = true;
    building = true;
    base = sorted = view = [];
    setCount();
    if (key !== fieldsKey) {
      fieldsKey = key;
      columns = fields.map((f) => f.label);
      filters = columns.map(() => "");
      sort = { col: -1, dir: null };
      grid.setColumns(columns);
      grid.setSort(-1, null);
    }
    grid.setRows([]);
    const ids = scope === "selected" ? [...ctx.picked3d].filter((id) => ctx.scene.objects[id]) : Object.keys(ctx.scene.objects);
    const rows = [];
    let t0 = performance.now();
    for (let i = 0; i < ids.length; i += CHUNK) {
      const objects = [];
      for (let k = i; k < Math.min(ids.length, i + CHUNK); k++) {
        const attrs = ctx.attributesOf(ids[k]);
        if (hasValue(attrs)) objects.push({ id: ids[k], attrs });
      }
      for (const r of buildRows(objects, fields, ctx.canon).rows) rows.push(r);
      if (performance.now() - t0 > 40) {
        await pause();
        if (token !== buildToken) return;            // closed, or built again meanwhile
        t0 = performance.now();
      }
    }
    building = false;
    built = true;
    base = rows;
    grid.fitColumns(rows);
    anchorId = null;
    resort();
  }
  function clearLoaded() {
    buildToken++;
    building = built = false;
    base = sorted = view = [];
    grid.setRows([]);
  }

  for (const radio of dlg.querySelectorAll('input[name="atScope"]')) {
    radio.onchange = () => { if (radio.checked) { scope = radio.value; build(); } };
  }
  $("atRefresh").onclick = () => build();
  $("atFields").onclick = () => ctx.openFields();
  $("atPickAll").onclick = () => {
    if (!view.length) { status(tx("Seçilecek satır yok.")); return; }
    select(view.map((r) => r.id), true);
    status(tx("{n} bileşen seçildi.", { n: ctx.picked3d.size }));
  };
  const onModels = () => { if (!dlg.hidden && built) markStale(tx("Model değişti")); };
  ctx.scene.on("modelLoaded", onModels);
  ctx.scene.on("modelUnloaded", onModels);

  // ---- "Dizin" -----------------------------------------------------------------------------------------------------
  const idx = { rows: [], total: 0, token: 0, building: false, started: false, message: "" };
  let searchTimer = 0;
  let loadingFiles = false;
  const idxGrid = virtualGrid($("atIdxGrid"), {
    widthKey: COLS_KEY + "index" + suffix, tx,
    emptyText: () => idx.message || tx("Eşleşen değer yok."),
    cellTitle: (row, col) => (col === 3 ? row.files.map((f) => f.path || f.name).join("\n") : row.cells[col]),
    onRowClick: (i) => loadValue(idx.rows[i]),
  });
  idxGrid.setColumns([tx("Öznitelik"), tx("Değer"), tx("Dosya sayısı"), tx("Dosyalar")], 120);

  function fillAttrs() {
    const sel = $("atAttr");
    if (sel.options.length) return;
    for (const name of ctx.keyAttributes()) {
      const o = el("option", "", name);
      o.value = name;
      sel.append(o);
    }
  }
  function idxInfo() {
    $("atIdxCount").textContent = !idx.rows.length && !idx.total ? ""
      : tx("{n} / {m} değer", { n: fmt(idx.rows.length), m: fmt(idx.total) }) + (idx.building ? tx(" · dizin kuruluyor, sonuçlar eksik olabilir") : "");
    $("atMore").hidden = idx.rows.length >= idx.total;
  }
  function search() {
    clearTimeout(searchTimer);
    idx.token++;
    idx.rows = [];
    idx.total = 0;
    idx.message = "";
    idxGrid.scrollTop();
    idxGrid.setRows(idx.rows);
    idxInfo();
    fetchPage(0);
  }
  async function fetchPage(offset) {
    const token = idx.token;
    const p = new URLSearchParams({ attr: $("atAttr").value, q: $("atQ").value.trim(), exact: $("atExact").checked ? "1" : "0",
                                    offset: String(offset), limit: String(PAGE) });
    $("atMore").disabled = true;
    $("atIdxMsg").textContent = tx("Aranıyor...");
    let resp = null, body = null;
    try {
      resp = await fetch("api/index/values?" + p);
      body = await resp.json().catch(() => null);
    } catch { /* below */ }
    if (token !== idx.token) return;                 // a newer search replaced this one
    $("atMore").disabled = false;
    $("atIdxMsg").textContent = "";
    if (resp && resp.status === 401) { ctx.toLogin(); return; }
    if (!resp || !resp.ok || !body || !Array.isArray(body.rows)) {
      idx.message = !resp ? tx("Sunucuya ulaşılamadı.")
        : resp.status === 503 ? tx("Öznitelik dizini hazırlanıyor, az sonra yeniden deneyin.")
        : resp.status === 400 ? tx("Bu öznitelik dizinde yok.")
        : tx("Dizin okunamadı: ") + ((body && body.error) || "HTTP " + resp.status);
      idxGrid.setRows(idx.rows);
      $("atIdxMsg").textContent = idx.rows.length ? idx.message : "";
      return;
    }
    for (const r of body.rows) {
      const files = Array.isArray(r.files) ? r.files : [];
      idx.rows.push({ value: String(r.value), count: Number(r.count) || files.length, files, attr: String(body.attr ?? ""),
                      cells: [String(body.attr ?? ""), String(r.value), String(r.count ?? files.length), files.map((f) => f.name).join(", ")] });
    }
    idx.total = Number(body.total) || 0;
    idx.building = !!body.building;
    idxGrid.fitColumns(idx.rows);
    idxGrid.setRows(idx.rows);
    idxInfo();
  }
  async function loadValue(row) {
    if (!row) return;
    if (loadingFiles || ctx.loadBusy()) { status(tx("Başka bir yükleme sürüyor; bitince yeniden deneyin.")); return; }
    const known = row.files.filter((f) => ctx.items.has(f.id));
    if (!known.length) { status(tx("Bu değerin dosyaları dosya listesinde yok.")); return; }
    const missing = known.map((f) => f.id).filter((id) => !ctx.isLoaded(id));
    if (!missing.length) { status(tx("Bu değerin dosyaları zaten yüklü ({n} dosya).", { n: known.length })); return; }
    const bytes = missing.reduce((s, id) => s + (ctx.items.get(id)?.bytes || 0), 0);
    loadingFiles = true;
    try {
      if (needsLoadConfirm(missing.length, bytes, { maxFiles: ctx.confirmFiles, maxBytes: ctx.confirmBytes })) {
        if (!(await ctx.askLoad(missing.length, bytes))) { status(tx("Yükleme iptal edildi.")); return; }
        if (ctx.loadBusy()) { status(tx("Başka bir yükleme sürüyor; bitince yeniden deneyin.")); return; }   // began meanwhile
      }
      const loaded = await ctx.loadFiles(missing);
      status(loaded.cancelled ? tx("Yükleme iptal edildi ({n}/{m} dosya).", { n: loaded.done, m: loaded.total })
                              : tx("{n} dosya yüklendi", { n: loaded.done }));
    } catch (e) {
      status(tx("Dosyalar yüklenemedi: ") + (e && e.message || e));
    } finally { loadingFiles = false; }
  }
  $("atAttr").onchange = search;
  $("atExact").onchange = search;
  $("atQ").addEventListener("input", () => { clearTimeout(searchTimer); searchTimer = setTimeout(search, SEARCH_MS); });
  $("atQ").addEventListener("keydown", (e) => { if (e.key === "Enter") search(); });
  $("atMore").onclick = () => fetchPage(idx.rows.length);

  // ---- dialog ------------------------------------------------------------------------------------------------------
  // Placed by left / top / width / height in px once open (no transform, so the CSS resize corner follows the mouse).
  // Saved: the place after a move, the size after a resize; what is not saved comes from the default (above the toolbar).
  const boxKey = BOX_KEY + suffix;
  let saved = readJson(boxKey) || {};
  let placing = false;                                       // the dialog's own size changes (not the user's resize)
  const num = (v) => (Number.isFinite(v) && v > 0 ? v : null);
  function place() {
    placing = true;
    const s = dlg.style;
    s.width = num(saved.width) ? saved.width + "px" : "";
    s.height = num(saved.height) ? saved.height + "px" : "";
    s.bottom = s.top = s.left = "";
    const r = dlg.getBoundingClientRect();
    const w = Math.min(r.width, innerWidth - 2 * MARGIN), h = Math.min(r.height, innerHeight - 2 * MARGIN);
    let left, top;
    if (Number.isFinite(saved.left) && Number.isFinite(saved.top)) { left = saved.left; top = saved.top; }
    else { left = (innerWidth - w) / 2; top = innerHeight - ctx.dockBottom() - h; }
    s.left = Math.round(clamp(left, MARGIN, Math.max(MARGIN, innerWidth - w - MARGIN))) + "px";
    s.top = Math.round(clamp(top, MARGIN, Math.max(MARGIN, innerHeight - h - MARGIN))) + "px";
    s.bottom = "auto";
    requestAnimationFrame(() => { placing = false; });
  }
  function keepInside() { if (!dlg.hidden) place(); }
  addEventListener("resize", keepInside);
  let sizeTimer = 0;
  new ResizeObserver(() => {                                 // the CSS resize corner: keep the new size
    if (dlg.hidden || placing) return;
    clearTimeout(sizeTimer);
    sizeTimer = setTimeout(() => {
      // the inline size the corner wrote (not the shown one: max-width / max-height shrink it in a narrow window, and
      // that must not become the saved size)
      const width = parseFloat(dlg.style.width), height = parseFloat(dlg.style.height);
      if (dlg.hidden || !num(width) || !num(height) || (width === saved.width && height === saved.height)) return;
      saved = { ...saved, width: Math.round(width), height: Math.round(height) };
      writeJson(boxKey, saved);
    }, 300);
  }).observe(dlg);
  const titleRow = dlg.querySelector(".at-top");
  const handleTarget = (t) => t instanceof Element && !t.closest("button, input, select, label, a");
  titleRow.addEventListener("pointerdown", (e) => {
    if (e.button !== 0 || !handleTarget(e.target)) return;
    e.preventDefault();
    titleRow.setPointerCapture(e.pointerId);
    dlg.classList.add("at-moving");
    const r = dlg.getBoundingClientRect(), x0 = e.clientX - r.left, y0 = e.clientY - r.top;
    const move = (m) => {
      dlg.style.left = Math.round(clamp(m.clientX - x0, MARGIN, Math.max(MARGIN, innerWidth - r.width - MARGIN))) + "px";
      dlg.style.top = Math.round(clamp(m.clientY - y0, MARGIN, Math.max(MARGIN, innerHeight - r.height - MARGIN))) + "px";
    };
    const up = () => {
      titleRow.removeEventListener("pointermove", move);
      dlg.classList.remove("at-moving");
      const now = dlg.getBoundingClientRect();
      if (Math.round(now.left) !== Math.round(r.left) || Math.round(now.top) !== Math.round(r.top)) {
        saved = { ...saved, left: Math.round(now.left), top: Math.round(now.top) };
        writeJson(boxKey, saved);
      }
    };
    titleRow.addEventListener("pointermove", move);
    titleRow.addEventListener("pointerup", up, { once: true });
    titleRow.addEventListener("pointercancel", up, { once: true });
  });
  titleRow.addEventListener("dblclick", (e) => {                 // back to the default place and size
    if (!handleTarget(e.target)) return;
    saved = {};
    try { localStorage.removeItem(boxKey); } catch { /* storage off */ }
    place();
  });

  function showTab(next) {
    tab = next;
    try { localStorage.setItem(TAB_KEY, tab); } catch { /* storage off */ }
    for (const b of dlg.querySelectorAll(".at-tabs button")) b.classList.toggle("on", b.dataset.tab === tab);
    $("atLoaded").hidden = tab !== "loaded";
    $("atIndex").hidden = tab !== "index";
    if (tab === "loaded") { if (!built && !building) build(); else { grid.render(true); } }
    else {
      fillAttrs();
      if (!idx.started || (idx.message && !idx.rows.length)) { idx.started = true; search(); }   // first time, or after an error
      else idxGrid.render(true);
    }
  }
  for (const b of dlg.querySelectorAll(".at-tabs button")) b.onclick = () => showTab(b.dataset.tab);

  async function exportRows() {
    let rows, name;
    if (tab === "loaded") {
      if (!built) return;
      rows = [columns, ...view.map((r) => r.cells)];
      name = "oznitelikler.xlsx";
    } else {
      rows = [[tx("Öznitelik"), tx("Değer"), tx("Dosya sayısı"), tx("Dosyalar")],
              ...idx.rows.map((r) => [r.attr, r.value, r.count, r.files.map((f) => f.name).join("; ")])];
      name = "oznitelik-dizini.xlsx";
    }
    if (rows.length < 2) { status(tx("Aktarılacak satır yok.")); return; }
    try {
      const blob = await ctx.xlsxBlob({ sheets: [{ name: tab === "loaded" ? tx("Öznitelikler") : tx("Dizin"), rows }] });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = name;
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 2000);
      status(tx("{n} satır, {k} sütun indirildi.", { n: rows.length - 1, k: rows[0].length }));
    } catch (e) { status(tx("Yazılamadı: ") + (e && e.message || e)); }
  }
  $("atExport").onclick = exportRows;

  function open() {
    if (!dlg.hidden) return;
    dlg.hidden = false;
    place();
    fieldsKey = "";                      // the column filters and the sort start empty on every open
    for (const radio of dlg.querySelectorAll('input[name="atScope"]')) radio.checked = radio.value === scope;
    built = false;
    showTab(tab);
  }
  function close() {
    dlg.hidden = true;
    clearTimeout(filterTimer);
    clearTimeout(searchTimer);
    $("atStale").hidden = true;
    clearLoaded();                       // the value matrix is built again on the next open
  }
  $("atClose").onclick = close;

  return {
    open, close,
    isOpen: () => !dlg.hidden,
    /** The model selection changed (any source): the highlighted rows follow; a snapshot of the selection is stale. */
    selectionChanged() {
      if (dlg.hidden || !built) return;
      grid.render(true);
      if (scope === "selected" && !ownSelection) markStale(tx("Seçim değişti"));
    },
    /** The panel fields changed (⚙): the columns follow. */
    fieldsChanged() { if (!dlg.hidden && (built || building)) build(); },
  };
}
