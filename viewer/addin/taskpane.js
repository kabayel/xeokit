// Office glue of the task pane: reads the "Ayarlar" sheet, loads the viewer in the iframe, forwards the selected
// sheet rows to it.  The decisions live in addin-logic.mjs.
import { rowsFromRange, hasKeyColumn, readServerSetting, readSheetSetting, findSettingRow, selectionWindow, columnWindow, findRowIndexes, findRowsByValues,
         makeSelectionGate } from "./addin-logic.mjs";

const SETTINGS_SHEET = "Ayarlar";
const DEFAULT_KEYS = ["Pipeline Reference", "Unique Spool", "SpoolNumber", "ISOKEY-Unique", "ISOKEY-SPL", "TestPackage", "UID",
                      "External UCI", "Name", "Name or Tag", "LINE NO", "Weld Number", "Item Code"];
const ROW_LIMIT = 500;   // the server's /api/find limit
const REVERSE_MAX_ROWS = 50000;   // bigger sheets: no reverse lookup
const GATE_GRACE_MS = 300;
const KEYS_TTL = 10 * 60 * 1000;
const READY_TIMEOUT_MS = 20000;   // no "ready" from the viewer by then: server down or a login page in the frame
const NOT_READY = "Sunucuya ulaşılamıyor veya giriş bekleniyor";

const $ = (id) => document.getElementById(id);
const frame = $("view");
let serverUrl = null, serverOrigin = null;
let keyAttributes = DEFAULT_KEYS, keysAt = 0;   // keysAt: time of the last successful fetch (0: fetch again)
let dataSheet = null;                           // "Sayfa" of the Ayarlar sheet: the data sheet's name, or null (active sheet)
let lastRows = [];
let readyTimer = null;
const gate = makeSelectionGate();   // up while this pane itself moves the Excel selection
let selectionSeq = 0;   // a slow older read must not overwrite a newer one

const setStatus = (text) => { $("status").textContent = text; };

// A server address: https, or plain http only on this machine.
const validServer = (url) => /^https:\/\/[^\s/]/i.test(url) || /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?(\/|$)/i.test(url);

// Ayarlar sheet -> { url, sheet } (null values when missing); also keeps the data sheet name for later selections.
async function readSettings() {
  const values = await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SETTINGS_SHEET);
    await ctx.sync();
    if (sheet.isNullObject) return null;
    const range = sheet.getUsedRangeOrNullObject();
    range.load("values");
    await ctx.sync();
    return range.isNullObject ? null : range.values;
  });
  dataSheet = values ? readSheetSetting(values) : null;
  return { url: values ? readServerSetting(values) : null, sheet: dataSheet };
}

// Writes the address into the Sunucu row of Ayarlar (appends the row when there is none; makes the sheet when missing).
async function saveSettings(url) {
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SETTINGS_SHEET);
    await ctx.sync();
    if (sheet.isNullObject) {
      ctx.workbook.worksheets.add(SETTINGS_SHEET).getRange("A1:B2").values = [["Sunucu", url], ["Sayfa", ""]];
      await ctx.sync();
      return;
    }
    const used = sheet.getUsedRangeOrNullObject();
    used.load("values,rowIndex,columnIndex,rowCount");
    await ctx.sync();
    if (used.isNullObject) { sheet.getRange("A1:B1").values = [["Sunucu", url]]; await ctx.sync(); return; }
    const i = findSettingRow(used.values, "Sunucu");
    if (i >= 0) sheet.getRangeByIndexes(used.rowIndex + i, used.columnIndex + 1, 1, 1).values = [[url]];
    else sheet.getRangeByIndexes(used.rowIndex + used.rowCount, used.columnIndex, 1, 2).values = [["Sunucu", url]];
    await ctx.sync();
  });
}

// The server's key list; a failed fetch keeps the current list and is tried again on the next event.
async function loadKeyAttributes() {
  if (keysAt && Date.now() - keysAt < KEYS_TTL) return;
  try {
    const res = await fetch(serverUrl.replace(/\/+$/, "") + "/api/settings", { credentials: "include" });
    if (!res.ok) return;
    const body = await res.json();
    keyAttributes = body && Array.isArray(body.keyAttributes) && body.keyAttributes.length ? body.keyAttributes : DEFAULT_KEYS;
    keysAt = Date.now();
  } catch { /* not reachable or not logged in yet: keysAt stays 0 */ }
}

function sendRows() {
  if (!lastRows.length || !frame.contentWindow || !serverOrigin) return;
  frame.contentWindow.postMessage({ type: "show", rows: lastRows }, serverOrigin);
}

// The data sheet of this Excel.run: the "Sayfa" sheet when it is set and exists, else the active sheet.
async function dataSheetOf(ctx) {
  if (dataSheet) {
    const named = ctx.workbook.worksheets.getItemOrNullObject(dataSheet);
    named.load("name");
    await ctx.sync();
    if (!named.isNullObject) return { sheet: named, named: true };
  }
  return { sheet: ctx.workbook.worksheets.getActiveWorksheet(), named: false };
}

// Current selection -> viewer.  Rows are read from the used range's columns, so every row lines up with its header.
// True when rows were sent.
async function onSelection() {
  if (!serverUrl || gate.active) return false;
  const seq = ++selectionSeq;
  try {
    await loadKeyAttributes();
    const data = await Excel.run(async (ctx) => {
      const active = ctx.workbook.worksheets.getActiveWorksheet();
      active.load("name");
      await ctx.sync();
      if (active.name.toLowerCase() === SETTINGS_SHEET.toLowerCase()) return { settings: true };    // the user may be editing Ayarlar: read it again
      const { sheet, named } = await dataSheetOf(ctx);
      if (named && sheet.name !== active.name) return { ignored: true };  // a "Sayfa" is set: other sheets are not data
      const sel = ctx.workbook.getSelectedRange();
      const used = active.getUsedRangeOrNullObject();
      sel.load("rowIndex,rowCount,columnIndex,columnCount");
      used.load("rowIndex,columnIndex,rowCount,columnCount");
      await ctx.sync();
      if (used.isNullObject) return null;
      const win = selectionWindow(sel, used, used.rowIndex, ROW_LIMIT);
      if (!win) return null;
      const cols = columnWindow(sel, used);        // only the selected columns are keys (a whole row keeps them all)
      if (!cols) return null;
      const head = active.getRangeByIndexes(used.rowIndex, cols.columnIndex, 1, cols.columnCount);
      const body = active.getRangeByIndexes(win.rowIndex, cols.columnIndex, win.rowCount, cols.columnCount);
      head.load("values");
      body.load("values");
      await ctx.sync();
      return { header: head.values[0], rows: body.values, capped: win.capped };
    });
    if (seq !== selectionSeq || gate.active) return false;
    if (data?.settings) { await readSettings(); return false; }        // silent
    if (data?.ignored) return false;
    if (!data) { setStatus(""); return false; }
    if (!hasKeyColumn(data.header, keyAttributes)) {
      setStatus("Başlıklar anahtar listesiyle eşleşmiyor: " + keyAttributes.join(", "));
      return false;
    }
    const found = rowsFromRange(data.header, data.rows, keyAttributes);
    setStatus(found.length && data.capped ? "İlk " + ROW_LIMIT + " satır gösteriliyor." : "");
    if (!found.length) return false;
    lastRows = found;
    sendRows();
    return true;
  } catch (e) { if (seq === selectionSeq) setStatus("Excel okunamadı: " + (e.message || e)); return false; }
}

const columnName = (n) => { let s = ""; for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };

// Viewer pick -> select the matching rows of the data sheet (whole used-range width).
async function selectPicked(picked, values) {
  const byValue = Array.isArray(values) ? values : [];   // older pages send none
  if (!Array.isArray(picked) || !(picked.length || byValue.length)) return;
  gate.enter();
  try {
    const count = await Excel.run(async (ctx) => {
      const { sheet, named } = await dataSheetOf(ctx);
      const used = sheet.getUsedRangeOrNullObject();
      used.load("rowIndex,columnIndex,rowCount,columnCount");
      await ctx.sync();
      if (used.isNullObject) return 0;
      if (used.rowCount > REVERSE_MAX_ROWS) return -1;
      used.load("values");
      await ctx.sync();
      // 0-based within values; values[0] is the header.  Key-attribute rows and by-value matches are united.
      const hits = [...new Set([...findRowIndexes(used.values, 0, picked), ...findRowsByValues(used.values, 0, keyAttributes, byValue)])]
        .sort((a, b) => a - b);
      if (!hits.length) return 0;
      const first = columnName(used.columnIndex), last = columnName(used.columnIndex + used.columnCount - 1);
      const blocks = [];                                      // runs of consecutive rows -> one A1 block each
      for (const i of hits) {
        const row = used.rowIndex + i + 1;                    // sheet row number, 1-based
        const open = blocks[blocks.length - 1];
        if (open && open.to === row - 1) open.to = row; else blocks.push({ from: row, to: row });
      }
      if (named) sheet.activate();                            // a selection can only be made on the active sheet
      sheet.getRanges(blocks.map((b) => first + b.from + ":" + last + b.to).join(",")).select();
      await ctx.sync();
      return hits.length;
    });
    if (count < 0) setStatus("Sayfa çok büyük, satır aranmadı");
    else if (count === 0) setStatus("Excel'de eşleşen satır yok");
    else setStatus(count === 1 ? "Excel satırı seçildi" : count + " satır seçildi");
  } catch (e) { setStatus("Excel satırı seçilemedi: " + (e.message || e)); }
  finally {
    // Office raises onSelectionChanged asynchronously, possibly after select() has returned: keep the gate up a moment.
    setTimeout(() => gate.leave(), GATE_GRACE_MS);
  }
}

// The viewer is up (after a login too): the key list may differ now, so fetch it and send the current selection.
async function onReady() {
  clearTimeout(readyTimer);
  readyTimer = null;
  $("setup").style.display = "none";
  if ($("status").textContent === NOT_READY) setStatus("");
  keysAt = 0;
  await loadKeyAttributes();
  if (!(await onSelection())) sendRows();
}

window.addEventListener("message", (event) => {
  if (event.origin !== serverOrigin || event.source !== frame.contentWindow) return;
  const msg = event.data;
  if (!msg || typeof msg.type !== "string") return;
  if (msg.type === "status") setStatus(String(msg.text ?? ""));
  else if (msg.type === "ready") onReady();
  else if (msg.type === "picked") selectPicked(msg.rows, msg.values);
});

function showSetup(url) {
  $("address").value = url || "";
  $("setup").style.display = "flex";
}

async function start(url) {
  serverUrl = url.trim().replace(/\/+$/, "");
  serverOrigin = new URL(serverUrl).origin;
  keysAt = 0;
  $("server").textContent = serverUrl;
  $("setup").style.display = "none";
  setStatus("Yükleniyor…");
  clearTimeout(readyTimer);
  readyTimer = setTimeout(() => { readyTimer = null; setStatus(NOT_READY); showSetup(serverUrl); }, READY_TIMEOUT_MS);
  frame.src = serverUrl + "/?addin=1";
  await loadKeyAttributes();
  onSelection();
}

$("setup").addEventListener("submit", async (e) => {
  e.preventDefault();
  const url = $("address").value.trim();
  if (!validServer(url)) return setStatus("Adres https:// ile (veya http://localhost) başlamalı.");
  try { await saveSettings(url); await start(url); }
  catch (err) { setStatus("Kaydedilemedi: " + (err.message || err)); }
});

Office.onReady(async () => {
  try {
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.onSelectionChanged.add(onSelection);   // workbook level: sheet switches count too
      await ctx.sync();
    });
    const { url } = await readSettings();
    if (url && validServer(url)) return start(url);
    if (url) setStatus("Ayarlar sayfasındaki adres geçersiz.");
    else setStatus("Sunucu adresi girin.");
    showSetup(url);
  } catch (e) { setStatus("Başlatılamadı: " + (e.message || e)); }
});
