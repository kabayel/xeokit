// Office glue of the task pane: reads the "Ayarlar" sheet, loads the viewer in the iframe, forwards the selected
// sheet rows to it.  The decisions live in addin-logic.mjs.
import { rowsFromRange, readServerSetting, selectionWindow, findRowIndexes, makeSelectionGate } from "./addin-logic.mjs";

const SETTINGS_SHEET = "Ayarlar";
const DEFAULT_KEYS = ["Pipeline Reference", "Unique Spool", "SpoolNumber", "ISOKEY-Unique", "ISOKEY-SPL", "TestPackage", "UID",
                      "External UCI", "Name", "Name or Tag", "LINE NO", "Weld Number", "Item Code"];
const ROW_LIMIT = 500;   // the server's /api/find limit
const REVERSE_MAX_ROWS = 50000;   // bigger sheets: no reverse lookup
const GATE_GRACE_MS = 300;
const KEYS_TTL = 10 * 60 * 1000;

const $ = (id) => document.getElementById(id);
const frame = $("view");
let serverUrl = null, serverOrigin = null;
let keyAttributes = DEFAULT_KEYS, keysAt = 0;
let lastRows = [];
const gate = makeSelectionGate();   // up while this pane itself moves the Excel selection
let selectionSeq = 0;   // a slow older read must not overwrite a newer one

const setStatus = (text) => { $("status").textContent = text; };

// A server address: https, or plain http only on this machine.
const validServer = (url) => /^https:\/\/[^\s/]/i.test(url) || /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?(\/|$)/i.test(url);

async function readSettings() {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SETTINGS_SHEET);
    await ctx.sync();
    if (sheet.isNullObject) return null;
    const range = sheet.getUsedRangeOrNullObject();
    range.load("values");
    await ctx.sync();
    return range.isNullObject ? null : readServerSetting(range.values);
  });
}

async function saveSettings(url) {
  await Excel.run(async (ctx) => {
    let sheet = ctx.workbook.worksheets.getItemOrNullObject(SETTINGS_SHEET);
    await ctx.sync();
    if (sheet.isNullObject) sheet = ctx.workbook.worksheets.add(SETTINGS_SHEET);
    sheet.getRange("A1:B2").values = [["Sunucu", url], ["Sayfa", ""]];
    await ctx.sync();
  });
}

async function loadKeyAttributes() {
  if (Date.now() - keysAt < KEYS_TTL) return;
  try {
    const res = await fetch(serverUrl.replace(/\/+$/, "") + "/api/settings", { credentials: "include" });
    const body = res.ok ? await res.json() : null;
    if (body && Array.isArray(body.keyAttributes) && body.keyAttributes.length) keyAttributes = body.keyAttributes;
    else keyAttributes = DEFAULT_KEYS;
  } catch { keyAttributes = DEFAULT_KEYS; }
  keysAt = Date.now();
}

function sendRows() {
  if (!lastRows.length || !frame.contentWindow || !serverOrigin) return;
  frame.contentWindow.postMessage({ type: "show", rows: lastRows }, serverOrigin);
}

// Current selection -> viewer.  Rows are read from the used range's columns, so every row lines up with its header.
async function onSelection() {
  if (!serverUrl || gate.active) return;
  const seq = ++selectionSeq;
  try {
    await loadKeyAttributes();
    const data = await Excel.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      const sel = ctx.workbook.getSelectedRange();
      const used = sheet.getUsedRange();
      sel.load("rowIndex,rowCount");
      used.load("rowIndex,columnIndex,rowCount,columnCount");
      await ctx.sync();
      const win = selectionWindow(sel, used, used.rowIndex, ROW_LIMIT);
      if (!win) return null;
      const head = sheet.getRangeByIndexes(used.rowIndex, used.columnIndex, 1, used.columnCount);
      const body = sheet.getRangeByIndexes(win.rowIndex, used.columnIndex, win.rowCount, used.columnCount);
      head.load("values");
      body.load("values");
      await ctx.sync();
      return { header: head.values[0], rows: body.values, capped: win.capped };
    });
    if (seq !== selectionSeq || !data || gate.active) return;
    const found = rowsFromRange(data.header, data.rows, keyAttributes);
    if (!found.length) return;
    lastRows = found;
    sendRows();
    if (data.capped) setStatus("İlk " + ROW_LIMIT + " satır gösteriliyor.");
  } catch (e) { if (seq === selectionSeq) setStatus("Excel okunamadı: " + (e.message || e)); }
}

const columnName = (n) => { let s = ""; for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };

// Viewer pick -> select the matching sheet rows (whole used-range width).
async function selectPicked(picked) {
  if (!Array.isArray(picked) || !picked.length) return;
  gate.enter();
  try {
    const count = await Excel.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      const used = sheet.getUsedRangeOrNullObject();
      used.load("isNullObject,rowIndex,columnIndex,rowCount,columnCount");
      await ctx.sync();
      if (used.isNullObject) return 0;
      if (used.rowCount > REVERSE_MAX_ROWS) return -1;
      used.load("values");
      await ctx.sync();
      const hits = findRowIndexes(used.values, 0, picked);   // 0-based within values; values[0] is the header
      if (!hits.length) return 0;
      const first = columnName(used.columnIndex), last = columnName(used.columnIndex + used.columnCount - 1);
      const blocks = [];                                      // runs of consecutive rows -> one A1 block each
      for (const i of hits) {
        const row = used.rowIndex + i + 1;                    // sheet row number, 1-based
        const open = blocks[blocks.length - 1];
        if (open && open.to === row - 1) open.to = row; else blocks.push({ from: row, to: row });
      }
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

window.addEventListener("message", (event) => {
  if (event.origin !== serverOrigin || event.source !== frame.contentWindow) return;
  const msg = event.data;
  if (!msg || typeof msg.type !== "string") return;
  if (msg.type === "status") setStatus(String(msg.text ?? ""));
  else if (msg.type === "ready") sendRows();
  else if (msg.type === "picked") selectPicked(msg.rows);
});

async function start(url) {
  serverUrl = url.trim().replace(/\/+$/, "");
  serverOrigin = new URL(serverUrl).origin;
  $("server").textContent = serverUrl;
  $("setup").style.display = "none";
  setStatus("Yükleniyor…");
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
    const url = await readSettings();
    if (url && validServer(url)) return start(url);
    if (url) setStatus("Ayarlar sayfasındaki adres geçersiz.");
    else setStatus("Sunucu adresi girin.");
    $("setup").style.display = "flex";
  } catch (e) { setStatus("Başlatılamadı: " + (e.message || e)); }
});
