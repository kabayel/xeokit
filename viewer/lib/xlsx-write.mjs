// A small .xlsx writer without a library: a zip (deflate-raw entries) of the SpreadsheetML parts, inline strings.
// Runs in the browser (the viewer's "Excel'e aktar") and in Node 20 (server.mjs, the add-in templates): it only
// needs the globals Blob, Response, CompressionStream, TextEncoder and crypto.getRandomValues.
//   xlsxBlob({ sheets: [{ name, rows }], extraParts, extraRels, extraContentTypes }) -> Promise<Blob>
//   addinParts({ store, manifestId })  the parts that open the Excel add-in's task pane with the workbook
//   settingsSheet(serverUrl)           the "Ayarlar" sheet the add-in reads the server address from

const SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

const xmlEsc = (s) => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
function cellRef(col, row) {
  let s = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s + row;
}
/** A cell: numbers (or strings that are exactly a number) as numeric cells, everything else as inline text. */
function cellXml(v, col, row) {
  if (v === "" || v == null) return "";
  const n = typeof v === "number" ? v
    : typeof v === "string" && v.trim() !== "" && String(Number(v)) === v.trim() ? Number(v) : NaN;
  return Number.isFinite(n) ? `<c r="${cellRef(col, row)}"><v>${n}</v></c>`
    : `<c r="${cellRef(col, row)}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
}
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
function crc32(u8) {
  let c = 0xffffffff;
  for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}
/** [[name, text], ...] -> a zip (deflated entries) as a Blob. */
async function zipParts(parts) {
  const enc = new TextEncoder(), chunks = [], central = [];
  const d = new Date();
  const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
  const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  const header = (f, isCentral) => {
    const b = new DataView(new ArrayBuffer(isCentral ? 46 : 30));
    let i = 0;
    const u16 = (v) => { b.setUint16(i, v, true); i += 2; };
    const u32 = (v) => { b.setUint32(i, v, true); i += 4; };
    u32(isCentral ? 0x02014b50 : 0x04034b50);
    if (isCentral) u16(20);
    u16(20); u16(0x0800); u16(8); u16(dosTime); u16(dosDate);
    u32(f.crc); u32(f.data.length); u32(f.size); u16(f.name.length); u16(0);
    if (isCentral) { u16(0); u16(0); u16(0); u32(0); u32(f.offset); }
    return b.buffer;
  };
  let offset = 0;
  for (const [name, text] of parts) {
    const raw = enc.encode(text);
    const stream = new Blob([raw]).stream().pipeThrough(new CompressionStream("deflate-raw"));
    const f = { name: enc.encode(name), data: new Uint8Array(await new Response(stream).arrayBuffer()), size: raw.length, crc: crc32(raw), offset };
    chunks.push(header(f, false), f.name, f.data);
    offset += 30 + f.name.length + f.data.length;
    central.push(f);
  }
  const dirStart = offset;
  for (const f of central) { chunks.push(header(f, true), f.name); offset += 46 + f.name.length; }
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, central.length, true);
  end.setUint16(10, central.length, true);
  end.setUint32(12, offset - dirStart, true);
  end.setUint32(16, dirStart, true);
  chunks.push(end.buffer);
  return new Blob(chunks, { type: SHEET_TYPE });
}
/** rows: [[cell, ...], ...] -> the worksheet XML; column widths follow the longest cell (8..60). */
function sheetXml(rows) {
  const widths = (rows[0] || []).map((_, c) => Math.min(60, Math.max(8, ...rows.map((r) => String(r[c] ?? "").length + 2))));
  return `${XML_HEAD}
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${widths.length ? `<cols>${
    widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>` : ""}<sheetData>${
    rows.map((cells, r) => `<row r="${r + 1}">${cells.map((v, c) => cellXml(v, c, r + 1)).join("")}</row>`).join("")}</sheetData></worksheet>`;
}
const sheetName = (s) => xmlEsc(String(s ?? "").replace(/[\\/?*[\]:]/g, " ").slice(0, 31) || "Sheet1");
const relsXml = (rels) => `${XML_HEAD}<Relationships xmlns="${REL_NS}">${
  rels.map((r, i) => `<Relationship Id="rId${i + 1}" Type="${xmlEsc(r.type)}" Target="${xmlEsc(r.target)}"/>`).join("")}</Relationships>`;

/** A workbook: one worksheet per entry of `sheets` (the first row of each is its header), plus any extra parts
 *  (`[path, text]`), root relationships (`{ type, target }`, ids after rId1) and content type overrides
 *  (`{ partName, contentType }`). */
export function xlsxBlob({ sheets, extraParts = [], extraRels = [], extraContentTypes = [] }) {
  if (!Array.isArray(sheets) || !sheets.length) throw new Error("xlsxBlob: at least one sheet");
  const overrides = [
    { partName: "/xl/workbook.xml", contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" },
    ...sheets.map((_, i) => ({ partName: `/xl/worksheets/sheet${i + 1}.xml`,
                               contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" })),
    ...extraContentTypes,
  ];
  return zipParts([
    ["[Content_Types].xml", `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${
      overrides.map((o) => `<Override PartName="${xmlEsc(o.partName)}" ContentType="${xmlEsc(o.contentType)}"/>`).join("")}</Types>`],
    ["_rels/.rels", relsXml([{ type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", target: "xl/workbook.xml" }, ...extraRels])],
    ["xl/workbook.xml", `${XML_HEAD}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${
      sheets.map((s, i) => `<sheet name="${sheetName(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets></workbook>`],
    ["xl/_rels/workbook.xml.rels", relsXml(sheets.map((_, i) => ({
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet", target: `worksheets/sheet${i + 1}.xml` })))],
    ...sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s.rows || [])]),
    ...extraParts,
  ]);
}

/** A random GUID, upper case (crypto.randomUUID needs a secure context in browsers; getRandomValues does not). */
function guid() {
  const b = crypto.getRandomValues(new Uint8Array(16));
  b[6] = (b[6] & 0x0f) | 0x40;
  b[8] = (b[8] & 0x3f) | 0x80;
  const h = [...b].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}`;
}

/** The parts that make Excel open the add-in `manifestId` from the shared-folder catalog `store` (a UNC path) in a
 *  task pane on the right when the workbook is opened.  Spread into xlsxBlob's spec. */
/** `storeType` FileSystem: a shared-folder catalog (`store` = its UNC path); EXCatalog: an add-in deployed from the
 *  Microsoft 365 admin center (Integrated apps), where `store` is also "EXCatalog". */
export function addinParts({ store, manifestId, storeType = "FileSystem" }) {
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  return {
    extraParts: [
      ["xl/webextensions/webextension1.xml", `${XML_HEAD}<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{${guid()}}"><we:reference id="${
        xmlEsc(manifestId)}" version="1.0.0.0" store="${xmlEsc(store)}" storeType="${xmlEsc(storeType)}"/><we:alternateReferences/><we:properties><we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties><we:bindings/><we:snapshot xmlns:r="${R}"/></we:webextension>`],
      ["xl/webextensions/taskpanes.xml", `${XML_HEAD}<we:taskpanes xmlns:we="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"><we:taskpane dockstate="right" visibility="1" width="350" row="1"><we:webextensionref xmlns:r="${
        R}" r:id="rId1"/></we:taskpane></we:taskpanes>`],
      ["xl/webextensions/_rels/taskpanes.xml.rels", relsXml([{ type: "http://schemas.microsoft.com/office/2011/relationships/webextension", target: "webextension1.xml" }])],
    ],
    extraRels: [{ type: "http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes", target: "xl/webextensions/taskpanes.xml" }],
    extraContentTypes: [
      { partName: "/xl/webextensions/taskpanes.xml", contentType: "application/vnd.ms-office.webextensiontaskpanes+xml" },
      { partName: "/xl/webextensions/webextension1.xml", contentType: "application/vnd.ms-office.webextension+xml" },
    ],
  };
}

/** The sheet the add-in reads its server address from (B of the "Sunucu" row); "Sayfa" is written empty, the way
 *  the task pane writes the sheet itself. */
export function settingsSheet(serverUrl) {
  return { name: "Ayarlar", rows: [["Sunucu", serverUrl], ["Sayfa", ""]] };
}
