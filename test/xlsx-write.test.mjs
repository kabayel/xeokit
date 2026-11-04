import test from "node:test";
import assert from "node:assert/strict";
import { inflateRawSync } from "node:zlib";
import { xlsxBlob, addinParts, settingsSheet } from "../viewer/lib/xlsx-write.mjs";
import { ADDIN_ID } from "../viewer/addin/addin-logic.mjs";

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
const crc32 = (u8) => { let c = 0xffffffff; for (const b of u8) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };

/** A zip (Buffer) -> Map(name -> text), checking every entry's sizes and CRC against its central directory record. */
function readZip(buf) {
  let end = -1;
  for (let i = buf.length - 22; i >= 0; i--) if (buf.readUInt32LE(i) === 0x06054b50) { end = i; break; }
  assert.ok(end >= 0, "end of central directory");
  const count = buf.readUInt16LE(end + 10);
  let p = buf.readUInt32LE(end + 16);
  const out = new Map();
  for (let n = 0; n < count; n++) {
    assert.equal(buf.readUInt32LE(p), 0x02014b50, "central directory entry");
    const method = buf.readUInt16LE(p + 10), crc = buf.readUInt32LE(p + 16);
    const packed = buf.readUInt32LE(p + 20), size = buf.readUInt32LE(p + 24);
    const nameLen = buf.readUInt16LE(p + 28), extraLen = buf.readUInt16LE(p + 30), commentLen = buf.readUInt16LE(p + 32);
    const local = buf.readUInt32LE(p + 42);
    const name = buf.toString("utf8", p + 46, p + 46 + nameLen);
    assert.equal(buf.readUInt32LE(local), 0x04034b50, "local header of " + name);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const data = buf.subarray(start, start + packed);
    assert.equal(method, 8, "deflated: " + name);
    const raw = inflateRawSync(data);
    assert.equal(raw.length, size, "size of " + name);
    assert.equal(crc32(raw), crc, "CRC of " + name);
    out.set(name, raw.toString("utf8"));
    p += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}
const bufferOf = async (blob) => Buffer.from(await blob.arrayBuffer());

test("settingsSheet: the Ayarlar sheet with the server address and an empty page row", () => {
  assert.deepEqual(settingsSheet("https://x.example"), { name: "Ayarlar", rows: [["Sunucu", "https://x.example"], ["Sayfa", ""]] });
});

test("xlsxBlob: two sheets with the add-in parts make a valid zip with every part wired", async () => {
  const store = "\\\\sunucu\\eklentiler & <test>";
  const blob = await xlsxBlob({
    sheets: [{ name: "Veri", rows: [["Pipeline Reference", "Count"], ["P-1", 12], ["P-2", "3.5"], ["0012", "a\u0001b"]] },
             settingsSheet("https://x.example")],
    ...addinParts({ store, manifestId: ADDIN_ID }),
  });
  assert.equal(blob.type, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  const zip = readZip(await bufferOf(blob));
  assert.deepEqual([...zip.keys()].sort(), ["[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/webextensions/_rels/taskpanes.xml.rels",
    "xl/webextensions/taskpanes.xml", "xl/webextensions/webextension1.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]);

  const types = zip.get("[Content_Types].xml");
  assert.match(types, /<Override PartName="\/xl\/worksheets\/sheet1.xml" ContentType="application\/vnd.openxmlformats-officedocument.spreadsheetml.worksheet\+xml"\/>/);
  assert.match(types, /<Override PartName="\/xl\/worksheets\/sheet2.xml" ContentType="application\/vnd.openxmlformats-officedocument.spreadsheetml.worksheet\+xml"\/>/);
  assert.ok(types.includes('<Override PartName="/xl/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>'));
  assert.ok(types.includes('<Override PartName="/xl/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/>'));

  const rels = zip.get("_rels/.rels");
  assert.ok(rels.includes('Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"'));
  assert.ok(rels.includes('Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="xl/webextensions/taskpanes.xml"'));

  const ext = zip.get("xl/webextensions/webextension1.xml");
  assert.ok(ext.includes(`<we:reference id="${ADDIN_ID}" version="1.0.0.0" store="\\\\sunucu\\eklentiler &amp; &lt;test&gt;" storeType="FileSystem"/>`));
  assert.match(ext, /^<\?xml[^>]*\?><we:webextension xmlns:we="http:\/\/schemas.microsoft.com\/office\/webextensions\/webextension\/2010\/11" id="\{[0-9A-F-]{36}\}">/);
  assert.ok(ext.includes('<we:properties><we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties>'), "auto-show property");
  assert.ok(zip.get("xl/webextensions/taskpanes.xml").includes('<we:taskpane dockstate="right" visibility="1" width="350" row="1">'));
  assert.ok(zip.get("xl/webextensions/_rels/taskpanes.xml.rels").includes(
    'Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"'));

  const book = zip.get("xl/workbook.xml");
  assert.ok(book.includes('<sheet name="Veri" sheetId="1" r:id="rId1"/><sheet name="Ayarlar" sheetId="2" r:id="rId2"/>'));
  const bookRels = zip.get("xl/_rels/workbook.xml.rels");
  assert.ok(bookRels.includes('Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"'));

  const data = zip.get("xl/worksheets/sheet1.xml");
  assert.ok(data.includes('<c r="B2"><v>12</v></c>'), "number as a numeric cell");
  assert.ok(data.includes('<c r="B3"><v>3.5</v></c>'), "numeric text as a numeric cell");
  assert.ok(data.includes('<c r="A4" t="inlineStr"><is><t xml:space="preserve">0012</t></is></c>'), "leading zeros stay text");
  assert.ok(data.includes('<c r="B4" t="inlineStr"><is><t xml:space="preserve">ab</t></is></c>'), "control characters stripped");
  assert.ok(data.includes('<col min="1" max="1" width="20" customWidth="1"/>'), "column width from the longest cell");
  const settings = zip.get("xl/worksheets/sheet2.xml");
  assert.ok(settings.includes('<c r="A1" t="inlineStr"><is><t xml:space="preserve">Sunucu</t></is></c><c r="B1" t="inlineStr"><is><t xml:space="preserve">https://x.example</t></is></c>'));
  assert.ok(settings.includes('<row r="2"><c r="A2" t="inlineStr"><is><t xml:space="preserve">Sayfa</t></is></c></row>'));
});

test("xlsxBlob: one sheet without extras keeps the plain package; bad sheet names are cleaned", async () => {
  const zip = readZip(await bufferOf(await xlsxBlob({ sheets: [{ name: "a/b:c*[d]?", rows: [["x"]] }] })));
  assert.deepEqual([...zip.keys()], ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/worksheets/sheet1.xml"]);
  assert.ok(!zip.get("[Content_Types].xml").includes("webextension"));
  assert.ok(!zip.get("_rels/.rels").includes("rId2"));
  assert.ok(zip.get("xl/workbook.xml").includes('<sheet name="a b c  d  " sheetId="1" r:id="rId1"/>'));
});

test("addinParts: EXCatalog store type for a centrally deployed add-in", () => {
  const ext = addinParts({ store: "EXCatalog", storeType: "EXCatalog", manifestId: ADDIN_ID }).extraParts[0][1];
  assert.ok(ext.includes(`<we:reference id="${ADDIN_ID}" version="1.0.0.0" store="EXCatalog" storeType="EXCatalog"/>`));
  assert.ok(addinParts({ store: "s", manifestId: ADDIN_ID }).extraParts[0][1].includes('storeType="FileSystem"'), "default stays FileSystem");
});

test("addinParts: a new GUID per call", () => {
  const a = addinParts({ store: "s", manifestId: ADDIN_ID }).extraParts[0][1];
  const b = addinParts({ store: "s", manifestId: ADDIN_ID }).extraParts[0][1];
  assert.notEqual(a.match(/id="\{([^}]+)\}"/)[1], b.match(/id="\{([^}]+)\}"/)[1]);
});
