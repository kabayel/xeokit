import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { rowsFromRange, findRowIndexes, findRowsByValues, readServerSetting, readSheetSetting, findSettingRow, hasKeyColumn, selectionWindow, columnWindow,
         makeSelectionGate, objectMatchesRow, matchObjectsToRows, ADDIN_ID, canon,
         parseNumber, decimalsOf, matchRowsExact, defaultMode, aggregateRows, colorOfObjects, batches, mergeFindAnswers, unmatchedRows, needsLoadConfirm } from "../viewer/addin/addin-logic.mjs";

const KEYS = ["Pipeline Reference", "UID", "Name"];

test("ADDIN_ID is a GUID v4 and canon strips punctuation", () => {
  assert.match(ADDIN_ID, /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/);
  assert.equal(canon("Pipeline-Reference_1"), "PIPELINEREFERENCE1");
  assert.equal(canon(null), "");
});

test("rowsFromRange: numbers become text, only key columns are kept", () => {
  const rows = rowsFromRange(["Pipeline Reference", "Other"], [[1234, "x"]], KEYS);
  assert.deepEqual(rows, [{ "Pipeline Reference": "1234" }]);
});

test("rowsFromRange: header row inside the selection is skipped", () => {
  const header = ["Pipeline Reference", "Name"];
  assert.deepEqual(rowsFromRange(header, [header, ["P-1", "a"]], KEYS), [{ "Pipeline Reference": "P-1", Name: "a" }]);
});

test("rowsFromRange: rows with every key empty are skipped", () => {
  const rows = rowsFromRange(["UID", "Name"], [["", null], ["u1", ""]], KEYS);
  assert.deepEqual(rows, [{ UID: "u1" }]);
});

test("rowsFromRange: Uid and UID are one key, first column wins", () => {
  const rows = rowsFromRange(["Uid", "UID"], [["first", "second"]], KEYS);
  assert.deepEqual(rows, [{ UID: "first" }]);
});

test("rowsFromRange: no key column gives no rows", () => {
  assert.deepEqual(rowsFromRange(["Foo"], [["a"]], KEYS), []);
});

test("findRowIndexes returns every matching row, excluding the header", () => {
  const values = [["Pipeline Reference", "x"], ["P-1", 1], ["P-2", 2], ["p 1", 3]];
  assert.deepEqual(findRowIndexes(values, 0, [{ "Pipeline Reference": "P-1" }]), [1, 3]);
});

test("findRowIndexes: all keys of the picked row must match; no key column gives []", () => {
  const values = [["UID", "Name"], ["u1", "a"], ["u1", "b"]];
  assert.deepEqual(findRowIndexes(values, 0, [{ UID: "u1", Name: "b" }]), [2]);
  assert.deepEqual(findRowIndexes(values, 0, [{ Missing: "u1" }]), []);
});

test("readServerSetting reads the B value of the Sunucu row, or null", () => {
  assert.equal(readServerSetting([["Sayfa", ""], ["Sunucu", "  https://x.example  "]]), "https://x.example");
  assert.equal(readServerSetting([["Sayfa", "S1"]]), null);
  assert.equal(readServerSetting([["Sunucu", ""]]), null);
  assert.equal(readServerSetting([]), null);
});

test("columnWindow: clips the selected columns to the used range", () => {
  const used = { columnIndex: 2, columnCount: 5 };                       // C..G
  assert.deepEqual(columnWindow({ columnIndex: 3, columnCount: 1 }, used), { columnIndex: 3, columnCount: 1 });   // one cell in D
  assert.deepEqual(columnWindow({ columnIndex: 0, columnCount: 16384 }, used), { columnIndex: 2, columnCount: 5 }); // whole row
  assert.deepEqual(columnWindow({ columnIndex: 5, columnCount: 10 }, used), { columnIndex: 5, columnCount: 2 });   // runs past the end
  assert.equal(columnWindow({ columnIndex: 9, columnCount: 2 }, used), null);                                       // outside
});

test("selectionWindow: clips to the used range, skips the header, caps the count", () => {
  const used = { rowIndex: 2, rowCount: 10 };   // rows 2..11, header is row 2
  assert.deepEqual(selectionWindow({ rowIndex: 5, rowCount: 2 }, used, 2, 500), { rowIndex: 5, rowCount: 2, capped: false });
  assert.deepEqual(selectionWindow({ rowIndex: 0, rowCount: 1048576 }, used, 2, 4), { rowIndex: 3, rowCount: 4, capped: true });
  assert.deepEqual(selectionWindow({ rowIndex: 10, rowCount: 100 }, used, 2, 500), { rowIndex: 10, rowCount: 2, capped: false });
  assert.equal(selectionWindow({ rowIndex: 2, rowCount: 1 }, used, 2, 500), null);     // only the header
  assert.equal(selectionWindow({ rowIndex: 20, rowCount: 3 }, used, 2, 500), null);    // outside
});

test("makeSelectionGate is a nesting counter", () => {
  const gate = makeSelectionGate();
  assert.equal(gate.active, false);
  gate.enter();
  assert.equal(gate.active, true);
  gate.enter();
  gate.leave();
  assert.equal(gate.active, true);
  gate.leave();
  assert.equal(gate.active, false);
  gate.leave();   // an extra leave does not go negative
  gate.enter();
  assert.equal(gate.active, true);
});

test("findRowIndexes: 2,000 picks over 50,000 rows x 3 columns, one pass per column set", () => {
  const values = [["Pipeline Reference", "UID", "Name"]];
  for (let i = 0; i < 50000; i++) values.push(["P-" + i, "U-" + i, "N-" + (i % 7)]);
  values.push(["p 25", "u_25", "n-4"]);                       // a second row for the pick of row 25 (canon equal)
  const picks = [];
  for (let k = 0; k < 2000; k++) picks.push({ "Pipeline Reference": "P-" + k * 25, UID: "U-" + k * 25, Name: "N-" + ((k * 25) % 7) });
  picks.push({ UID: "U-3" });                                  // another column set
  const t0 = Date.now();
  const hits = findRowIndexes(values, 0, picks);
  const ms = Date.now() - t0;
  const expected = [...Array.from({ length: 2000 }, (_, k) => k * 25 + 1), 4, 50001].sort((a, b) => a - b);
  assert.deepEqual(hits, expected);
  assert.ok(ms < 3000, `took ${ms} ms`);                       // the old picks x rows x columns loop needs far longer
});

test("findSettingRow, readSheetSetting: the trimmed B value of the Sayfa row, or null", () => {
  const rows = [["Sunucu", "https://x.example"], [" sayfa ", "  Veri 2  "]];
  assert.equal(findSettingRow(rows, "Sunucu"), 0);
  assert.equal(findSettingRow(rows, "SAYFA"), 1);
  assert.equal(findSettingRow(rows, "Yok"), -1);
  assert.equal(readSheetSetting(rows), "Veri 2");
  assert.equal(readSheetSetting([["Sayfa", ""]]), null);
  assert.equal(readSheetSetting([["Sunucu", "x"]]), null);
  assert.equal(readSheetSetting(null), null);
});

test("hasKeyColumn tells a header without key columns apart", () => {
  assert.equal(hasKeyColumn(["foo", "pipeline-reference"], KEYS), true);
  assert.equal(hasKeyColumn(["foo", "bar"], KEYS), false);
  assert.equal(hasKeyColumn([], KEYS), false);
});

test("objectMatchesRow: every cell value must appear among the object's values, under any attribute name", () => {
  const row = [{ attr: "Pipeline Reference", value: "P-1" }, { attr: "UID", value: "u1" }];
  assert.equal(objectMatchesRow({ "PIPELINE-REFERENCE": "p 1", Uid: "U1", Other: "x" }, row, canon), true);   // all agree
  assert.equal(objectMatchesRow({ "Pipeline Reference": "P-1", UID: "U2" }, row, canon), false);               // one disagrees
  assert.equal(objectMatchesRow({ "Pipeline Reference": "P-1" }, row, canon), false);                          // a cell value nowhere on the object
  assert.equal(objectMatchesRow({ "Component Attribute 5": "L-U13479" }, [{ attr: "ISOKEY-Unique", value: "L-U13479" }], canon), true); // same id, other name
  assert.equal(objectMatchesRow({ Name: "zz" }, row, canon), false);                                           // nothing agrees
});

test("matchObjectsToRows: a spool id selects the weld and the pipes carrying it under other names", () => {
  const objects = [
    ["w", { "ISOKEY-Unique": "L-U1", "Unique Spool": "L-U1" }],
    ["p", { "Unique Spool": "U1", "Component Attribute 5": "L-U1" }],
    ["q", { "Unique Spool": "U2", "Component Attribute 5": "L-U2" }],
  ];
  assert.deepEqual(matchObjectsToRows(objects, new Map([[0, [{ attr: "ISOKEY-Unique", value: "L-U1" }]]])).sort(), ["p", "w"]);
});

test("matchObjectsToRows: per-row matching, union over rows, any-match fallback for a row nothing matches", () => {
  const objects = [
    ["a", { "Pipeline Reference": "P-1", UID: "U1" }],
    ["b", { "Pipeline Reference": "P-1", UID: "U2" }],     // other spool of the same line: row 0 must not take it
    ["c", { "Pipeline Reference": "P-9", UID: "U9" }],
    ["d", { Name: "N-5" }],
  ];
  const rows = new Map([
    [0, [{ attr: "Pipeline Reference", value: "P-1" }, { attr: "UID", value: "U1" }]],
    [1, [{ attr: "UID", value: "U9" }]],
    [2, [{ attr: "Pipeline Reference", value: "P-9" }, { attr: "UID", value: "U7" }]],   // nothing agrees on both: fallback
  ]);
  assert.deepEqual(matchObjectsToRows(objects, rows).sort(), ["a", "c"]);
  assert.deepEqual(matchObjectsToRows(objects, new Map([[0, rows.get(2)]])).sort(), ["c"]);
  assert.deepEqual(matchObjectsToRows(objects, new Map([[0, [{ attr: "Name", value: "zz" }]]])), []);
});

test("manifest.xml carries ADDIN_ID and opens its task pane with the document", () => {
  const xml = fs.readFileSync(new URL("../viewer/addin/manifest.xml", import.meta.url), "utf8");
  assert.equal(/<Id>([^<]+)<\/Id>/.exec(xml)[1].trim(), ADDIN_ID);
  assert.match(xml, /<TaskpaneId>Office\.AutoShowTaskpaneWithDocument<\/TaskpaneId>/);
});

test("findRowsByValues: key columns only, canon equality, 3-character floor", () => {
  const values = [["ISOKEY-Unique", "Note"], ["L-U1", "x"], ["L-U2", "L-U1"]];
  assert.deepEqual(findRowsByValues(values, 0, ["ISOKEY-Unique"], ["L-U1"]), [1]);   // the Note column is not a key
  assert.deepEqual(findRowsByValues(values, 0, ["ISOKEY-Unique"], ["1", "DN"]), []);
  assert.deepEqual(findRowsByValues(values, 0, ["ISOKEY-Unique"], ["l u2"]), [2]);
});

test("findRowsByValues: a picked value equal to a key header text does not select the header row", () => {
  const values = [["Pipeline Reference", "Name"], ["P-1", "Pipeline Reference"], ["P-2", "b"]];
  assert.deepEqual(findRowsByValues(values, 0, KEYS, ["Pipeline Reference"]), [1]);   // row 1 carries it as a Name value
  assert.deepEqual(findRowsByValues(values, 0, KEYS, ["pipeline-reference", "NAME"]), [1]);
});

test("parseNumber: decimal and thousands separators, units, rejects", () => {
  for (const [s, n] of [["12,5", 12.5], ["12.5", 12.5], ["12.5 kg", 12.5], ["1.250,5", 1250.5], ["1,250.5", 1250.5],
                        ["1,250", 1.25], ["-12,5", -12.5], [7, 7]]) assert.equal(parseNumber(s), n, String(s));
  for (const s of ["", "-", "N/A", "kg", "1e3", null, undefined, true, NaN]) assert.equal(parseNumber(s), null, String(s));
});

test("parseNumber: thousands groups of exactly 3 digits, units without digits (R11)", () => {
  for (const [s, n] of [["1.250.000", 1250000], ["1,234,567.8", 1234567.8], ["1.234.567,8", 1234567.8], ["12.5 kg", 12.5],
                        ["1200 mm", 1200], ["12,5kg", 12.5]]) assert.equal(parseNumber(s), n, s);
  for (const s of ["15.11.2026", "1.5.2", "1.2,5", "1,250.000,5", "6-P-1001", "10\"-P-1001-A1", "2026-11-15", "3x2", "3 X 2",
                   "1/2", "12 - 3"]) assert.equal(parseNumber(s), null, s);
});

test("decimalsOf counts digits after the decimal separator", () => {
  assert.equal(decimalsOf("12,50"), 2);
  assert.equal(decimalsOf(3), 0);
  assert.equal(decimalsOf("1.250,5"), 1);
});

const obj = (id, attrs) => [id, new Map(Object.entries(attrs).map(([k, v]) => [canon(k), v]))];

test("matchRowsExact: exact, weld by value, mistyped value, one object in two rows", () => {
  const objects = [obj("p1", { "Component Attribute 5": "ISO-1", Name: "P1" }), obj("w1", { "ISOKEY-Unique": "ISO-1", Name: "W1" }),
                   obj("p2", { Name: "P2", Spool: "ISO-2" })];
  const rows = new Map([
    [5, [{ attr: "Name", value: "P1" }]],
    [6, [{ attr: "ISOKEY-Unique", value: "iso-1" }]],
    [7, [{ attr: "Name", value: "P2" }, { attr: "Name", value: "TYPO" }]],
    [8, [{ attr: "Name", value: "P1" }, { attr: "Name", value: "ISO-1" }]],
  ]);
  const m = matchRowsExact(objects, rows);
  assert.deepEqual(m.get(5), ["p1"]);
  assert.deepEqual(m.get(6).sort(), ["p1", "w1"]);
  assert.equal(m.has(7), false);
  assert.deepEqual(m.get(8), ["p1"]);
});

test("defaultMode: sum only when all non-empty values parse", () => {
  assert.equal(defaultMode(["1", "2,5", ""]), "sum");
  assert.equal(defaultMode(["1", "N/A"]), "list");
  assert.equal(defaultMode(["", null]), "list");
});

test("defaultMode: dates and line tags are listed, not summed", () => {
  assert.equal(defaultMode(["15.11.2026", "16.11.2026"]), "list");
  assert.equal(defaultMode(["2026-11-15"]), "list");
  assert.equal(defaultMode(["6-P-1001", "10\"-P-1001-A1"]), "list");
  assert.equal(defaultMode(["12.5 kg", "1.250.000"]), "sum");
});

test("aggregateRows: sums, skipped, lists, missing attribute", () => {
  const attrs = {};
  const ids = [];
  for (let i = 0; i < 14; i++) { ids.push("a" + i); attrs["a" + i] = { WEIGHT: "10.5", Malzeme: "A106" }; }
  attrs.bad = { WEIGHT: "N/A" };
  attrs.m1 = { Malzeme: "a106" }; attrs.m2 = { Malzeme: "A105" };
  const out = aggregateRows(new Map([[2, ids], [3, ["m1", "m2", "a0"]], [4, ["bad"]]]), (id) => attrs[id],
    [{ name: "weight", mode: "sum" }, { name: "MALZEME", mode: "list" }]);
  assert.equal(out.skipped, 1);
  assert.deepEqual(out.rows[0], { row: 2, values: [147, "A106"] });
  assert.deepEqual(out.rows[1], { row: 3, values: [10.5, "a106; A105"] });
  assert.deepEqual(out.rows[2], { row: 4, values: [null, null] });
});

test("colorOfObjects: most rows wins, tie goes to the smaller row", () => {
  const ids = new Map([[1, ["a", "b"]], [2, ["a"]], [3, ["a"]], [9, ["c"]], [4, ["c"]]]);
  const colors = new Map([[1, "blue"], [2, "red"], [3, "red"], [9, "green"], [4, "yellow"]]);
  const m = colorOfObjects(ids, colors);
  assert.equal(m.get("a"), "red");
  assert.equal(m.get("b"), "blue");
  assert.equal(m.get("c"), "yellow");
});

test("batches splits a list", () => {
  assert.deepEqual(batches([1, 2, 3, 4, 5], 2), [[1, 2], [3, 4], [5]]);
  assert.equal(batches(new Array(1001).fill(0)).length, 3);
  assert.deepEqual(batches([]), []);
});

test("mergeFindAnswers: rows are mapped back, files merged, null and building propagate", () => {
  const batchRows = [[{ row: 10, keys: {} }, { row: 11, keys: {} }], [{ row: 12, keys: {} }]];
  const a1 = { files: [{ id: "f", matches: [{ row: 1, attr: "N", value: "x" }] }], unmatched: [{ row: 0, attr: "N", value: "u" }], building: false };
  const a2 = { files: [{ id: "f", matches: [{ row: 0, attr: "N", value: "y" }] }, { id: "g", matches: [] }], unmatched: [], building: true };
  const m = mergeFindAnswers(batchRows, [a1, a2]);
  assert.equal(m.building, true);
  assert.deepEqual(m.files, [{ id: "f", matches: [{ row: 11, attr: "N", value: "x" }, { row: 12, attr: "N", value: "y" }] }, { id: "g", matches: [] }]);
  assert.deepEqual(m.unmatched, [{ row: 10, attr: "N", value: "u" }]);
  assert.equal(mergeFindAnswers(batchRows, [a1, null]), null);
});

test("unmatchedRows groups missing cells by row, ascending", () => {
  const merged = { files: [], building: false, unmatched: [{ row: 9, attr: "A", value: "1" }, { row: 3, attr: "A", value: "2" }, { row: 9, attr: "B", value: "3" }] };
  assert.deepEqual(unmatchedRows(merged), [{ row: 3, missing: [{ attr: "A", value: "2" }] },
    { row: 9, missing: [{ attr: "A", value: "1" }, { attr: "B", value: "3" }] }]);
});

test("needsLoadConfirm: more than maxFiles files or more than maxBytes bytes asks first", () => {
  const limits = { maxFiles: 20, maxBytes: 50 * 1024 * 1024 };
  assert.equal(needsLoadConfirm(20, 1000, limits), false);              // 20 small files: no question
  assert.equal(needsLoadConfirm(21, 1000, limits), true);               // the 150-files case of the bug report
  assert.equal(needsLoadConfirm(150, 0, limits), true);                 // sizes unknown (0) still count by number
  assert.equal(needsLoadConfirm(1, 50 * 1024 * 1024, limits), false);
  assert.equal(needsLoadConfirm(1, 50 * 1024 * 1024 + 1, limits), true);
  assert.equal(needsLoadConfirm(0, 0, limits), false);
  assert.equal(needsLoadConfirm(500, 0, { maxBytes: 10 }), false);      // no file limit given: bytes only
  assert.equal(needsLoadConfirm(1, 11, { maxBytes: 10 }), true);
});
