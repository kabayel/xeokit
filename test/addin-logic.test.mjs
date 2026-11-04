import test from "node:test";
import assert from "node:assert/strict";
import { rowsFromRange, findRowIndexes, readServerSetting, selectionWindow, makeSelectionGate, ADDIN_ID, canon } from "../viewer/addin/addin-logic.mjs";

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
