import test from "node:test";
import assert from "node:assert/strict";
import { buildRows, filterRows, sortRows, visibleWindow } from "../viewer/lib/attr-table.mjs";
import { canon, parseNumber } from "../viewer/addin/addin-logic.mjs";

const FIELDS = [{ key: "Unique Spool", label: "Spool" }, { key: "Length", label: "Boy" }];
const mk = (spool, len) => ({ id: spool + "|" + len, cells: [spool, len] });

test("buildRows: canon match, missing attrs empty, attribute-less objects skipped", () => {
  const objects = [
    { id: "a", attrs: { "Unique Spool": "S1", Length: "10" } },
    { id: "b", attrs: { "UNIQUE_SPOOL": "S2" } },
    { id: "c", attrs: {} },
    { id: "d", attrs: null },
    { id: "e", attrs: { Other: "x" } },
  ];
  const t = buildRows(objects, FIELDS, canon);
  assert.deepEqual(t.columns, ["Spool", "Boy"]);
  assert.deepEqual(t.rows.map((r) => [r.id, r.cells]), [["a", ["S1", "10"]], ["b", ["S2", ""]], ["e", ["", ""]]]);
});

test("buildRows: non-string values become strings, null becomes empty", () => {
  const t = buildRows([{ id: "a", attrs: { Length: 5, "Unique Spool": null } }], FIELDS, canon);
  assert.deepEqual(t.rows[0].cells, ["", "5"]);
});

test("filterRows: case-insensitive substring, AND across columns, empty ignored", () => {
  const rows = [mk("Spool-A", "10"), mk("spool-b", "20"), mk("Other", "10")];
  assert.equal(filterRows(rows, ["spool", ""]).length, 2);
  assert.equal(filterRows(rows, ["SPOOL", "10"]).length, 1);
  assert.equal(filterRows(rows, ["", ""]).length, 3);
  assert.equal(filterRows(rows, []).length, 3);
});

test("filterRows: Turkish i / İ and I / ı", () => {
  const t = buildRows([
    { id: "1", attrs: { "Unique Spool": "İzmir" } },
    { id: "2", attrs: { "Unique Spool": "IŞIK" } },
    { id: "3", attrs: { "Unique Spool": "Izgara" } },
  ], FIELDS, canon);
  assert.deepEqual(filterRows(t.rows, ["izmir"]).map((r) => r.id), ["1"]);
  assert.deepEqual(filterRows(t.rows, ["İZM"]).map((r) => r.id), ["1"]);
  assert.deepEqual(filterRows(t.rows, ["ışık"]).map((r) => r.id), ["2"]);
  assert.deepEqual(filterRows(t.rows, ["ızg"]).map((r) => r.id), ["3"]);
  // rows without the precomputed lowercase copy work too
  assert.deepEqual(filterRows([{ id: "x", cells: ["İzmir", ""] }], ["izm"]).map((r) => r.id), ["x"]);
});

test("sortRows: numeric when all non-empty values parse, text otherwise", () => {
  const rows = [mk("a", "10"), mk("b", "9"), mk("c", "100")];
  assert.deepEqual(sortRows(rows, 1, "asc", parseNumber).map((r) => r.cells[1]), ["9", "10", "100"]);
  assert.deepEqual(sortRows(rows, 1, "desc", parseNumber).map((r) => r.cells[1]), ["100", "10", "9"]);
  const mixed = [mk("a", "10"), mk("b", "9x"), mk("c", "100")];
  assert.deepEqual(sortRows(mixed, 1, "asc", parseNumber).map((r) => r.cells[1]), ["9x", "10", "100"]);
});

test("sortRows: text uses Turkish locale, numeric-aware", () => {
  const rows = [mk("Z", ""), mk("Ç", ""), mk("C", ""), mk("S10", ""), mk("S2", "")];
  assert.deepEqual(sortRows(rows, 0, "asc", parseNumber).map((r) => r.cells[0]), ["C", "Ç", "S2", "S10", "Z"]);
});

test("sortRows: empties last in both directions, stable, input untouched", () => {
  const rows = [mk("a", ""), mk("b", "5"), mk("c", ""), mk("d", "5"), mk("e", "1")];
  const snapshot = rows.slice();
  assert.deepEqual(sortRows(rows, 1, "asc", parseNumber).map((r) => r.cells[0]), ["e", "b", "d", "a", "c"]);
  assert.deepEqual(sortRows(rows, 1, "desc", parseNumber).map((r) => r.cells[0]), ["b", "d", "e", "a", "c"]);
  assert.deepEqual(rows, snapshot);
});

test("visibleWindow: top, middle, bottom, small and empty tables", () => {
  assert.deepEqual(visibleWindow(0, 200, 20, 1000, 10), { start: 0, end: 20 });
  assert.deepEqual(visibleWindow(2000, 200, 20, 1000, 10), { start: 90, end: 120 });
  assert.deepEqual(visibleWindow(19800, 200, 20, 1000, 10), { start: 980, end: 1000 });
  assert.deepEqual(visibleWindow(0, 200, 20, 5), { start: 0, end: 5 });
  assert.deepEqual(visibleWindow(0, 200, 20, 0), { start: 0, end: 0 });
  assert.deepEqual(visibleWindow(99999, 200, 20, 100), { start: 80, end: 100 });    // over-scrolled: the last page
  assert.deepEqual(visibleWindow(5000, 200, 20, 5), { start: 0, end: 5 });          // shrunk below one page: from the top
});
