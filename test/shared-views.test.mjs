// The pure rules of shared views (db/shared-views.mjs): search folding, LIKE patterns, the note rule, thumbnails, the
// search text.  The SQL is tested against a real database in test/server.test.mjs ("shared views").
import { describe, test } from "node:test";
import assert from "node:assert/strict";
import { foldSearch, likePattern, noteOk, parseThumb, searchText, keepPaths } from "../db/shared-views.mjs";
import { JPEG, JPEG_URL } from "./helpers/tiny-jpeg.mjs";

describe("shared views: pure rules", () => {
  test("foldSearch: lower case, I / İ / ı / i all become i", () => {
    assert.equal(foldSearch("İD ıi I"), "id ii i");
    assert.equal(foldSearch("ŞÇĞÜÖ"), "şçğüö");
    assert.equal(foldSearch(null), "");
  });

  test("likePattern: folded, %, _ and \\ escaped, wrapped in %", () => {
    assert.equal(likePattern("a%b_c\\"), "%a\\%b\\_c\\\\%");
    assert.equal(likePattern("  İD  "), "%id%");
  });

  test("noteOk: at least 20 characters after trimming", () => {
    assert.equal(noteOk("  " + "x".repeat(19) + "  "), false);
    assert.equal(noteOk("x".repeat(20)), true);
    assert.equal(noteOk(undefined), false);
    assert.equal(noteOk(42), false);
  });

  test("parseThumb: a JPEG data URL up to 200 KB, else null", () => {
    const buf = parseThumb(JPEG_URL);
    assert.ok(Buffer.isBuffer(buf));
    assert.equal(buf.length, 633);
    assert.deepEqual([...buf.subarray(0, 3)], [0xff, 0xd8, 0xff]);
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0]).toString("base64");
    assert.equal(parseThumb("data:image/jpeg;base64," + png), null);
    assert.equal(parseThumb("https://example.com/a.jpg"), null);
    assert.equal(parseThumb(undefined), null);
    const big = Buffer.concat([Buffer.from(JPEG, "base64"), Buffer.alloc(200 * 1024)]);
    assert.equal(parseThumb("data:image/jpeg;base64," + big.toString("base64")), null);
  });

  test("searchText then keepPaths: the paths stay when the name changes", () => {
    const owner = { note: "Boru hatlarının kaynak durumu", ownerName: "Ali Kaya", username: "ali" };
    const made = searchText({ name: "G0-D18 Hat İD", ...owner }, ["DKS/G0-A11/Pipe.xkt", "Train-1/G1-B11.xkt"]);
    assert.ok(made.startsWith("g0-d18 hat id boru"));
    assert.ok(made.includes("\ndks/g0-a11/pipe.xkt"));
    const kept = keepPaths(made);
    assert.equal(kept, "dks/g0-a11/pipe.xkt\ntrain-1/g1-b11.xkt");
    const renamed = searchText({ name: "Yeni ad", ...owner }, [kept]);
    assert.ok(renamed.startsWith("yeni ad "));
    assert.equal(keepPaths(renamed), kept);
    assert.ok(!renamed.includes("g0-d18"));
    assert.equal(keepPaths(""), "");
    // a newline in the note never reaches the path part
    assert.equal(keepPaths(searchText({ name: "a", note: "x\ny", ownerName: "", username: "u" }, [])), "");
  });
});
