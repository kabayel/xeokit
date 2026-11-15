import test from "node:test";
import assert from "node:assert/strict";
import { NOTE_MIN, noteLength, badgeText, shareUrl, LIST_PAGE, listUrl, startTab } from "../viewer/lib/shares.mjs";

test("NOTE_MIN is 20 (the server's note rule)", () => {
  assert.equal(NOTE_MIN, 20);
});

test("noteLength: trimmed, counts characters (code points), tolerates non-strings", () => {
  assert.equal(noteLength("  abc  "), 3);
  assert.equal(noteLength(""), 0);
  assert.equal(noteLength("\n\t "), 0);
  assert.equal(noteLength("çğıİöşü"), 7);
  assert.equal(noteLength("a😀b"), 3);
  assert.equal(noteLength(null), 0);
  assert.equal(noteLength(undefined), 0);
});

test("badgeText: empty at 0, the count up to 99, 99+ above", () => {
  assert.equal(badgeText(0), "");
  assert.equal(badgeText(1), "1");
  assert.equal(badgeText(99), "99");
  assert.equal(badgeText(100), "99+");
  assert.equal(badgeText(5000), "99+");
  assert.equal(badgeText(-1), "");
  assert.equal(badgeText(NaN), "");
  assert.equal(badgeText(undefined), "");
});

test("shareUrl: origin + the page path + ?share=<token>", () => {
  assert.equal(shareUrl({ origin: "https://h", pathname: "/x/" }, "T"), "https://h/x/?share=T");
  assert.equal(shareUrl({ origin: "http://localhost:8080", pathname: "/" }, "abc_-9"), "http://localhost:8080/?share=abc_-9");
  assert.equal(shareUrl({ origin: "https://h", pathname: "/x/" }, "a b&c"), "https://h/x/?share=a%20b%26c");
});

test("listUrl: the tab, the trimmed search (left out when empty), the offset and the page size", () => {
  assert.equal(LIST_PAGE, 50);
  assert.equal(listUrl("shared", "", 0), "api/views?scope=shared&offset=0&limit=50");
  assert.equal(listUrl("mine", "  D18 hat ", 50), "api/views?scope=mine&offset=50&limit=50&q=D18+hat");
  assert.equal(listUrl("mine", "%_&İ", 0), "api/views?scope=mine&offset=0&limit=50&q=%25_%26%C4%B0");
  assert.equal(listUrl("other", null, -3), "api/views?scope=shared&offset=0&limit=50");
  assert.equal(listUrl("shared", undefined, "x"), "api/views?scope=shared&offset=0&limit=50");
});

test("startTab: shared while unread, else the stored tab, else shared", () => {
  assert.equal(startTab(3, "mine"), "shared");
  assert.equal(startTab(0, "mine"), "mine");
  assert.equal(startTab(0, "shared"), "shared");
  assert.equal(startTab(0, null), "shared");
  assert.equal(startTab(0, "junk"), "shared");
  assert.equal(startTab(undefined, "mine"), "mine");
});
