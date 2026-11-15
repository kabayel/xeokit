import { test } from "node:test";
import assert from "node:assert/strict";
import { isNewerVersion, offerUpdate } from "../viewer/lib/addin-version.mjs";

test("isNewerVersion compares dotted numbers part by part", () => {
  assert.equal(isNewerVersion("1.1.0", "1.0.0"), true);
  assert.equal(isNewerVersion("1.10.0", "1.9.0"), true);     // numbers, not text
  assert.equal(isNewerVersion("2.0", "1.9.9"), true);
  assert.equal(isNewerVersion("1.1.0", "1.1.0"), false);
  assert.equal(isNewerVersion("1.1", "1.1.0.0"), false);
  assert.equal(isNewerVersion("1.0.0", "1.1.0"), false);
});

test("isNewerVersion is false when either side is not a version", () => {
  assert.equal(isNewerVersion("<html>", "1.0.0"), false);
  assert.equal(isNewerVersion("1.2.0", ""), false);
  assert.equal(isNewerVersion(undefined, "1.0.0"), false);
});

test("offerUpdate offers a button only when the add-in can update itself", () => {
  assert.equal(offerUpdate("1.2.1", "1.1.0", "1.2.0"), "link");     // too old to update itself: download by hand
  assert.equal(offerUpdate("1.2.1", "1.2.0", "1.2.0"), "button");
  assert.equal(offerUpdate("1.2.0", "1.2.0", "1.2.0"), "none");
  assert.equal(offerUpdate("", "1.2.0", "1.2.0"), "none");
});
