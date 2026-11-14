import { test } from "node:test";
import assert from "node:assert/strict";
import { isNewerVersion } from "../viewer/lib/addin-version.mjs";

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
