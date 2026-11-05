import test from "node:test";
import assert from "node:assert/strict";
import { addinOrigin, requestOrigin } from "../db/addin-origin.mjs";

test("requestOrigin keeps the scheme a proxy forwarded (first x-forwarded-proto value)", () => {
  assert.equal(requestOrigin({ host: "127.0.0.1:3002", "x-forwarded-host": "sunucu", "x-forwarded-proto": "http" }, false), "http://sunucu");
  assert.equal(requestOrigin({ "x-forwarded-host": "model.firma.com, inner", "x-forwarded-proto": "https, http" }, false), "https://model.firma.com");
  assert.equal(requestOrigin({ host: "sunucu", "x-forwarded-proto": "HTTPS" }, false), "https://sunucu");
});

test("requestOrigin without x-forwarded-proto follows the socket", () => {
  assert.equal(requestOrigin({ host: "sunucu:8443" }, true), "https://sunucu:8443");
  assert.equal(requestOrigin({ host: "sunucu:3002" }, false), "http://sunucu:3002");
  assert.equal(requestOrigin({ host: "sunucu", "x-forwarded-proto": "ftp" }, true), "https://sunucu");
});

test("requestOrigin: localhost stays as it is", () => {
  assert.equal(requestOrigin({ host: "localhost:3002" }, false), "http://localhost:3002");
});

test("a host that is not a plain host[:port] becomes localhost", () => {
  assert.equal(requestOrigin({ host: 'evil"><x' }, false), "http://localhost");
  assert.equal(requestOrigin({ "x-forwarded-host": "a b", "x-forwarded-proto": "https" }, false), "https://localhost");
  assert.equal(requestOrigin({}, false), "http://localhost");
  assert.equal(addinOrigin({ host: "x/y" }), "http://localhost");
});

test("addinOrigin (manifest) forces https for every host but this machine", () => {
  assert.equal(addinOrigin({ host: "sunucu:3002" }), "https://sunucu:3002");
  assert.equal(addinOrigin({ "x-forwarded-host": "model.firma.com", "x-forwarded-proto": "http" }), "https://model.firma.com");
  assert.equal(addinOrigin({ host: "localhost:3002" }), "http://localhost:3002");
  assert.equal(addinOrigin({ host: "127.0.0.1" }), "http://127.0.0.1");
});
