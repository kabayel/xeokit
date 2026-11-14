// Validators and byte ranges for a served file, as a pure function of the file's stat and the request headers (no fs,
// no response object), so the tests call it without a server.  Models are large: the browser revalidates with
// If-None-Match / If-Modified-Since (304) and resumes with Range (206).

import fs from "node:fs";
import path from "node:path";

// A script under <pageDir>/lib for a /lib/... route, or null: every module the viewer imports is served by this one
// rule, so a new file there cannot be forgotten (a missing hand-written route once hung the production viewer).
export function libFile(pageDir, route) {
  if (typeof route !== "string" || !route.startsWith("/lib/")) return null;
  const root = path.resolve(pageDir, "lib");
  const file = path.resolve(root, route.slice("/lib/".length));
  const rel = path.relative(root, file);
  if (!rel || rel.startsWith("..") || path.isAbsolute(rel)) return null;
  if (!/\.m?js$/i.test(file)) return null;
  try {
    return fs.statSync(file).isFile() ? file : null;
  } catch {
    return null;
  }
}

export const etagOf = (stat) => `"${stat.size}-${Math.floor(stat.mtimeMs)}"`;

const seconds = (ms) => Math.floor(ms / 1000);

// null: not a single satisfiable-or-not byte range we understand (ignore the header); "unsatisfiable"; else {start, end}.
function parseRange(value, size) {
  const m = /^bytes=(\d*)-(\d*)$/i.exec(String(value || "").trim());
  if (!m || (m[1] === "" && m[2] === "")) return null;
  let start, end;
  if (m[1] === "") {
    const n = Number(m[2]);
    if (n === 0) return "unsatisfiable";
    start = Math.max(0, size - n);
    end = size - 1;
  } else {
    start = Number(m[1]);
    end = m[2] === "" ? size - 1 : Math.min(Number(m[2]), size - 1);
    if (m[2] !== "" && Number(m[2]) < start) return null;
  }
  if (start >= size) return "unsatisfiable";
  return { start, end };
}

/** What to send for a file: { status: 200|206|304|416, headers, start, end (inclusive), body }. */
export function planFile(stat, headers = {}, method = "GET") {
  const etag = etagOf(stat);
  const out = {
    ETag: etag,
    "Last-Modified": new Date(stat.mtimeMs).toUTCString(),
    "Accept-Ranges": "bytes",
    "Cache-Control": "private, no-cache",
  };
  const whole = { start: 0, end: Math.max(0, stat.size - 1) };
  const noneMatch = headers["if-none-match"];
  const since = headers["if-modified-since"] ? Date.parse(headers["if-modified-since"]) : NaN;
  let notModified = false;
  if (noneMatch) {
    const tags = String(noneMatch).split(",").map((t) => t.trim().replace(/^W\//, ""));
    notModified = tags.includes("*") || tags.includes(etag);
  } else if (!Number.isNaN(since)) {
    notModified = seconds(stat.mtimeMs) <= seconds(since);
  }
  if (notModified) return { status: 304, headers: out, ...whole, body: false };

  let range = null;
  // If-Range is compared with the ETag only: an HTTP date there never matches, so the whole file is sent (safe).
  const ifRange = headers["if-range"];
  const ifRangeOk = !ifRange || String(ifRange).trim() === etag;
  if (headers.range && ifRangeOk) range = parseRange(headers.range, stat.size);
  if (range === "unsatisfiable") {
    return { status: 416, headers: { ...out, "Content-Range": `bytes */${stat.size}`, "Content-Length": "0" }, ...whole, body: false };
  }
  if (range) {
    const len = range.end - range.start + 1;
    return { status: 206, headers: { ...out, "Content-Range": `bytes ${range.start}-${range.end}/${stat.size}`, "Content-Length": String(len) },
             ...range, body: method !== "HEAD" };
  }
  return { status: 200, headers: { ...out, "Content-Length": String(stat.size) }, ...whole, body: method !== "HEAD" && stat.size > 0 };
}
