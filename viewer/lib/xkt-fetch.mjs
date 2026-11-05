// Streaming download of one model file that survives a dropped connection: when the body stream fails the
// request is repeated with a Range header for the missing bytes (guarded by If-Range when the server sent an ETag).
// Pure module: no DOM access, `fetch` is injectable.

function totalFrom(response, start) {
  const range = /\/(\d+)\s*$/.exec(response.headers.get("content-range") || "");
  if (range) return Number(range[1]);
  const length = Number(response.headers.get("content-length"));
  return length > 0 ? start + length : 0;
}

// The first byte of a 206 answer (Content-Range "bytes a-b/n"), or NaN when the header is missing or malformed.
function rangeStart(response) {
  const m = /^bytes\s+(\d+)-/i.exec(response.headers.get("content-range") || "");
  return m ? Number(m[1]) : NaN;
}
const fatal = (message) => Object.assign(new Error(message), { fatal: true });

export async function fetchXkt(url, { onProgress = null, fetch = globalThis.fetch, retries = 3, onStatus = null } = {}) {
  let chunks = [];
  let received = 0;
  let total = 0;
  let etag = null;
  let response = await fetch(url);
  if (onStatus) onStatus(response.status);
  if (!response.ok) throw new Error("getXKT error: " + response.status);
  for (let attempt = 0; ; attempt++) {
    try {
      if (attempt > 0) {
        const headers = { Range: `bytes=${received}-` };
        if (etag) headers["If-Range"] = etag;
        response = await fetch(url, { headers });
        if (response.status === 416 && total > 0 && received === total) break;   // the drop came after the last byte: done
        if (response.status === 200) { chunks = []; received = 0; }      // the file changed or ranges are ignored: start over
        else if (response.status !== 206) {
          if (onStatus) onStatus(response.status);                      // e.g. a 401 mid-download reaches the login redirect
          throw fatal("getXKT error: " + response.status);
        } else if (rangeStart(response) !== received) throw fatal("getXKT error: range");   // not the bytes we asked for
      }
      etag = response.headers.get("etag") || etag;
      total = totalFrom(response, received);
      const reader = response.body.getReader();
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        chunks.push(value);
        received += value.length;
        if (onProgress) onProgress(received, total);
      }
      break;
    } catch (e) {
      if (e.fatal || attempt >= retries) throw e;
    }
  }
  const out = new Uint8Array(received);
  let offset = 0;
  for (const c of chunks) { out.set(c, offset); offset += c.length; }
  return out.buffer;
}
