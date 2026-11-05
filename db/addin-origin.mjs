// The address of this server as the caller reached it, for the Excel add-in files: pure functions of the request headers
// (and of whether the socket itself is TLS), so the tests call them without a server.
// The host is x-forwarded-host (first value, from a reverse proxy) or Host; anything but a plain host[:port] becomes
// "localhost", because the result is written into XML and into a workbook on routes without a session.

const hostOf = (headers) => {
  const host = String(headers?.["x-forwarded-host"] || headers?.host || "localhost").split(",")[0].trim();
  return /^[A-Za-z0-9.-]+(:\d{1,5})?$/.test(host) ? host : "localhost";
};
const isLocal = (host) => /^(localhost|127\.0\.0\.1)(:\d+)?$/i.test(host);

/** manifest.xml: https for every host but this machine (localhost / 127.0.0.1), whatever the request used; Office loads
 *  add-ins only from https. */
export function addinOrigin(headers) {
  const host = hostOf(headers);
  return (isLocal(host) ? "http" : "https") + "://" + host;
}

/** Templates (Ayarlar!Sunucu, read by the XLL add-in, which also works over plain http): the scheme the caller really
 *  used, x-forwarded-proto (first value, http or https) from a proxy, else https only when the socket is TLS. */
export function requestOrigin(headers, encrypted) {
  const proto = String(headers?.["x-forwarded-proto"] || "").split(",")[0].trim().toLowerCase();
  const scheme = proto === "http" || proto === "https" ? proto : encrypted ? "https" : "http";
  return scheme + "://" + hostOf(headers);
}
