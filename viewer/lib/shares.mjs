// Pure helpers of the shared views ("Görünümü kaydet / paylaş", "Paylaşımlar"): spec
// docs/superpowers/specs/2026-11-16-shared-views-design.md.  No imports, no DOM: tested in test/shares.test.mjs and
// used by lib/shares-ui.mjs.

/** The shortest note a save (or a change of the sharing) is allowed with, trimmed; the server's rule (db/shared-views.mjs). */
export const NOTE_MIN = 20;

/** The length of the trimmed note in characters (code points, as the server counts them). */
export function noteLength(text) {
  return Array.from(String(text ?? "").trim()).length;
}

/** The unread badge: "" at 0 (hidden), the count up to 99, "99+" above. */
export function badgeText(n) {
  const v = Math.floor(Number(n));
  if (!Number.isFinite(v) || v <= 0) return "";
  return v > 99 ? "99+" : String(v);
}

/** The full link of a saved view: this page (origin + path, so it also works under a path behind a proxy) + ?share=. */
export function shareUrl({ origin, pathname }, token) {
  return origin + pathname + "?share=" + encodeURIComponent(token);
}

/** Rows per page of the "Paylaşımlar" list ("Daha fazla" asks for the next one). */
export const LIST_PAGE = 50;

/** The list request: GET api/views of the tab `scope` ("mine" | "shared"), the search `q` (trimmed, left out when
 *  empty), from `offset`, LIST_PAGE rows. */
export function listUrl(scope, q, offset) {
  const p = new URLSearchParams({ scope: scope === "mine" ? "mine" : "shared", offset: String(Math.max(0, Math.floor(Number(offset)) || 0)),
                                  limit: String(LIST_PAGE) });
  const text = String(q ?? "").trim();
  if (text) p.set("q", text);
  return "api/views?" + p;
}

/** The tab the list opens on: "shared" while something shared with me is unread, else the last one used (`stored`, from
 *  localStorage), else "shared". */
export function startTab(unread, stored) {
  if (Number(unread) > 0) return "shared";
  return stored === "mine" || stored === "shared" ? stored : "shared";
}
