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
