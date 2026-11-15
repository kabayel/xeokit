// Version check for the Excel add-in: the add-in tells the page its version (?v=1.1.0) and the server publishes the version of
// the package it offers (addin/version.txt).  True only when both are dotted numbers and `latest` is the higher one.
export function isNewerVersion(latest, current) {
  const parse = (v) => (/^\d+(\.\d+){0,3}$/.test(String(v).trim()) ? String(v).trim().split(".").map(Number) : null);
  const a = parse(latest), b = parse(current);
  if (!a || !b) return false;
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    const d = (a[i] || 0) - (b[i] || 0);
    if (d) return d > 0;
  }
  return false;
}

// What the update bar offers: "none" (nothing newer), "link" (download by hand: this add-in cannot update itself) or
// "button" (the add-in is at least `min`, the first version that can download and install its own update).
export function offerUpdate(latest, current, min) {
  if (!isNewerVersion(latest, current)) return "none";
  return isNewerVersion(min, current) ? "link" : "button";
}
