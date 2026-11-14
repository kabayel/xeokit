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
