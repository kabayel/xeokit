// Loads the .env file next to the server into process.env (variables already in the environment win).
// Node 20.12+ has process.loadEnvFile; older Node versions on hosting panels (18, 20.x) get the same lines parsed
// here: KEY=value, KEY="quoted value", blank lines and # comments.
import fs from "node:fs";

/** Loads `file` when it exists; returns true when it was read. */
export function loadEnv(file) {
  let text;
  try { text = fs.readFileSync(file, "utf8"); } catch { return false; }
  if (typeof process.loadEnvFile === "function") {
    try { process.loadEnvFile(file); return true; } catch { /* fall through to the parser below */ }
  }
  for (const line of text.split(/\r?\n/)) {
    const m = /^\s*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$/.exec(line);
    if (!m || line.trim().startsWith("#")) continue;
    let value = m[2];
    if (/^"(?:[^"\\]|\\.)*"$/.test(value)) value = JSON.parse(value);
    else if (/^'.*'$/.test(value)) value = value.slice(1, -1);
    else value = value.replace(/\s+#.*$/, "");
    if (process.env[m[1]] === undefined) process.env[m[1]] = value;
  }
  return true;
}
