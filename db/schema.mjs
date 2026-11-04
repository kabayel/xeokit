// The database schema: the SQL files in db/init, in name order.  They are written to run again safely
// (IF NOT EXISTS), so applySchema brings any database up to date: an empty one (the install wizard, a hosting
// panel's database) or one made earlier by the xkt-postgres container.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const initDir = path.join(path.dirname(fileURLToPath(import.meta.url)), "init");

/** Runs every db/init/*.sql through `pool` (a pg Pool or Client); returns the file names applied. */
export async function applySchema(pool) {
  const files = fs.readdirSync(initDir).filter((f) => f.endsWith(".sql")).sort();
  for (const f of files) await pool.query(fs.readFileSync(path.join(initDir, f), "utf8"));
  return files;
}
