// A throwaway PostgreSQL database for the server's database-mode tests.  The connection comes from XKT_TEST_PGHOST,
// XKT_TEST_PGPORT, XKT_TEST_PGUSER, XKT_TEST_PGPASSWORD (defaults 127.0.0.1, 5433, the docker-compose.yml POSTGRES_USER and POSTGRES_PASSWORD read from
// the repo .env: that one key only, the file is never loaded into the environment and never written).
import { randomBytes } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pg from "pg";

// POSTGRES_USER of docker-compose.yml: the superuser of the xkt-postgres container
const COMPOSE_USER = "httpdjcp1_xkt";
const repoEnv = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "..", ".env");

/** The value of POSTGRES_PASSWORD in the repo .env, or "". */
function repoPassword() {
  try {
    const m = /^\s*POSTGRES_PASSWORD\s*=\s*(.*?)\s*$/m.exec(fs.readFileSync(repoEnv, "utf8"));
    if (!m) return "";
    const v = m[1];
    return /^(["']).*\1$/.test(v) ? v.slice(1, -1) : v;
  } catch { return ""; }
}

/** { env, drop() } for a new empty database `xkt_test_<8 hex>`, or null when the server cannot be reached within 3 s. */
export async function createTestDatabase() {
  const conn = {
    host: process.env.XKT_TEST_PGHOST || "127.0.0.1",
    port: Number(process.env.XKT_TEST_PGPORT) || 5433,
    user: process.env.XKT_TEST_PGUSER || COMPOSE_USER,
    password: process.env.XKT_TEST_PGPASSWORD ?? repoPassword(),
  };
  const name = "xkt_test_" + randomBytes(4).toString("hex");
  const admin = new pg.Client({ ...conn, database: "postgres", connectionTimeoutMillis: 3000 });
  admin.on("error", () => {});
  try {
    await admin.connect();
    await admin.query(`create database ${name}`);
  } catch {
    await admin.end().catch(() => {});
    return null;
  }
  await admin.end().catch(() => {});
  return {
    env: { PGHOST: conn.host, PGPORT: String(conn.port), PGUSER: conn.user, PGPASSWORD: conn.password, PGDATABASE: name },
    async drop() {
      const c = new pg.Client({ ...conn, database: "postgres", connectionTimeoutMillis: 3000 });
      c.on("error", () => {});
      try {
        await c.connect();
        await c.query(`drop database if exists ${name} with (force)`);   // ends any connection still open to it
      } finally { await c.end().catch(() => {}); }
    },
  };
}
