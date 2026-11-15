// Starts server.mjs as a child process for the HTTP tests: its own temp folder (models, settings, index, .env, users), port 0,
// and an environment without any database / mail setting, so the developer's own .env and models are never touched.
import { spawn } from "node:child_process";
import { randomBytes } from "node:crypto";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const serverFile = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "..", "server.mjs");
const SCRUB = /^(PG|SMTP_)|^(DATABASE_URL|PYIVIEWCAD_WEB_PASSWORD|USERS_DIR)$/;

export async function startServer({ args = [], env = {} } = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "xkt-test-"));
  fs.mkdirSync(path.join(dir, "models", "sub"), { recursive: true });
  fs.writeFileSync(path.join(dir, "models", "x.xkt"), randomBytes(2048));
  fs.writeFileSync(path.join(dir, "models", "sub", "y.xkt"), randomBytes(2048));
  const childEnv = Object.fromEntries(Object.entries(process.env).filter(([k]) => !SCRUB.test(k)));
  const child = spawn(process.execPath, [serverFile,
    "--models", path.join(dir, "models"), "--settings", path.join(dir, "viewer-settings.json"),
    "--index", path.join(dir, "attribute-index.json"), "--env", path.join(dir, ".env"), "--users", path.join(dir, "users"),
    "--port", "0", "--host", "127.0.0.1", ...args], { env: { ...childEnv, ...env }, stdio: ["ignore", "pipe", "pipe"], windowsHide: true });
  let out = "";
  child.stdout.on("data", (d) => { out += d; });
  child.stderr.on("data", (d) => { out += d; });
  const exited = new Promise((resolve) => child.once("exit", resolve));
  const cleanup = async () => {
    for (let i = 0; i < 20; i++) {                 // Windows may hold a handle for a moment
      try { fs.rmSync(dir, { recursive: true, force: true }); return; } catch { await new Promise((r) => setTimeout(r, 100)); }
    }
  };
  const stop = async () => {
    if (child.exitCode === null && child.signalCode === null) { child.kill(); await exited; }
    await cleanup();
  };
  try {
    const url = await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error("server did not start in time:\n" + out)), 15000);
      const look = () => { const m = /(http:\/\/[^\s]+)/.exec(out); if (m) { clearTimeout(timer); resolve(m[1]); } };
      child.stdout.on("data", look);
      child.once("exit", (code) => { clearTimeout(timer); reject(new Error(`server exited (${code}):\n${out}`)); });
    });
    return { url, dir, stop, output: () => out };
  } catch (e) { await stop(); throw e; }
}

export const basic = (user, password) => ({ Authorization: "Basic " + Buffer.from(`${user}:${password}`).toString("base64") });
