#!/usr/bin/env node
// XKT viewer users (the users table).  The database comes from PG* in .env next to server.mjs (or the environment).
// Administrators manage the other users on /admin in the browser; this tool is for the first administrator and for
// repairs from the console.
//
//   node db/user.mjs add <username> [--name "Shown name"] [--email a@b.c] [--admin]   (asks for the password, or XKT_PASSWORD)
//   node db/user.mjs edit <username> [--name "..."] [--email ...] [--admin yes|no]
//   node db/user.mjs passwd <username>                        sets a new password
//   node db/user.mjs enable|disable <username>                a disabled user cannot log in
//   node db/user.mjs remove <username>                        deletes the user and the views they shared
//   node db/user.mjs list
import path from "node:path";
import readline from "node:readline";
import { fileURLToPath } from "node:url";
import { hashPassword } from "./password.mjs";
import { loadEnv } from "./env.mjs";

loadEnv(path.join(path.dirname(fileURLToPath(import.meta.url)), "..", ".env"));
const { default: pg } = await import("pg");

const [cmd, username, ...rest] = process.argv.slice(2);
const option = (name) => { const i = rest.indexOf(name); return i >= 0 ? rest[i + 1] : undefined; };
const fail = (msg) => { console.error(msg); process.exit(2); };
const USAGE = "usage: node db/user.mjs add|edit|passwd|enable|disable|remove <username> | list";

function askPassword(prompt) {
  if (process.env.XKT_PASSWORD) return Promise.resolve(process.env.XKT_PASSWORD);
  return new Promise((resolve) => {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout, terminal: true });
    const write = rl._writeToOutput;
    rl.question(prompt, (answer) => { rl._writeToOutput = write; process.stdout.write("\n"); rl.close(); resolve(answer); });
    rl._writeToOutput = () => {};                 // the typed password is not echoed
  });
}

const pool = new pg.Pool({ connectionString: process.env.DATABASE_URL, max: 1 });
try {
  if (cmd === "list") {
    const { rows } = await pool.query("select username, display_name, email, is_admin, is_active, created_at, last_login_at from users order by lower(username)");
    if (!rows.length) console.log("no users");
    for (const r of rows) {
      const lastLogin = r.last_login_at ? `  last login ${r.last_login_at.toISOString().slice(0, 16).replace("T", " ")}` : "";
      console.log(`${r.is_active ? " " : "-"}${r.is_admin ? "A" : " "} ${r.username.padEnd(20)} ${r.display_name.padEnd(24)} ${r.email.padEnd(30)} ` +
                  `created ${r.created_at.toISOString().slice(0, 10)}${lastLogin}`);
    }
  } else if (!username) {
    fail(USAGE);
  } else if (cmd === "add") {
    if (!/^[A-Za-z0-9._-]{3,64}$/.test(username)) fail("username: 3-64 letters, digits, . _ -");
    const password = await askPassword(`password for ${username}: `);
    if (password.length < 6) fail("password: at least 6 characters");
    const { rows } = await pool.query(
      "insert into users (username, password_hash, display_name, email, is_admin) values ($1, $2, $3, $4, $5) returning id",
      [username, hashPassword(password), option("--name") || "", option("--email") || "", rest.includes("--admin")]);
    console.log(`user ${username} created (id ${rows[0].id})${rest.includes("--admin") ? ", administrator" : ""}`);
  } else if (cmd === "edit") {
    const sets = [], values = [username];
    const set = (column, value) => { values.push(value); sets.push(`${column} = $${values.length}`); };
    if (option("--name") !== undefined) set("display_name", option("--name"));
    if (option("--email") !== undefined) set("email", option("--email"));
    if (option("--admin") !== undefined) set("is_admin", option("--admin") === "yes");
    if (!sets.length) fail("edit: give --name, --email or --admin yes|no");
    const { rowCount } = await pool.query(`update users set ${sets.join(", ")} where lower(username) = lower($1)`, values);
    console.log(rowCount ? "user updated" : "no such user");
  } else if (cmd === "passwd") {
    const password = await askPassword(`new password for ${username}: `);
    if (password.length < 6) fail("password: at least 6 characters");
    const { rowCount } = await pool.query("update users set password_hash = $2 where lower(username) = lower($1)", [username, hashPassword(password)]);
    console.log(rowCount ? "password changed" : "no such user");
  } else if (cmd === "enable" || cmd === "disable") {
    const { rowCount } = await pool.query("update users set is_active = $2 where lower(username) = lower($1)", [username, cmd === "enable"]);
    console.log(rowCount ? `user ${cmd}d` : "no such user");
  } else if (cmd === "remove") {
    const { rowCount } = await pool.query("delete from users where lower(username) = lower($1)", [username]);
    console.log(rowCount ? "user removed" : "no such user");
  } else fail(USAGE);
} catch (e) {
  fail(e.code === "23505" ? "a user with that name exists already" : e.message);
} finally {
  await pool.end();
}
