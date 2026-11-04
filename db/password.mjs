// Password hashes of the users table: "scrypt$<salt hex>$<hash hex>" (Node.js crypto.scrypt, no npm package).
// Used by the viewer server (login) and by db/user.mjs (creating users / changing passwords).
import crypto from "node:crypto";

const KEY_BYTES = 64;

export function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString("hex");
  return `scrypt$${salt}$${crypto.scryptSync(String(password), salt, KEY_BYTES).toString("hex")}`;
}

/** True when `password` is the one hashed into `stored`; false for anything else (also a malformed hash). */
export function verifyPassword(password, stored) {
  const [kind, salt, hash] = String(stored || "").split("$");
  if (kind !== "scrypt" || !salt || !hash) return false;
  const want = Buffer.from(hash, "hex");
  if (!want.length) return false;
  const got = crypto.scryptSync(String(password), salt, want.length);
  return crypto.timingSafeEqual(want, got);
}

/** A hash to check a wrong user name against, so that an unknown name takes as long as a wrong password. */
export const DUMMY_HASH = hashPassword(crypto.randomBytes(8).toString("hex"));
