// Failed-login throttle: a sliding window of failure timestamps per key, kept in memory (per process, lost on restart).
// A key is blocked once it has `limit` failures inside the last `windowMs`; keys with no failures left are dropped.

export function createThrottle({ limit = 5, windowMs = 15 * 60 * 1000, now = Date.now } = {}) {
  const failures = new Map(); // key -> ascending failure timestamps inside the window
  let swept = now();

  // Keys nobody asks about again (a passing address, a mistyped user name) would stay forever: drop them once per window.
  const sweep = () => {
    if (now() - swept < windowMs) return;
    swept = now();
    for (const key of [...failures.keys()]) recent(key);
  };

  const recent = (key) => {
    const times = failures.get(key);
    if (!times) return [];
    const from = now() - windowMs;
    const kept = times.filter((t) => t > from);
    if (kept.length) failures.set(key, kept); else failures.delete(key);
    return kept;
  };

  return {
    check(key) {
      const times = recent(key);
      if (times.length < limit) return { blocked: false, retryAfterSeconds: 0 };
      // The block lifts when the failure that brings the count below the limit leaves the window.
      const frees = times[times.length - limit] + windowMs;
      return { blocked: true, retryAfterSeconds: Math.max(1, Math.ceil((frees - now()) / 1000)) };
    },
    fail(key) {
      sweep();
      const times = recent(key);
      times.push(now());
      failures.set(key, times);
    },
    clear(key) { failures.delete(key); },
    /** Takes back the most recent recorded attempt (a reservation that turned out fine); no-op for an unknown key. */
    release(key) {
      const times = recent(key);
      times.pop();
      if (times.length) failures.set(key, times); else failures.delete(key);
    },
    size() { return failures.size; },
  };
}

/** The caller's address: the last x-forwarded-for entry, the one the nearest proxy (cPanel / LiteSpeed) appended, else
 *  the socket's. Earlier entries come from the client and can be forged; the proxy must append (or overwrite) its own. */
export function clientAddress(req) {
  const forwarded = String(req.headers?.["x-forwarded-for"] ?? "").split(",").pop().trim();
  return forwarded || req.socket?.remoteAddress || "";
}
