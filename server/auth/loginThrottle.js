const MAX_FAILURES = 5;
const LOCK_MS = 15 * 60 * 1000;
const MAX_TRACKED = 10_000;

/** Temporary lock per username after repeated failed logins. Kept in memory. */
export function createLoginThrottle() {
  const attempts = new Map();

  return {
    /** Milliseconds until the username may try again; 0 when not locked. */
    lockedFor(username) {
      return Math.max(0, (attempts.get(username)?.lockedUntil ?? 0) - Date.now());
    },

    failed(username) {
      if (attempts.size >= MAX_TRACKED) attempts.clear();
      const entry = attempts.get(username) ?? { failures: 0, lockedUntil: 0 };
      entry.failures += 1;
      if (entry.failures >= MAX_FAILURES) {
        entry.failures = 0;
        entry.lockedUntil = Date.now() + LOCK_MS;
      }
      attempts.set(username, entry);
    },

    succeeded(username) {
      attempts.delete(username);
    },
  };
}
