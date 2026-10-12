import { createHmac, timingSafeEqual } from 'node:crypto';

const COOKIE = 'session';
const LIFETIME_MS = 12 * 60 * 60 * 1000;

/**
 * Stateless sessions: the cookie holds the user id and an expiry, signed with
 * the server secret. The signature also covers the password hash, so resetting
 * a password ends that user's existing sessions.
 */
export function createSessions(secret, { embedded = false } = {}) {
  const sign = (userId, expires, passwordHash) =>
    createHmac('sha256', secret).update(`${userId}.${expires}.${passwordHash}`).digest('base64url');

  const cookie = (req, value, maxAgeSeconds) =>
    [
      `${COOKIE}=${value}`,
      'Path=/',
      'HttpOnly',
      // Shown inside a page of another site (SharePoint), the browser sends the cookie only if it
      // is marked None + Secure; Partitioned ties it to that one embedding site. This needs HTTPS.
      embedded && req.secure ? 'SameSite=None' : 'SameSite=Strict',
      embedded && req.secure ? 'Partitioned' : null,
      `Max-Age=${maxAgeSeconds}`,
      req.secure ? 'Secure' : null,
    ]
      .filter(Boolean)
      .join('; ');

  return {
    start(req, res, user) {
      const expires = Date.now() + LIFETIME_MS;
      const token = `${user.id}.${expires}.${sign(user.id, expires, user.passwordHash)}`;
      res.setHeader('Set-Cookie', cookie(req, token, LIFETIME_MS / 1000));
    },

    end(req, res) {
      res.setHeader('Set-Cookie', cookie(req, '', 0));
    },

    /** The active user this request's cookie belongs to, or null. */
    user(req, users) {
      const match = (req.headers.cookie ?? '').match(new RegExp(`(?:^|;\\s*)${COOKIE}=([^;]+)`));
      if (!match) return null;
      const [userId, expires, signature] = match[1].split('.');
      if (!signature || !(Number(expires) > Date.now())) return null;
      const user = users.find((candidate) => candidate.id === userId);
      if (!user?.active) return null;
      const expected = Buffer.from(sign(userId, expires, user.passwordHash));
      const given = Buffer.from(signature);
      return given.length === expected.length && timingSafeEqual(given, expected) ? user : null;
    },
  };
}
