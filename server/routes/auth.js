import { Router } from 'express';
import { requireLogin } from '../auth/middleware.js';
import { createLoginThrottle } from '../auth/loginThrottle.js';
import { verifyPassword } from '../auth/passwords.js';
import { HttpError } from '../httpError.js';
import { assertValidPassword, publicUser, updateUser } from '../users.js';

export function authRouter(store, sessions) {
  const router = Router();
  const throttle = createLoginThrottle();

  router.get('/me', (req, res) => {
    res.json({ user: req.user ? publicUser(req.user) : null });
  });

  router.post('/login', async (req, res) => {
    const username = String(req.body?.username ?? '').trim().toLowerCase();
    const lockedFor = throttle.lockedFor(username);
    if (lockedFor > 0) {
      const minutes = Math.ceil(lockedFor / 60_000);
      throw new HttpError(429, `יותר מדי ניסיונות כושלים. אפשר לנסות שוב בעוד ${minutes} דקות.`);
    }

    const user = store.table('users').find((u) => u.username.toLowerCase() === username);
    const ok = await verifyPassword(req.body?.password, user?.passwordHash);
    if (!ok || !user.active) {
      throttle.failed(username);
      throw new HttpError(401, 'שם המשתמש או הסיסמה שגויים');
    }

    throttle.succeeded(username);
    sessions.start(req, res, user);
    res.json({ user: publicUser(user) });
  });

  router.post('/logout', (req, res) => {
    sessions.end(req, res);
    res.status(204).end();
  });

  router.post('/password', requireLogin, async (req, res) => {
    if (!(await verifyPassword(req.body?.currentPassword, req.user.passwordHash))) {
      throw new HttpError(400, 'הסיסמה הנוכחית שגויה');
    }
    assertValidPassword(req.body?.newPassword);
    if (req.body.newPassword === req.body.currentPassword) throw new HttpError(400, 'הסיסמה החדשה חייבת להיות שונה מהנוכחית');
    const user = await updateUser(store, req.user.id, { password: req.body.newPassword, mustChangePassword: false });
    // The old cookie was signed with the old hash; issue one for the new hash.
    sessions.start(req, res, user);
    res.status(204).end();
  });

  return router;
}
