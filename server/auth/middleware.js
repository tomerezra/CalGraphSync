import { HttpError } from '../httpError.js';
import { withDescendants } from '../units.js';
import { ADMIN } from '../users.js';

/** Attaches req.user when the request carries a valid session. Never rejects. */
export function authenticate(store, sessions) {
  return (req, res, next) => {
    req.user = sessions.user(req, store.table('users'));
    next();
  };
}

export function requireLogin(req, res, next) {
  next(req.user ? undefined : new HttpError(401, 'נדרשת התחברות'));
}

export function requireAdmin(req, res, next) {
  if (!req.user) return next(new HttpError(401, 'נדרשת התחברות'));
  next(req.user.role === ADMIN ? undefined : new HttpError(403, 'הפעולה מותרת למנהל מערכת בלבד'));
}

/** An editor may change events of their own unit and of every unit beneath it. */
export function assertCanEditUnit(user, units, unitId) {
  if (user.role === ADMIN) return;
  if (!withDescendants(units, [user.unitId]).has(unitId)) {
    throw new HttpError(403, 'אין לך הרשאה לערוך מופעים של מסגרת זו');
  }
}
