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

export const MUST_CHANGE_PASSWORD = 'יש להחליף את הסיסמה הראשונית לפני שממשיכים';

/** A user still on the initial password may look, change the password or log out - nothing else. */
export function requirePasswordChosen(req, res, next) {
  const allowed = req.method === 'GET' || ['/auth/password', '/auth/logout', '/auth/login'].includes(req.path);
  next(!req.user?.mustChangePassword || allowed ? undefined : new HttpError(403, MUST_CHANGE_PASSWORD));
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

/** Whether the user may edit the events of a layer: administrators, and the users chosen for it. */
export function canEditLayer(user, layer) {
  return user.role === ADMIN || String(layer?.editors ?? '').split(',').includes(user.id);
}

/** An event of a layer is edited by the layer's editors; any other event by its unit's editors. */
export function assertCanEditEvent(user, tables, event) {
  if (!event.layerId) return assertCanEditUnit(user, tables.units, event.unitId);
  const layer = (tables.layers ?? []).find((candidate) => candidate.id === event.layerId);
  if (!canEditLayer(user, layer)) throw new HttpError(403, 'אין לך הרשאה לערוך מופעים של שכבה זו');
}
