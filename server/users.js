import { randomUUID } from 'node:crypto';
import { hashPassword, MIN_PASSWORD_LENGTH } from './auth/passwords.js';
import { HttpError } from './httpError.js';
import { ROLES } from './store/schema.js';

export const [EDITOR, ADMIN] = ROLES;

const USERNAME = /^[a-zA-Z0-9._-]{3,32}$/;

/** A user as sent to the browser: everything except the password hash. */
export function publicUser({ passwordHash, ...user }) {
  return user;
}

export function assertValidPassword(password) {
  if (typeof password !== 'string' || password.length < MIN_PASSWORD_LENGTH) {
    throw new HttpError(400, `הסיסמה חייבת להכיל לפחות ${MIN_PASSWORD_LENGTH} תווים`);
  }
}

function validate(user, tables) {
  const fail = (message) => {
    throw new HttpError(400, message);
  };
  if (!USERNAME.test(user.username)) {
    fail('שם משתמש: 3–32 תווים, אותיות באנגלית, ספרות, נקודה, מקף או קו תחתון');
  }
  const taken = tables.users.some(
    (other) => other.id !== user.id && other.username.toLowerCase() === user.username.toLowerCase(),
  );
  if (taken) fail('שם המשתמש כבר קיים');
  if (!user.fullName) fail('חובה למלא שם מלא');
  // The history shows full names, so each one points at one person.
  const sameName = tables.users.some((other) => other.id !== user.id && nameKey(other.fullName) === nameKey(user.fullName));
  if (sameName) fail('יש כבר משתמש עם השם המלא הזה');
  if (!ROLES.includes(user.role)) fail('התפקיד אינו תקין');
  const unitExists = tables.units.some((unit) => unit.id === user.unitId);
  if (user.role === EDITOR && !unitExists) fail('עורך מסגרת חייב להיות משויך למסגרת קיימת');
  if (user.unitId && !unitExists) fail('המסגרת אינה קיימת');
  if (!tables.users.some((u) => u.active && u.role === ADMIN)) {
    fail('חייב להישאר לפחות מנהל מערכת פעיל אחד');
  }
}

const text = (value) => String(value ?? '').trim();
/** Full names are compared without regard to case or to repeated spaces. */
const nameKey = (name) => String(name ?? '').trim().replace(/\s+/g, ' ').toLowerCase();

/** Every new user starts with this password, and must replace it when first logging in. */
export const INITIAL_PASSWORD = '12345678';

/** A user given no password gets the initial one, to be replaced at the first login. */
export async function createUser(store, input) {
  const initial = input.password === undefined || input.password === '';
  const password = initial ? INITIAL_PASSWORD : input.password;
  assertValidPassword(password);
  const passwordHash = await hashPassword(password);
  return store.mutate((tables) => {
    const user = {
      id: `USR-${randomUUID().slice(0, 8)}`,
      username: text(input.username),
      fullName: text(input.fullName),
      passwordHash,
      role: text(input.role),
      unitId: text(input.unitId),
      active: true,
      mustChangePassword: initial,
    };
    tables.users.push(user);
    validate(user, tables);
    return user;
  });
}

/** Changes the given fields; a `password` field resets the password. */
export async function updateUser(store, id, input) {
  let passwordHash;
  if (input.password !== undefined && input.password !== '') {
    assertValidPassword(input.password);
    passwordHash = await hashPassword(input.password);
  }
  return store.mutate((tables) => {
    const user = tables.users.find((candidate) => candidate.id === id);
    if (!user) throw new HttpError(404, 'המשתמש לא נמצא');
    const previous = user.username;
    const previousName = user.fullName;
    if (input.username !== undefined) user.username = text(input.username);
    for (const key of ['fullName', 'role', 'unitId']) {
      if (input[key] !== undefined) user[key] = text(input[key]);
    }
    if (input.active !== undefined) user.active = input.active === true;
    if (passwordHash) user.passwordHash = passwordHash;
    if (input.mustChangePassword !== undefined) user.mustChangePassword = input.mustChangePassword === true;
    validate(user, tables);
    if (user.username !== previous || user.fullName !== previousName) {
      renameInHistory(tables, previous, user.username, user.fullName);
    }
    return user;
  });
}

/**
 * A new username (or full name) replaces the old one wherever it is kept as text - who created or
 * changed an event, the change log and requests - so the history stays with the user (the requests
 * dialog, for one, tells "sent" from "received" by username). Logins hold the user's id, and go on.
 */
function renameInHistory(tables, from, to, fullName) {
  const swap = (value) => (value === from ? to : value);
  tables.events = tables.events.map((event) =>
    event.createdBy === from || event.updatedBy === from
      ? { ...event, createdBy: swap(event.createdBy), updatedBy: swap(event.updatedBy) }
      : event,
  );
  tables.audit = tables.audit.map((entry) => (entry.user === from ? { ...entry, user: to, userName: fullName } : entry));
  tables.requests = (tables.requests ?? []).map((request) =>
    request.user === from || request.decidedBy === from
      ? {
          ...request,
          user: swap(request.user),
          userName: request.user === from ? fullName : request.userName,
          decidedBy: swap(request.decidedBy),
        }
      : request,
  );
}

/**
 * Deletes a user. The name stays in the history as it is. Nobody deletes themselves, and the last
 * active administrator stays; the user is taken off the editors of every layer.
 */
export function deleteUser(store, id, by) {
  return store.mutate((tables) => {
    const user = tables.users.find((candidate) => candidate.id === id);
    if (!user) throw new HttpError(404, 'המשתמש לא נמצא');
    if (user.id === by.id) throw new HttpError(400, 'אי אפשר למחוק את המשתמש שלך');
    tables.users = tables.users.filter((candidate) => candidate.id !== id);
    if (!tables.users.some((u) => u.active && u.role === ADMIN)) {
      throw new HttpError(400, 'חייב להישאר לפחות מנהל מערכת פעיל אחד');
    }
    tables.layers = (tables.layers ?? []).map((layer) => {
      const editors = String(layer.editors ?? '').split(',').filter(Boolean);
      return editors.includes(id) ? { ...layer, editors: editors.filter((editor) => editor !== id).join(',') } : layer;
    });
  });
}
