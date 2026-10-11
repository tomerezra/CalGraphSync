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
  if (!ROLES.includes(user.role)) fail('התפקיד אינו תקין');
  const unitExists = tables.units.some((unit) => unit.id === user.unitId);
  if (user.role === EDITOR && !unitExists) fail('עורך יחידה חייב להיות משויך ליחידה קיימת');
  if (user.unitId && !unitExists) fail('היחידה אינה קיימת');
  if (!tables.users.some((u) => u.active && u.role === ADMIN)) {
    fail('חייב להישאר לפחות מנהל מערכת פעיל אחד');
  }
}

const text = (value) => String(value ?? '').trim();

export async function createUser(store, input) {
  assertValidPassword(input.password);
  const passwordHash = await hashPassword(input.password);
  return store.mutate((tables) => {
    const user = {
      id: `USR-${randomUUID().slice(0, 8)}`,
      username: text(input.username),
      fullName: text(input.fullName),
      passwordHash,
      role: text(input.role),
      unitId: text(input.unitId),
      active: true,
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
    for (const key of ['fullName', 'role', 'unitId']) {
      if (input[key] !== undefined) user[key] = text(input[key]);
    }
    if (input.active !== undefined) user.active = input.active === true;
    if (passwordHash) user.passwordHash = passwordHash;
    validate(user, tables);
    return user;
  });
}
