import bcrypt from 'bcryptjs';

export const MIN_PASSWORD_LENGTH = 8;

// Compared against when the username is unknown, so both failures take the same time.
const DUMMY_HASH = bcrypt.hashSync('no-such-user', 4);

export function hashPassword(password) {
  return bcrypt.hash(password, Number(process.env.BCRYPT_ROUNDS ?? 12));
}

export function verifyPassword(password, hash) {
  return bcrypt.compare(String(password ?? ''), hash || DUMMY_HASH).then((ok) => ok && !!hash);
}
