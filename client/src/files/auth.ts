// First run and logins: setting up the first administrator, logging in and out, and changing the
// password.
import bcrypt from 'bcryptjs';
import { type StoredUser } from './database.ts';
import { ADMIN, ApiError, assertValidPassword, newId, validateUser } from './rules.ts';
import { cleanDefaultFilter } from '../defaultFilter.ts';
import { type Context, ownUser, SESSION_KEY, text } from './context.ts';

const MAX_FAILURES = 5;
const LOCK_MS = 15 * 60 * 1000;

/** Failed logins by username, kept for the life of the page. */
export type LoginFailures = Map<string, { count: number; lockedUntil: number }>;

/** Creates the data file with its first administrator. Only possible while there are no users. */
export async function setUp(ctx: Context, body: any) {
  assertValidPassword(body.password);
  const passwordHash = await bcrypt.hash(body.password, ctx.rounds);
  // Chosen once: a save whose check missed it is made again, on data that already holds it.
  const newAdminId = newId('USR');
  const user = await ctx.database.mutate((draft) => {
    const done = draft.users.find((candidate) => candidate.id === newAdminId);
    if (done) return done;
    if (draft.users.length > 0) throw new ApiError(409, 'האתר כבר הוגדר. יש להתחבר עם מנהל המערכת הקיים.');
    const admin: StoredUser = {
      id: newAdminId, username: text(body.username), fullName: text(body.fullName), passwordHash,
      role: ADMIN, unitId: '', active: true,
    };
    draft.users.push(admin);
    validateUser(admin, draft);
    return admin;
  });
  ctx.remember(user);
  return { user: ownUser(user) };
}

export async function me(ctx: Context) {
  const user = ctx.currentUser(await ctx.database.read());
  return { user: user ? ownUser(user) : null };
}

export async function logIn(ctx: Context, failures: LoginFailures, body: any) {
  const username = text(body.username).toLowerCase();
  const attempts = failures.get(username);
  if (attempts && attempts.lockedUntil > Date.now()) {
    const minutes = Math.ceil((attempts.lockedUntil - Date.now()) / 60_000);
    throw new ApiError(429, `יותר מדי ניסיונות כושלים. אפשר לנסות שוב בעוד ${minutes} דקות.`);
  }
  const data = await ctx.data(true);
  const user = data.users.find((candidate) => candidate.username.toLowerCase() === username);
  const ok = !!user && user.active && (await bcrypt.compare(String(body.password ?? ''), user.passwordHash));
  if (!ok) {
    const entry = attempts ?? { count: 0, lockedUntil: 0 };
    entry.count += 1;
    if (entry.count >= MAX_FAILURES) {
      entry.count = 0;
      entry.lockedUntil = Date.now() + LOCK_MS;
    }
    failures.set(username, entry);
    throw new ApiError(401, 'שם המשתמש או הסיסמה שגויים');
  }
  failures.delete(username);
  ctx.remember(user);
  // Kept quietly: the login goes on whether or not the time could be saved.
  const recorded = recordLogin(ctx, user.id, new Date().toISOString());
  if (ctx.waitForSaves) await recorded;
  return { user: ownUser(user) };
}

/**
 * Keeps the time of a login with a password on the user, for the administrators' users list. A
 * failure (the folder out of reach, a page older than the files) is only noted on the diagnostics
 * screen. The time is chosen before the change, and never moves back: made again, or after a later
 * login saved first, it comes to the same.
 */
async function recordLogin(ctx: Context, userId: string, at: string) {
  try {
    await ctx.database.mutate((draft) => {
      const user = draft.users.find((candidate) => candidate.id === userId);
      if (user && !(user.lastLoginAt && user.lastLoginAt >= at)) user.lastLoginAt = at;
    });
  } catch (error) {
    ctx.database.storage.remark(`last login time not saved: ${error instanceof Error ? error.message : String(error)}`);
  }
}

export async function logOut(ctx: Context) {
  // Saved changes are no longer watched (nothing made again in this user's name, nor told to the
  // next one); changes still being saved finish first, as the one who made them.
  ctx.database.stopWatches();
  await ctx.database.settled();
  // Once more, for anything changed while waiting.
  ctx.database.stopWatches();
  ctx.session.removeItem(SESSION_KEY);
  return undefined;
}

export async function changePassword(ctx: Context, body: any) {
  const me = ctx.requireUser(await ctx.data(true));
  // A user who must choose a password (the initial one, or one an administrator set) has just
  // logged in with it, and is not asked for it again: the window does not know it.
  if (!me.mustChangePassword && !(await bcrypt.compare(String(body.currentPassword ?? ''), me.passwordHash))) {
    throw new ApiError(400, 'הסיסמה הנוכחית שגויה');
  }
  assertValidPassword(body.newPassword);
  if (await bcrypt.compare(String(body.newPassword), me.passwordHash)) {
    throw new ApiError(400, 'הסיסמה החדשה חייבת להיות שונה מהנוכחית');
  }
  const passwordHash = await bcrypt.hash(body.newPassword, ctx.rounds);
  const updated = await ctx.database.mutate((draft) => {
    const user = draft.users.find((candidate) => candidate.id === me.id);
    if (!user) throw new ApiError(404, 'המשתמש לא נמצא');
    user.passwordHash = passwordHash;
    user.mustChangePassword = false;
    return user;
  });
  ctx.remember(updated);
  return undefined;
}

/**
 * Saves (or, with nothing hidden, deletes) the signed-in user's default filter. Only for oneself;
 * saving again replaces it. Made again after a cut-short save, it comes to the same.
 */
export async function saveDefaultFilter(ctx: Context, body: any) {
  const saved = cleanDefaultFilter(body?.defaultFilter);
  if (saved === undefined) throw new ApiError(400, 'הסינון שנשלח אינו תקין');
  // The user is fixed when the change starts, by the login of the moment.
  const meId = ctx.requireUser(await ctx.data(true)).id;
  const updated = await ctx.database.mutate((draft) => {
    const user = ctx.actingUser(draft, meId);
    if (saved) user.defaultFilter = saved;
    else delete user.defaultFilter;
    return user;
  });
  return { user: ownUser(updated) };
}
