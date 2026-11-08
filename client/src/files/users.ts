// Users, managed by an administrator.
import bcrypt from 'bcryptjs';
import { type Data, type StoredUser } from './database.ts';
import { ADMIN, ApiError, assertValidPassword, newId, validateUser } from './rules.ts';
import { type Context, publicUser, text } from './context.ts';
import { splitApproval } from './changes.ts';

/** Every new user starts with this password, and must replace it when first logging in. */
export const INITIAL_PASSWORD = '12345678';

/**
 * A new username replaces the old one wherever it is kept as text - who created or changed an
 * event, the change log and requests - so the history stays with the user (the requests dialog,
 * for one, tells "sent" from "received" by username). Logins hold the user's id, and go on.
 */
function renameInHistory(data: Data, from: string, to: string, fullName: string) {
  const swap = (value: string) => (value === from ? to : value);
  data.events = data.events.map((event) =>
    event.createdBy === from || event.updatedBy === from
      ? { ...event, createdBy: swap(event.createdBy), updatedBy: swap(event.updatedBy) }
      : event,
  );
  data.changes = data.changes.map((entry) => {
    let change = splitApproval(entry);
    if (change.user !== from && change.approvedFor !== from) return entry;
    if (change.user === from) change = { ...change, user: to, userName: fullName };
    if (change.approvedFor === from) change = { ...change, approvedFor: to, approvedForName: fullName };
    return change;
  });
  data.deleted = data.deleted.map((record) =>
    record.deletedBy === from || record.event.createdBy === from || record.event.updatedBy === from
      ? {
          ...record,
          deletedBy: swap(record.deletedBy),
          event: { ...record.event, createdBy: swap(record.event.createdBy), updatedBy: swap(record.event.updatedBy) },
        }
      : record,
  );
  data.requests = data.requests.map((request) =>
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

export async function listUsers(ctx: Context) {
  const data = await ctx.data(true);
  ctx.requireAdmin(data);
  return data.users.map(publicUser);
}

/** A user given no password gets the initial one, to be replaced at the first login. */
export async function createUser(ctx: Context, body: any) {
  const initial = body.password === undefined || body.password === '';
  const password = initial ? INITIAL_PASSWORD : body.password;
  assertValidPassword(password);
  const passwordHash = await bcrypt.hash(password, ctx.rounds);
  // Chosen once: a save whose check missed it is made again, on data that already holds it.
  const newUserId = newId('USR');
  const created = await ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const done = draft.users.find((user) => user.id === newUserId);
    if (done) return done;
    const user: StoredUser = {
      id: newUserId, username: text(body.username), fullName: text(body.fullName), passwordHash,
      role: text(body.role), unitId: text(body.unitId), active: true, mustChangePassword: initial,
    };
    draft.users.push(user);
    validateUser(user, draft);
    return user;
  });
  return publicUser(created);
}

export async function updateUser(ctx: Context, id: string, body: any) {
  let passwordHash: string | null = null;
  if (body.password !== undefined && body.password !== '') {
    assertValidPassword(body.password);
    passwordHash = await bcrypt.hash(body.password, ctx.rounds);
  }
  // Read before the change: a save cut short between files is made again in full, and must
  // still know the old name to finish renaming the history.
  const previous = (await ctx.data(true)).users.find((candidate) => candidate.id === id);
  const updated = await ctx.database.mutate((draft) => {
    const admin = ctx.requireAdmin(draft);
    const user = draft.users.find((candidate) => candidate.id === id);
    if (!user) throw new ApiError(404, 'המשתמש לא נמצא');
    if (body.username !== undefined) user.username = text(body.username);
    if (body.fullName !== undefined) user.fullName = text(body.fullName);
    if (body.role !== undefined) user.role = text(body.role);
    if (body.unitId !== undefined) user.unitId = text(body.unitId);
    if (body.active !== undefined) user.active = body.active === true;
    if (passwordHash) {
      user.passwordHash = passwordHash;
      // A password an administrator set for someone else is replaced by that user at their next login.
      if (user.id !== admin.id) user.mustChangePassword = true;
    }
    validateUser(user, draft);
    if (previous && (previous.username !== user.username || previous.fullName !== user.fullName)) {
      // The history is in every events file.
      ctx.database.requireIntact();
      renameInHistory(draft, previous.username, user.username, user.fullName);
    }
    return user;
  });
  return publicUser(updated);
}

/**
 * Deletes a user. The name stays in the history as it is. Nobody deletes themselves, and the last
 * active administrator stays; the user is taken off the editors of every layer.
 */
export async function deleteUser(ctx: Context, id: string) {
  if (!(await ctx.data(true)).users.some((user) => user.id === id)) throw new ApiError(404, 'המשתמש לא נמצא');
  return ctx.database.mutate((draft) => {
    const admin = ctx.requireAdmin(draft);
    // Already deleted - by this very change, in a save that was cut short.
    if (!draft.users.some((user) => user.id === id)) return undefined;
    if (id === admin.id) throw new ApiError(400, 'אי אפשר למחוק את המשתמש שלך');
    draft.users = draft.users.filter((user) => user.id !== id);
    if (!draft.users.some((user) => user.active && user.role === ADMIN)) {
      throw new ApiError(400, 'חייב להישאר לפחות מנהל מערכת פעיל אחד');
    }
    draft.layers = draft.layers.map((layer) => {
      const editors = layer.editors.split(',').filter(Boolean);
      return editors.includes(id) ? { ...layer, editors: editors.filter((editor) => editor !== id).join(',') } : layer;
    });
    return undefined;
  });
}
