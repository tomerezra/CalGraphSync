// What every part of the site's API shares: the data, the login of this browser tab, and who is
// asking. One Context belongs to one Backend (see backend.ts), and is handed to the topic modules
// with each request.
import { ApiError, ADMIN } from './rules.ts';
import { type Data, Database, newSiteData, type StoredUser, type Watch } from './database.ts';

/** Where the login of this browser tab is remembered. */
export interface SessionStore {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

export const SESSION_KEY = 'calendar-session';
const SESSION_MS = 12 * 60 * 60 * 1000;
export const HASH_ROUNDS = 10;

export const text = (value: unknown) => String(value ?? '').trim();
/** A user as others see them (the users list): without the password, nor the user's own default filter. */
export const publicUser = ({ passwordHash, defaultFilter, ...user }: StoredUser) => user;
/**
 * The signed-in user as they see themselves: with their default filter, to apply at sign-in, but
 * not the time of their last login (for administrators only).
 */
export const ownUser = ({ passwordHash, lastLoginAt, ...user }: StoredUser) => user;

export const EVENT = 'מופע';
export const UNIT = 'מסגרת';
export const BLOCKED = 'חסימה';
/** A request for an editor's event whose twin is in a unit above (see ancestorDuplicate in rules.ts). */
export const DUPLICATE = 'כפילות';
export const ADD = 'הוספה';
export const UPDATE = 'עדכון';
export const DELETE = 'מחיקה';
export const RESTORE = 'שחזור';
const LOGIN_NEEDED = 'נדרשת התחברות';

/**
 * For a delete that looks for its record inside the change itself (no look before it): call the
 * returned function at the top of every run of the change, with whether the record is there. On the
 * change's first run, a record that is not there is refused with 404 and `message` - before any
 * permission check, as a look before the change did. On a run made again after a save cut short,
 * it is this very delete already done: false, and the change leaves things as they are.
 */
export function missingAtFirst(message: string) {
  let first = true;
  return <T>(found: T | null | undefined | false): found is T => {
    const wasFirst = first;
    first = false;
    if (!found && wasFirst) throw new ApiError(404, message);
    return !!found;
  };
}

export class Context {
  readonly database: Database;
  readonly session: SessionStore;
  readonly rounds: number;

  /** Event changes are saved in the background unless `waitForSaves` (used by tests of the saving itself). */
  readonly waitForSaves: boolean;

  constructor(database: Database, session: SessionStore, rounds: number, waitForSaves: boolean) {
    this.database = database;
    this.session = session;
    this.rounds = rounds;
    this.waitForSaves = waitForSaves;
  }

  /**
   * Saves an event change: shown at once and saved in the background, or awaited when so asked.
   * `about` goes with the failure notice, should the save fail (see SaveState). With `watch`, the
   * confirmed save is watched against being overwritten later (see Database.watchSave), either way.
   */
  saveEventChange<T>(label: string, change: (draft: Data) => T, about?: unknown, watch?: Watch): Promise<T> {
    return this.waitForSaves ? this.database.mutate(change, watch) : this.database.mutateInBackground(label, change, about, watch);
  }

  /**
   * Who makes a change saved in the background: found once, when the change is made, by the login
   * of the moment. The save itself may run again later - after logging out, or after the login
   * expired - and finds the same user by id (see actingUser).
   */
  async actor(): Promise<string> {
    return this.requireUser(await this.data()).id;
  }

  actingUser(data: Data, id: string): StoredUser {
    const user = data.users.find((candidate) => candidate.id === id);
    if (!user?.active) throw new ApiError(401, LOGIN_NEEDED);
    return user;
  }

  // ---------- who is asking ----------

  currentUser(data: Data | null): StoredUser | null {
    try {
      const saved = JSON.parse(this.session.getItem(SESSION_KEY) ?? 'null');
      if (!saved || saved.until < Date.now()) return null;
      const user = data?.users.find((candidate) => candidate.id === saved.userId);
      // The tail of the password hash ties the login to the password: resetting it ends the login.
      return user?.active && user.passwordHash.slice(-16) === saved.key ? user : null;
    } catch {
      return null;
    }
  }

  remember(user: StoredUser) {
    this.session.setItem(
      SESSION_KEY,
      JSON.stringify({ userId: user.id, key: user.passwordHash.slice(-16), until: Date.now() + SESSION_MS }),
    );
  }

  requireUser(data: Data): StoredUser {
    const user = this.currentUser(data);
    if (!user) throw new ApiError(401, LOGIN_NEEDED);
    return user;
  }

  requireAdmin(data: Data): StoredUser {
    const user = this.requireUser(data);
    if (user.role !== ADMIN) throw new ApiError(403, 'הפעולה מותרת למנהל מערכת בלבד');
    return user;
  }

  // Before the first-run setup there is no data file yet; the site then shows an empty calendar.
  async data(fresh = false): Promise<Data> {
    return (await this.database.read(fresh)) ?? newSiteData();
  }
}
