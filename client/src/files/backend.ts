// The site's API, answered inside the browser. The screens ask for the same addresses as in the
// hosted version ("/api/events" and so on); here the answers are worked out from the data file in
// the SharePoint folder instead of by a server.
//
// Logins and permissions are checked here, in the browser. That keeps people from changing things
// by mistake and keeps units apart, but it is not a lock: anyone SharePoint lets write to the
// folder could change the data file directly.
import bcrypt from 'bcryptjs';
import { APPROVED, type CalendarEvent, type Change, type ChangeRequest, HOLIDAYS, type Layer, type LayerKind, PENDING, REJECTED, type Unit } from '../types.ts';
import { type Data, Database, emptyData, KEPT_DELETED_MS, type StoredUser } from './database.ts';
import {
  ADMIN,
  ApiError,
  assertCanEditEvent,
  assertNotLocked,
  canEditLayer,
  assertNotBlocked,
  blockersOf,
  assertValidPassword,
  defaultShowInGraph,
  differs,
  EDITOR,
  newId,
  recordChange,
  resolveBlockedUnits,
  shapeForLayer,
  statusesOf,
  validateStatus,
  assertMayChangeUnit,
  assertMayPlaceUnder,
  TEXT_FIELDS,
  validateEvent,
  validateLayer,
  validateNameAndColor,
  validateUnit,
  validateUser,
  withDescendants,
} from './rules.ts';

/** Every new user starts with this password, and must replace it when first logging in. */
export const INITIAL_PASSWORD = '12345678';
const MUST_CHANGE_PASSWORD = 'יש להחליף את הסיסמה הראשונית לפני שממשיכים';

/** Where the login of this browser tab is remembered. */
export interface SessionStore {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

const SESSION_KEY = 'calendar-session';
const SESSION_MS = 12 * 60 * 60 * 1000;
const RECENT_MS = 7 * 24 * 60 * 60 * 1000;
const MAX_FAILURES = 5;
const LOCK_MS = 15 * 60 * 1000;
const HASH_ROUNDS = 10;

interface Request {
  method: string;
  path: string;
  query: URLSearchParams;
  body: any;
}

const text = (value: unknown) => String(value ?? '').trim();
const list = (value: string | null) => (value ? value.split(',').filter(Boolean) : []);
const publicUser = ({ passwordHash, ...user }: StoredUser) => user;
const byOrder = <T extends { order: number | null }>(rows: T[]) => [...rows].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));

const EVENT = 'מופע';
const UNIT = 'מסגרת';
const BLOCKED = 'חסימה';
const ADD = 'הוספה';
const UPDATE = 'עדכון';
const DELETE = 'מחיקה';
const RESTORE = 'שחזור';
const LOGIN_NEEDED = 'נדרשת התחברות';
/** Decided requests are listed this long. */
const KEEP_REQUESTS_MS = 7 * 24 * 60 * 60 * 1000;
/** What a request about an event may change: what an editor may change in the form. */
const EVENT_FIELDS = [...TEXT_FIELDS, 'showInGraph', 'blockedUnits', 'internal'];
const UNIT_FIELDS = ['name', 'parentId', 'color', 'order', 'icon'];
const MAX_SITE_NAME = 60;
const LOGO = /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/;
const MAX_LOGO_LENGTH = 30000;
const UNITS_NEED_APPROVAL = 'שינוי מסגרות על ידי עורך דורש אישור מנהל מערכת. יש לשלוח בקשה.';

/** A unit's fields from a request body, on top of `current` when changing an existing unit. */
function unitFrom(body: any, data: Data, current: Unit | null, id: string): Unit {
  const parentId = body.parentId !== undefined ? text(body.parentId) : (current?.parentId ?? '');
  const lastOrder = Math.max(0, ...data.units.filter((unit) => unit.parentId === parentId).map((unit) => unit.order ?? 0));
  const hasOrder = body.order !== undefined && body.order !== '' && body.order !== null;
  return {
    id: current?.id ?? id,
    name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
    parentId,
    color: body.color !== undefined ? text(body.color) : (current?.color ?? ''),
    order: hasOrder ? Number(body.order) : (current?.order ?? lastOrder + 1),
    icon: body.icon !== undefined ? text(body.icon) : (current?.icon ?? ''),
  };
}

/** A unit can be deleted only when nothing belongs to it - or, if so asked, nothing but its events. */
function assertUnitDeletable(data: Data, unit: Unit, withEvents = false) {
  const inUse = [
    [data.units.filter((other) => other.parentId === unit.id).length, 'תתי-מסגרות'],
    [withEvents ? 0 : data.events.filter((event) => event.unitId === unit.id).length, 'מופעים'],
    [data.users.filter((user) => user.unitId === unit.id).length, 'משתמשים'],
  ].filter(([count]) => (count as number) > 0);
  if (inUse.length) {
    const details = inUse.map(([count, what]) => `${count} ${what}`).join(', ');
    throw new ApiError(400, `אי אפשר למחוק מסגרת שמשויכים אליה ${details}. יש להעביר או למחוק אותם קודם.`);
  }
  if (data.units.length === 1) throw new ApiError(400, 'חייבת להישאר לפחות מסגרת אחת');
}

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

/**
 * Puts a deleted event in the recycle bin of whoever deleted it, as it was. `now` is chosen outside
 * the change, which may run more than once.
 */
function toRecycleBin(data: Data, event: CalendarEvent, user: string, now: string) {
  data.deleted = [...data.deleted.filter((record) => record.event.id !== event.id), { event, deletedBy: user, deletedAt: now }];
}

/**
 * Deletes the events that match, each one written to the change log; says how many. With `now`,
 * they are kept in the recycle bin. Without it - events deleted together with their unit or layer,
 * which could never be restored into a unit or layer made again (it gets a new id) - they are
 * gone, and come back only from a backup (the site owner's decision).
 */
function deleteEventsWhere(data: Data, user: string, matches: (event: CalendarEvent) => boolean, now?: string) {
  const gone = data.events.filter(matches);
  for (const event of gone) {
    recordChange(data, user, 'מחיקה', event, null);
    if (now) toRecycleBin(data, event, user, now);
  }
  data.events = data.events.filter((event) => !matches(event));
  return gone.length;
}

/** Whether the user may approve or reject the request. */
function mayDecide(user: StoredUser, request: ChangeRequest) {
  if (user.role === ADMIN) return true;
  return request.subject === BLOCKED && !!request.toUnit && user.unitId === request.toUnit && user.username !== request.user;
}

/** Why a pending request needs a closer look before it is approved, if it does. */
function requestWarning(request: ChangeRequest, data: Data) {
  if (request.subject === BLOCKED) {
    const event = data.events.find((candidate) => candidate.id === request.targetId);
    if (request.action === UPDATE && !event) return 'המופע נמחק מאז הבקשה';
    if (request.action === UPDATE && event!.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
    const stillBlocking = request.blockers.split(',').filter(Boolean)
      .some((id) => data.events.some((candidate) => candidate.id === id && candidate.blockedUnits));
    return stillBlocking ? '' : 'החסימה הוסרה מאז הבקשה';
  }
  if (request.subject === UNIT) {
    const unit = data.units.find((candidate) => candidate.id === request.targetId);
    if (request.action === ADD) {
      const parentId = String(request.changes.parentId ?? '');
      return parentId && !data.units.some((candidate) => candidate.id === parentId) ? 'מסגרת האב נמחקה מאז הבקשה' : '';
    }
    if (!unit) return 'המסגרת נמחקה מאז הבקשה';
    return Object.keys(request.before).some((key) => (unit as any)[key] !== request.before[key]) ? 'המסגרת השתנתה מאז הבקשה' : '';
  }
  const event = data.events.find((candidate) => candidate.id === request.targetId);
  if (!event) return 'המופע נמחק מאז הבקשה';
  if (event.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
  return '';
}

/** Who asked for a request, for the change log: username, and full name (as now, or as when asked). */
const askedBy = (data: Data, request: ChangeRequest) => ({
  user: request.user,
  userName: data.users.find((candidate) => candidate.username === request.user)?.fullName ?? request.userName ?? '',
});

/** How change log entries of approved requests were written before the approver and who asked were kept apart. */
const COMBINED_APPROVAL = /^(.+?) \(אישור בקשה של (.+)\)$/;

/**
 * A change log entry with the approver as its user: entries written before the two were kept apart
 * said "approver (אישור בקשה של asker)" in `user`, and are read as if written now.
 */
export function splitApproval(change: Change): Change {
  if (change.approvedFor) return change;
  const combined = change.user.match(COMBINED_APPROVAL);
  return combined ? { ...change, user: combined[1], userName: '', approvedFor: combined[2], approvedForName: '' } : change;
}

/** Makes the change a request asks for, on things as they are now: only the fields it changes. */
function applyRequest(data: Data, request: ChangeRequest, approver: StoredUser, now: string) {
  if (request.subject === UNIT) {
    const unit = data.units.find((candidate) => candidate.id === request.targetId);
    if (request.action === ADD) {
      // Made again after a save that was cut short, and already there.
      if (unit) return;
      const added = unitFrom({ icon: '', ...request.changes }, data, null, request.targetId);
      validateUnit(added, data);
      data.units.push(added);
    } else if (request.action === DELETE) {
      if (!unit) return;
      assertUnitDeletable(data, unit);
      data.units = data.units.filter((candidate) => candidate.id !== unit.id);
    } else {
      if (!unit) throw new ApiError(400, 'המסגרת נמחקה מאז הבקשה. אפשר רק לדחות אותה.');
      const changed = unitFrom(request.changes, data, unit, unit.id);
      data.units = data.units.map((candidate) => (candidate.id === unit.id ? changed : candidate));
      validateUnit(changed, data);
    }
    return;
  }

  if (request.subject === BLOCKED && request.action === ADD) {
    // Made again after a save that was cut short, and already there.
    if (data.events.some((event) => event.id === request.targetId)) return;
    const event = {
      ...(request.changes as Partial<CalendarEvent>), id: request.targetId,
      createdBy: request.user, createdAt: now, updatedBy: approver.username, updatedAt: now, version: 1,
    } as CalendarEvent;
    shapeForLayer(event, data);
    validateEvent(event, data);
    data.events.push(event);
    recordChange(data, approver.username, 'יצירה', null, event, askedBy(data, request));
    return;
  }

  const index = data.events.findIndex((event) => event.id === request.targetId);
  if (index === -1) throw new ApiError(400, 'המופע נמחק מאז הבקשה. אפשר רק לדחות אותה.');
  const before = data.events[index];
  const who = approver.username;
  const asked = askedBy(data, request);
  if (request.action === DELETE) {
    data.events.splice(index, 1);
    recordChange(data, who, 'מחיקה', before, null, asked);
    // In the recycle bin of the editor who asked for the deletion (the site owner's decision).
    toRecycleBin(data, before, request.user, now);
    return;
  }
  const event: CalendarEvent = {
    ...before, ...(request.changes as Partial<CalendarEvent>), updatedBy: approver.username, updatedAt: now, version: before.version + 1,
  };
  shapeForLayer(event, data);
  validateEvent(event, data);
  data.events[index] = event;
  recordChange(data, who, 'עדכון', before, event, asked);
}

/** The chosen editors of a layer, as a comma-separated list of the ids of existing users. */
function editorsOf(value: unknown, users: StoredUser[]) {
  const wanted = [...new Set(Array.isArray(value) ? value.map(String) : String(value ?? '').split(','))].filter(Boolean);
  if (wanted.some((id) => !users.some((user) => user.id === id))) throw new ApiError(400, 'אחד העורכים שנבחרו אינו קיים');
  return wanted.join(',');
}

export class Backend {
  private database: Database;
  private session: SessionStore;
  private rounds: number;
  private failures = new Map<string, { count: number; lockedUntil: number }>();

  /** Event changes are saved in the background unless `waitForSaves` (used by tests of the saving itself). */
  private waitForSaves: boolean;

  constructor(database: Database, session: SessionStore, rounds = HASH_ROUNDS, waitForSaves = false) {
    this.database = database;
    this.session = session;
    this.rounds = rounds;
    this.waitForSaves = waitForSaves;
  }

  /**
   * Saves an event change: shown at once and saved in the background, or awaited when so asked.
   * `about` goes with the failure notice, should the save fail (see SaveState).
   */
  private saveEventChange<T>(label: string, change: (draft: Data) => T, about?: unknown): Promise<T> {
    return this.waitForSaves ? this.database.mutate(change) : this.database.mutateInBackground(label, change, about);
  }

  /**
   * Who makes a change saved in the background: found once, when the change is made, by the login
   * of the moment. The save itself may run again later - after logging out, or after the login
   * expired - and finds the same user by id (see actingUser).
   */
  private async actor(): Promise<string> {
    return this.requireUser(await this.data()).id;
  }

  private actingUser(data: Data, id: string): StoredUser {
    const user = data.users.find((candidate) => candidate.id === id);
    if (!user?.active) throw new ApiError(401, LOGIN_NEEDED);
    return user;
  }

  // ---------- who is asking ----------

  private currentUser(data: Data | null): StoredUser | null {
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

  private remember(user: StoredUser) {
    this.session.setItem(
      SESSION_KEY,
      JSON.stringify({ userId: user.id, key: user.passwordHash.slice(-16), until: Date.now() + SESSION_MS }),
    );
  }

  private requireUser(data: Data): StoredUser {
    const user = this.currentUser(data);
    if (!user) throw new ApiError(401, LOGIN_NEEDED);
    return user;
  }

  private requireAdmin(data: Data): StoredUser {
    const user = this.requireUser(data);
    if (user.role !== ADMIN) throw new ApiError(403, 'הפעולה מותרת למנהל מערכת בלבד');
    return user;
  }

  // ---------- the API ----------

  /** Answers one request of the site. Throws ApiError with the same statuses a server would send. */
  async handle(method: string, url: string, body?: any): Promise<any> {
    const parsed = new URL(url, 'http://local');
    const request: Request = { method, path: parsed.pathname.replace(/^\/api/, ''), query: parsed.searchParams, body: body ?? {} };
    const route = (m: string, pattern: RegExp) => (method === m ? request.path.match(pattern) : null);
    let match: RegExpMatchArray | null;

    // A user still on the initial password may look, change the password or log out - nothing else.
    if (method !== 'GET' && !['/auth/password', '/auth/logout', '/auth/login', '/setup', '/split'].includes(request.path)) {
      if (this.currentUser(await this.data(true))?.mustChangePassword) throw new ApiError(403, MUST_CHANGE_PASSWORD);
    }

    if (route('GET', /^\/health$/)) {
      const data = await this.database.read();
      // `setup` tells the site that this folder has no administrator yet; `split`, that it still
      // has the single data file of an earlier version, which an administrator is to split.
      // `newVersion`: a later version of the site has written the files since this page was loaded.
      const newer = await this.database.newerVersion();
      return {
        ok: true, demo: false, setup: !data || data.users.length === 0, split: await this.database.needsSplit(),
        ...(newer ? { newVersion: true } : {}),
      };
    }
    if (route('POST', /^\/split$/)) {
      this.requireAdmin(await this.data(true));
      await this.database.splitLegacy();
      return undefined;
    }
    if (route('POST', /^\/setup$/)) return this.setUp(request.body);

    if (route('GET', /^\/auth\/me$/)) {
      const user = this.currentUser(await this.database.read());
      return { user: user ? publicUser(user) : null };
    }
    if (route('POST', /^\/auth\/login$/)) return this.logIn(request.body);
    if (route('POST', /^\/auth\/logout$/)) {
      // Changes still being saved finish first, as the one who made them.
      await this.database.settled();
      this.session.removeItem(SESSION_KEY);
      return undefined;
    }
    if (route('POST', /^\/auth\/password$/)) return this.changePassword(request.body);

    if (route('GET', /^\/units$/)) return (await this.data()).units;
    if (route('GET', /^\/categories$/)) return (await this.data()).categories;
    if (route('GET', /^\/events$/)) {
      const data = await this.data();
      const nameOf = namesOf(data);
      return filterEvents(data, request.query, this.currentUser(data)).map((event) => ({ ...event, updatedByName: nameOf(event.updatedBy) }));
    }
    if (route('GET', /^\/changes$/)) return this.recentChanges(request.query.get('internal') === '1');
    if ((match = route('GET', /^\/events\/([^/]+)$/))) {
      const data = await this.data(true);
      const event = data.events.find((candidate) => candidate.id === match![1]);
      if (!event) throw new ApiError(404, 'המופע לא נמצא');
      return { ...event, updatedByName: namesOf(data)(event.updatedBy) };
    }

    if (route('POST', /^\/events$/)) return this.createEvent(request.body);
    if ((match = route('PUT', /^\/events\/([^/]+)$/))) return this.updateEvent(match[1], request.body);
    if ((match = route('DELETE', /^\/events\/([^/]+)$/))) return this.deleteEvent(match[1]);
    if (route('POST', /^\/events\/delete-many$/)) return this.deleteEvents(request.body);
    if (route('GET', /^\/deleted$/)) return this.recycleBin();
    if ((match = route('POST', /^\/deleted\/([^/]+)\/restore$/))) return this.restoreEvent(match[1]);

    if (route('GET', /^\/users$/)) {
      const data = await this.data(true);
      this.requireAdmin(data);
      return data.users.map(publicUser);
    }
    if (route('POST', /^\/users$/)) return this.createUser(request.body);
    if ((match = route('PUT', /^\/users\/([^/]+)$/))) return this.updateUser(match[1], request.body);
    if ((match = route('DELETE', /^\/users\/([^/]+)$/))) {
      if (!(await this.data(true)).users.some((user) => user.id === match![1])) throw new ApiError(404, 'המשתמש לא נמצא');
      return this.deleteUser(match[1]);
    }

    if (route('POST', /^\/units$/)) return this.saveUnit(null, request.body);
    if ((match = route('PUT', /^\/units\/([^/]+)$/))) return this.saveUnit(match[1], request.body);
    if ((match = route('DELETE', /^\/units\/([^/]+)$/))) return this.deleteUnit(match[1], request.query.get('withEvents') === '1');
    if (route('POST', /^\/categories$/)) return this.saveCategory(null, request.body);
    if ((match = route('PUT', /^\/categories\/([^/]+)$/))) return this.saveCategory(match[1], request.body);
    if ((match = route('DELETE', /^\/categories\/([^/]+)$/))) return this.deleteCategory(match[1]);

    if (route('GET', /^\/statuses$/)) return statusesOf(await this.data());
    if (route('POST', /^\/statuses$/)) return this.saveStatus(null, request.body);
    if ((match = route('PUT', /^\/statuses\/([^/]+)$/))) return this.saveStatus(match[1], request.body);
    if ((match = route('DELETE', /^\/statuses\/([^/]+)$/))) return this.deleteStatus(match[1]);

    if (route('GET', /^\/layers$/)) return byOrder((await this.data()).layers);
    if (route('POST', /^\/layers$/)) return this.saveLayer(null, request.body);
    if ((match = route('PUT', /^\/layers\/([^/]+)$/))) return this.saveLayer(match[1], request.body);
    if ((match = route('DELETE', /^\/layers\/([^/]+)$/))) return this.deleteLayer(match[1], request.query.get('withEvents') === '1');
    if ((match = route('POST', /^\/layers\/([^/]+)\/holidays$/))) return this.addHolidays(match[1], request.body);

    if (route('GET', /^\/requests$/)) return this.listRequests();
    if (route('POST', /^\/requests$/)) return this.createRequest(request.body);
    if (route('POST', /^\/requests\/approve-all$/)) return this.approveAll(request.body);
    if ((match = route('POST', /^\/requests\/([^/]+)\/(approve|reject)$/))) {
      return this.decideRequest(match[1], match[2], request.body);
    }

    if (route('GET', /^\/settings$/)) return (await this.data()).settings;
    if (route('PUT', /^\/settings$/)) {
      return this.database.mutate((draft) => {
        this.requireAdmin(draft);
        const body = request.body;
        if (typeof body.pinTopUnits === 'boolean') draft.settings.pinTopUnits = body.pinTopUnits;
        if (typeof body.siteName === 'string') {
          const name = text(body.siteName);
          if (name.length > MAX_SITE_NAME) throw new ApiError(400, `שם האתר ארוך מדי (עד ${MAX_SITE_NAME} תווים)`);
          draft.settings.siteName = name;
        }
        if (typeof body.siteLogo === 'string') {
          const logo = text(body.siteLogo);
          if (logo && (!LOGO.test(logo) || logo.length > MAX_LOGO_LENGTH)) throw new ApiError(400, 'הסמל אינו תמונה תקינה או שהוא גדול מדי');
          draft.settings.siteLogo = logo;
        }
        return draft.settings;
      });
    }

    if (route('GET', /^\/backups$/)) {
      this.requireAdmin(await this.data(true));
      return this.database.listBackups();
    }
    if ((match = route('POST', /^\/backups\/([^/]+)\/restore$/))) {
      this.requireAdmin(await this.data(true));
      const name = decodeURIComponent(match[1]);
      if (!(await this.database.hasBackup(name))) throw new ApiError(404, 'הגיבוי לא נמצא');
      await this.database.restore(name);
      return undefined;
    }
    // The "SharePoint folder" panel of the hosted version does not apply: the folder is the data.
    if (route('GET', /^\/sharepoint$/)) return { folder: null };

    throw new ApiError(404, 'הנתיב לא נמצא');
  }

  // Before the first-run setup there is no data file yet; the site then shows an empty calendar.
  private async data(fresh = false): Promise<Data> {
    return (await this.database.read(fresh)) ?? emptyData();
  }

  // ---------- first run and logins ----------

  /** Creates the data file with its first administrator. Only possible while there are no users. */
  private async setUp(body: any) {
    assertValidPassword(body.password);
    const passwordHash = await bcrypt.hash(body.password, this.rounds);
    const user = await this.database.mutate((draft) => {
      if (draft.users.length > 0) throw new ApiError(409, 'האתר כבר הוגדר. יש להתחבר עם מנהל המערכת הקיים.');
      const admin: StoredUser = {
        id: newId('USR'), username: text(body.username), fullName: text(body.fullName), passwordHash,
        role: ADMIN, unitId: '', active: true,
      };
      draft.users.push(admin);
      validateUser(admin, draft);
      return admin;
    });
    this.remember(user);
    return { user: publicUser(user) };
  }

  private async logIn(body: any) {
    const username = text(body.username).toLowerCase();
    const attempts = this.failures.get(username);
    if (attempts && attempts.lockedUntil > Date.now()) {
      const minutes = Math.ceil((attempts.lockedUntil - Date.now()) / 60_000);
      throw new ApiError(429, `יותר מדי ניסיונות כושלים. אפשר לנסות שוב בעוד ${minutes} דקות.`);
    }
    const data = await this.data(true);
    const user = data.users.find((candidate) => candidate.username.toLowerCase() === username);
    const ok = !!user && user.active && (await bcrypt.compare(String(body.password ?? ''), user.passwordHash));
    if (!ok) {
      const entry = attempts ?? { count: 0, lockedUntil: 0 };
      entry.count += 1;
      if (entry.count >= MAX_FAILURES) {
        entry.count = 0;
        entry.lockedUntil = Date.now() + LOCK_MS;
      }
      this.failures.set(username, entry);
      throw new ApiError(401, 'שם המשתמש או הסיסמה שגויים');
    }
    this.failures.delete(username);
    this.remember(user);
    return { user: publicUser(user) };
  }

  private async changePassword(body: any) {
    const me = this.requireUser(await this.data(true));
    if (!(await bcrypt.compare(String(body.currentPassword ?? ''), me.passwordHash))) {
      throw new ApiError(400, 'הסיסמה הנוכחית שגויה');
    }
    assertValidPassword(body.newPassword);
    if (body.newPassword === body.currentPassword) throw new ApiError(400, 'הסיסמה החדשה חייבת להיות שונה מהנוכחית');
    const passwordHash = await bcrypt.hash(body.newPassword, this.rounds);
    const updated = await this.database.mutate((draft) => {
      const user = draft.users.find((candidate) => candidate.id === me.id);
      if (!user) throw new ApiError(404, 'המשתמש לא נמצא');
      user.passwordHash = passwordHash;
      user.mustChangePassword = false;
      return user;
    });
    this.remember(updated);
    return undefined;
  }

  // ---------- events ----------

  private pickFields(body: any) {
    const fields: Record<string, string> = {};
    for (const key of TEXT_FIELDS) if (body[key] !== undefined) fields[key] = text(body[key]);
    return fields;
  }

  // The event changes are shown at once and saved in the background (see `mutateInBackground`),
  // so their id and time are chosen once, outside the change itself.

  private async createEvent(body: any) {
    const id = newId('E');
    const now = new Date().toISOString();
    const actor = await this.actor();
    // Should the save fail, the form can be opened again with what was filled in.
    const about = { draft: { ...body }, userId: actor };
    return this.saveEventChange(`שמירת המופע "${text(body.title)}" נכשלה`, (draft) => {
      const user = this.actingUser(draft, actor);
      // Made again after a save that was cut short, and already there.
      const done = draft.events.find((existing) => existing.id === id);
      if (done) return done;
      const event = {
        startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(draft)[0].name,
        ...this.pickFields(body),
        id, createdBy: user.username, createdAt: now, updatedBy: user.username, updatedAt: now, version: 1,
      } as CalendarEvent;
      event.endDate ||= event.startDate;
      event.showInGraph = typeof body.showInGraph === 'boolean' ? body.showInGraph : defaultShowInGraph(event);
      // Only an administrator locks.
      event.locked = user.role === ADMIN && body.locked === true;
      event.internal = body.internal === true;
      // An event of a layer blocks nothing (see shapeForLayer).
      event.blockedUnits = event.layerId ? '' : resolveBlockedUnits(user, draft.units, body.blockedUnits);
      shapeForLayer(event, draft);
      validateEvent(event, draft);
      assertCanEditEvent(user, draft, event);
      assertNotBlocked(user, draft, event);
      draft.events.push(event);
      recordChange(draft, user.username, 'יצירה', null, event);
      return event;
    }, about);
  }

  private async updateEvent(id: string, body: any) {
    const now = new Date().toISOString();
    const actor = await this.actor();
    const current = (await this.data()).events.find((event) => event.id === id);
    const title = current?.title ?? '';
    // Should the save fail, the form can be opened again with the change in it, on the version it was based on.
    const about = { draft: { ...current, ...body, id }, userId: actor };
    return this.saveEventChange(`שמירת השינוי במופע "${title}" נכשלה`, (draft) => {
      const user = this.actingUser(draft, actor);
      const index = draft.events.findIndex((event) => event.id === id);
      if (index === -1) throw new ApiError(404, 'המופע לא נמצא');
      const before = draft.events[index];
      assertCanEditEvent(user, draft, before);
      // Made again after a save that was cut short (between the two files of an event that moved
      // to another unit), and already there.
      if (before.updatedAt === now && before.updatedBy === user.username && before.version === Number(body.version) + 1) {
        return before;
      }
      assertNotLocked(user, before);
      if (Number(body.version) !== before.version) {
        throw new ApiError(409, 'המופע עודכן בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.');
      }
      const event: CalendarEvent = {
        ...before, ...this.pickFields(body),
        updatedBy: user.username, updatedAt: now, version: before.version + 1,
      };
      if (user.role === ADMIN && typeof body.locked === 'boolean') event.locked = body.locked;
      if (typeof body.internal === 'boolean') event.internal = body.internal;
      if (typeof body.showInGraph === 'boolean') {
        event.showInGraph = body.showInGraph;
      } else if (defaultShowInGraph(event) !== defaultShowInGraph(before)) {
        // Dragged from one day to several (or back) without saying otherwise: follow the default.
        event.showInGraph = defaultShowInGraph(event);
      }
      event.blockedUnits = event.layerId ? '' : resolveBlockedUnits(user, draft.units, body.blockedUnits, before.blockedUnits);
      shapeForLayer(event, draft);
      validateEvent(event, draft);
      // Moving an event into a unit (or layer) outside the editor's scope is not allowed either.
      assertCanEditEvent(user, draft, event);
      // An event already inside blocked dates may still be edited, as long as it is not moved.
      if (event.startDate !== before.startDate || event.endDate !== before.endDate) {
        assertNotBlocked(user, draft, event);
      }
      draft.events[index] = event;
      recordChange(draft, user.username, 'עדכון', before, event);
      return event;
    }, about);
  }

  private async deleteEvent(id: string) {
    const title = (await this.data()).events.find((event) => event.id === id)?.title ?? '';
    // Deleting an event that is no longer there - deleted meanwhile by someone else, or by this very
    // change in a save that was cut short - leaves things as asked.
    if (!(await this.data()).events.some((event) => event.id === id)) throw new ApiError(404, 'המופע לא נמצא');
    const actor = await this.actor();
    const now = new Date().toISOString();
    return this.saveEventChange(`מחיקת המופע "${title}" נכשלה`, (draft) => {
      const user = this.actingUser(draft, actor);
      const index = draft.events.findIndex((event) => event.id === id);
      if (index === -1) return undefined;
      assertCanEditEvent(user, draft, draft.events[index]);
      assertNotLocked(user, draft.events[index]);
      const [before] = draft.events.splice(index, 1);
      recordChange(draft, user.username, 'מחיקה', before, null);
      toRecycleBin(draft, before, user.username, now);
      return undefined;
    });
  }

  /** The recycle bin: the events this user deleted (and only theirs - administrators too), newest first. */
  private async recycleBin() {
    const data = await this.data(true);
    const user = this.requireUser(data);
    const since = new Date(Date.now() - KEPT_DELETED_MS).toISOString();
    return data.deleted.filter((record) => record.deletedBy === user.username && record.deletedAt > since).reverse();
  }

  /**
   * Puts an event from the user's recycle bin back as it was. Not possible when its unit, layer or
   * category is gone; a status no longer in the list becomes the first one.
   */
  private async restoreEvent(id: string) {
    const actor = await this.actor();
    const since = new Date(Date.now() - KEPT_DELETED_MS).toISOString();
    const title = (await this.data()).deleted.find((record) => record.event.id === id)?.event.title ?? '';
    return this.saveEventChange(`שחזור המופע "${title}" נכשל`, (draft) => {
      const user = this.actingUser(draft, actor);
      const record = draft.deleted.find((candidate) => candidate.event.id === id && candidate.deletedBy === user.username && candidate.deletedAt > since);
      const existing = draft.events.find((event) => event.id === id);
      if (!record) {
        // Restored by this very change, in a save that was cut short.
        if (existing) return existing;
        throw new ApiError(404, 'המופע לא נמצא בסל המחזור.');
      }
      if (existing) {
        // Restored by this very change, in a save cut short between two files: the bin is tidied.
        if (existing.version === record.event.version && existing.updatedAt === record.event.updatedAt) {
          draft.deleted = draft.deleted.filter((candidate) => candidate !== record);
          return existing;
        }
        throw new ApiError(409, 'המופע כבר קיים בלוח.');
      }
      const event: CalendarEvent = { ...record.event };
      const layer = event.layerId ? draft.layers.find((candidate) => candidate.id === event.layerId) : undefined;
      if (event.layerId && !layer) throw new ApiError(400, 'השכבה של המופע נמחקה, ולכן אי אפשר לשחזר אותו.');
      if (!event.layerId && !draft.units.some((unit) => unit.id === event.unitId)) {
        throw new ApiError(400, 'המסגרת של המופע נמחקה, ולכן אי אפשר לשחזר אותו.');
      }
      if (layer?.kind !== HOLIDAYS) {
        if (!draft.categories.some((category) => category.id === event.categoryId)) {
          throw new ApiError(400, 'הקטגוריה של המופע נמחקה, ולכן אי אפשר לשחזר אותו.');
        }
        const statuses = statusesOf(draft);
        if (!statuses.some((status) => status.name === event.status)) event.status = statuses[0].name;
      }
      // Blocked units deleted since are left out.
      event.blockedUnits = event.blockedUnits.split(',').filter((unitId) => draft.units.some((unit) => unit.id === unitId)).join(',');
      assertCanEditEvent(user, draft, event);
      validateEvent(event, draft);
      draft.events.push(event);
      draft.deleted = draft.deleted.filter((candidate) => candidate !== record);
      recordChange(draft, user.username, RESTORE, null, event);
      return event;
    });
  }

  /**
   * An administrator deletes many events at once: those chosen on the page, by their ids. Events
   * already gone are skipped (so a save cut short and made again deletes nothing twice). Locked
   * events are deleted too. Each one is written to the change log.
   */
  private async deleteEvents(body: any) {
    const wanted = new Set<string>(Array.isArray(body?.ids) ? body.ids.map(String) : []);
    const now = new Date().toISOString();
    const deleted = await this.database.mutate((draft) => {
      this.requireAdmin(draft);
      return deleteEventsWhere(draft, this.requireUser(draft).username, (event) => wanted.has(event.id), now);
    });
    return { deleted };
  }

  private async recentChanges(showInternal: boolean) {
    const data = await this.data();
    const since = new Date(Date.now() - RECENT_MS).toISOString();
    const events = new Map(data.events.map((event) => [event.id, event]));
    const user = this.currentUser(data);
    const nameOf = namesOf(data);
    return data.changes
      .filter((change) => change.time >= since)
      .map(splitApproval)
      // An internal event's changes are shown as the event is (see internalShown).
      .filter((change) => internalShown(events.get(change.eventId) ?? change, user, data.units, showInternal))
      .map((change) => ({
        ...change,
        // Entries from before the full name was kept show today's name, if the user is still there.
        userName: change.userName || nameOf(change.user),
        ...(change.approvedFor ? { approvedForName: change.approvedForName || nameOf(change.approvedFor) } : {}),
        exists: events.has(change.eventId),
      }))
      .reverse()
      .slice(0, 200);
  }

  // ---------- users ----------

  /** A user given no password gets the initial one, to be replaced at the first login. */
  private async createUser(body: any) {
    const initial = body.password === undefined || body.password === '';
    const password = initial ? INITIAL_PASSWORD : body.password;
    assertValidPassword(password);
    const passwordHash = await bcrypt.hash(password, this.rounds);
    const created = await this.database.mutate((draft) => {
      this.requireAdmin(draft);
      const user: StoredUser = {
        id: newId('USR'), username: text(body.username), fullName: text(body.fullName), passwordHash,
        role: text(body.role), unitId: text(body.unitId), active: true, mustChangePassword: initial,
      };
      draft.users.push(user);
      validateUser(user, draft);
      return user;
    });
    return publicUser(created);
  }

  private async updateUser(id: string, body: any) {
    let passwordHash: string | null = null;
    if (body.password !== undefined && body.password !== '') {
      assertValidPassword(body.password);
      passwordHash = await bcrypt.hash(body.password, this.rounds);
    }
    // Read before the change: a save cut short between files is made again in full, and must
    // still know the old name to finish renaming the history.
    const previous = (await this.data(true)).users.find((candidate) => candidate.id === id);
    const updated = await this.database.mutate((draft) => {
      this.requireAdmin(draft);
      const user = draft.users.find((candidate) => candidate.id === id);
      if (!user) throw new ApiError(404, 'המשתמש לא נמצא');
      if (body.username !== undefined) user.username = text(body.username);
      if (body.fullName !== undefined) user.fullName = text(body.fullName);
      if (body.role !== undefined) user.role = text(body.role);
      if (body.unitId !== undefined) user.unitId = text(body.unitId);
      if (body.active !== undefined) user.active = body.active === true;
      if (passwordHash) user.passwordHash = passwordHash;
      validateUser(user, draft);
      if (previous && (previous.username !== user.username || previous.fullName !== user.fullName)) {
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
  private deleteUser(id: string) {
    return this.database.mutate((draft) => {
      const admin = this.requireAdmin(draft);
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

  // ---------- units and categories ----------

  // An administrator changes units directly. An editor's changes to the units beneath their own go
  // through a request (see the requests below), which an administrator approves.

  private saveUnit(id: string | null, body: any) {
    // Chosen once: a change of units can move events between files, and is made again in full
    // when such a save is cut short.
    const newUnitId = newId('U');
    return this.database.mutate((draft) => {
      this.requireUnitAdmin(draft);
      const done = !id && draft.units.find((unit) => unit.id === newUnitId);
      if (done) return done;
      const current = id ? draft.units.find((unit) => unit.id === id) : null;
      if (id && !current) throw new ApiError(404, 'המסגרת לא נמצאה');
      const unit = unitFrom(body, draft, current ?? null, newUnitId);
      if (current) draft.units[draft.units.indexOf(current)] = unit;
      else draft.units.push(unit);
      validateUnit(unit, draft);
      return unit;
    });
  }

  private async deleteUnit(id: string, withEvents = false) {
    if (!(await this.data(true)).units.some((unit) => unit.id === id)) throw new ApiError(404, 'המסגרת לא נמצאה');
    return this.database.mutate((draft) => {
      this.requireUnitAdmin(draft);
      const unit = draft.units.find((candidate) => candidate.id === id);
      // Already deleted - by this very change, in a save that was cut short.
      if (!unit) return undefined;
      // An administrator may delete a unit together with its events (each one in the change log).
      assertUnitDeletable(draft, unit, withEvents);
      if (withEvents) deleteEventsWhere(draft, this.requireUser(draft).username, (event) => event.unitId === id);
      draft.units = draft.units.filter((candidate) => candidate.id !== id);
      return undefined;
    });
  }

  private requireUnitAdmin(data: Data) {
    const user = this.requireUser(data);
    if (user.role !== ADMIN) throw new ApiError(403, UNITS_NEED_APPROVAL);
  }

  private saveCategory(id: string | null, body: any) {
    return this.database.mutate((draft) => {
      this.requireAdmin(draft);
      const current = id ? draft.categories.find((category) => category.id === id) : null;
      if (id && !current) throw new ApiError(404, 'הקטגוריה לא נמצאה');
      const category = {
        id: current?.id ?? newId('C'),
        name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
        color: body.color !== undefined ? text(body.color) : (current?.color ?? ''),
        edgesOnly: typeof body.edgesOnly === 'boolean' ? body.edgesOnly : (current?.edgesOnly ?? false),
        colorsDay: typeof body.colorsDay === 'boolean' ? body.colorsDay : (current?.colorsDay ?? false),
      };
      if (current) draft.categories[draft.categories.indexOf(current)] = category;
      else draft.categories.push(category);
      validateNameAndColor(category, draft.categories);
      return category;
    });
  }

  private deleteCategory(id: string) {
    return this.database.mutate((draft) => {
      this.requireAdmin(draft);
      if (!draft.categories.some((category) => category.id === id)) throw new ApiError(404, 'הקטגוריה לא נמצאה');
      const events = draft.events.filter((event) => event.categoryId === id).length;
      if (events) {
        throw new ApiError(400, `אי אפשר למחוק קטגוריה שמשויכים אליה ${events} מופעים. יש לשנות את הקטגוריה שלהם קודם.`);
      }
      if (draft.categories.length === 1) throw new ApiError(400, 'חייבת להישאר לפחות קטגוריה אחת');
      draft.categories = draft.categories.filter((category) => category.id !== id);
      return undefined;
    });
  }

  // ---------- layers ----------

  private saveLayer(id: string | null, body: any) {
    return this.database.mutate((draft) => {
      this.requireAdmin(draft);
      const current = id ? draft.layers.find((layer) => layer.id === id) : null;
      if (id && !current) throw new ApiError(404, 'השכבה לא נמצאה');
      const has = (key: string) => body[key] !== undefined && body[key] !== null && body[key] !== '';
      const layer: Layer = {
        id: current?.id ?? newId('L'),
        name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
        color: body.color !== undefined ? text(body.color) : (current?.color ?? ''),
        kind: (body.kind !== undefined ? text(body.kind) : (current?.kind ?? '')) as LayerKind,
        editors: body.editors !== undefined ? editorsOf(body.editors, draft.users) : (current?.editors ?? ''),
        order: has('order') ? Number(body.order) : (current?.order ?? Math.max(0, ...draft.layers.map((l) => l.order ?? 0)) + 1),
      };
      validateLayer(layer, draft);
      if (current) {
        // The kind decides what its events are made of, so it stays while it has events.
        if (layer.kind !== current.kind && draft.events.some((event) => event.layerId === current.id)) {
          throw new ApiError(400, 'אי אפשר לשנות את הסוג של שכבה שיש בה מופעים');
        }
        draft.layers[draft.layers.indexOf(current)] = layer;
      } else {
        draft.layers.push(layer);
      }
      return layer;
    });
  }

  private deleteLayer(id: string, withEvents = false) {
    return this.database.mutate((draft) => {
      this.requireAdmin(draft);
      if (!draft.layers.some((layer) => layer.id === id)) throw new ApiError(404, 'השכבה לא נמצאה');
      const events = draft.events.filter((event) => event.layerId === id).length;
      if (withEvents) deleteEventsWhere(draft, this.requireUser(draft).username, (event) => event.layerId === id);
      else if (events) throw new ApiError(400, `אי אפשר למחוק שכבה שיש בה ${events} מופעים. יש למחוק אותם קודם.`);
      draft.layers = draft.layers.filter((layer) => layer.id !== id);
      return undefined;
    });
  }

  /**
   * Adds days to a holidays layer - the site works out a year's holidays and sends them here. A
   * day with the same name and start date as one already in the layer is skipped, so adding the
   * same year twice changes nothing.
   */
  private addHolidays(id: string, body: any) {
    const days: any[] = Array.isArray(body.holidays) ? body.holidays : [];
    // Chosen once, outside the change, which may run more than once.
    const ids = days.map(() => newId('E'));
    const now = new Date().toISOString();
    return this.database.mutate((draft) => {
      const user = this.requireUser(draft);
      const layer = draft.layers.find((candidate) => candidate.id === id);
      if (!layer) throw new ApiError(404, 'השכבה לא נמצאה');
      if (!canEditLayer(user, layer)) throw new ApiError(403, 'אין לך הרשאה לערוך מופעים של שכבה זו');
      if (layer.kind !== HOLIDAYS) throw new ApiError(400, 'אפשר להוסיף חגים רק לשכבת חגים');
      const existing = new Set(draft.events.filter((event) => event.layerId === id).map((event) => `${event.title}|${event.startDate}`));
      let added = 0;
      days.forEach((day, index) => {
        const event: CalendarEvent = {
          id: ids[index], title: text(day?.title), startDate: text(day?.startDate), endDate: text(day?.endDate || day?.startDate),
          startTime: '', endTime: '', unitId: '', layerId: id, categoryId: '', location: '', description: '',
          status: '', showInGraph: false, blockedUnits: '', locked: false,
          createdBy: user.username, createdAt: now, updatedBy: user.username, updatedAt: now, version: 1,
        };
        validateEvent(event, draft);
        const key = `${event.title}|${event.startDate}`;
        if (existing.has(key)) return;
        existing.add(key);
        // Not written to the change log: a year's holidays would push everything else out of
        // "recent changes", and mark every holiday as just changed.
        draft.events.push(event);
        added += 1;
      });
      return { added, skipped: days.length - added };
    });
  }

  // ---------- requests ----------
  // Waiting for a decision: changing or deleting a locked event, and an editor's changes to the
  // units beneath their own (for an administrator); an editor's event in dates blocked for them
  // (for the editors of the unit that blocks, or an administrator). Approving makes the change.

  private async listRequests() {
    const data = await this.data(true);
    const user = this.requireUser(data);
    const since = Date.now() - KEEP_REQUESTS_MS;
    // An administrator sees every request; anyone else the ones they sent, and the ones for them to decide.
    const seen = (request: ChangeRequest) => user.role === ADMIN || request.user === user.username || mayDecide(user, request);
    const nameOf = namesOf(data);
    return data.requests
      .filter((request) => seen(request) && (request.status === PENDING || Date.parse(request.decidedAt) > since))
      .map((request) => ({
        ...request, warning: request.status === PENDING ? requestWarning(request, data) : '', canDecide: mayDecide(user, request),
        decidedByName: request.decidedBy ? nameOf(request.decidedBy) : '',
      }))
      .reverse();
  }

  private createRequest(body: any) {
    // Chosen once, outside the change, which may run more than once.
    const id = newId('R');
    const newUnitId = newId('U');
    const newEventId = newId('E');
    const time = new Date().toISOString();
    return this.database.mutate((draft) => {
      const user = this.requireUser(draft);
      const done = draft.requests.find((request) => request.id === id);
      if (done) return done;
      if (user.role === ADMIN) throw new ApiError(400, 'מנהל מערכת מבצע את השינוי ישירות, בלי בקשה.');
      const subject = body.subject === UNIT || body.subject === BLOCKED ? body.subject : EVENT;
      const details =
        subject === UNIT ? this.unitRequest(body, draft, user, newUnitId)
          : subject === BLOCKED ? this.blockedRequest(body, draft, user, newEventId)
            : this.eventRequest(body, draft, user);
      const request: ChangeRequest = {
        id, subject, toUnit: '', blockers: '', blockedBy: '', ...details, note: text(body.note),
        user: user.username, userName: user.fullName, time, status: PENDING, decidedBy: '', decidedAt: '', reason: '',
      };
      // A new request of the same person about the same thing replaces their pending one.
      if (request.action !== ADD) {
        draft.requests = draft.requests.filter(
          (other) => !(other.status === PENDING && other.subject === subject && other.targetId === request.targetId && other.user === request.user),
        );
      }
      draft.requests.push(request);
      return { ...request, warning: '', canDecide: false };
    });
  }

  /** What an editor asks to change in a locked event: the changed fields, checked as an edit would be. */
  private eventRequest(body: any, draft: Data, user: StoredUser) {
    const event = draft.events.find((candidate) => candidate.id === text(body.targetId));
    if (!event) throw new ApiError(404, 'המופע לא נמצא');
    if (!event.locked) throw new ApiError(400, 'המופע אינו נעול; אפשר לשנות אותו ישירות.');
    assertCanEditEvent(user, draft, event);
    const action = body.action === DELETE ? DELETE : UPDATE;
    const changes: Record<string, unknown> = {};
    const before: Record<string, unknown> = {};
    if (action === UPDATE) {
      const proposed: CalendarEvent = { ...event, ...this.pickFields(body.changes ?? {}) };
      proposed.endDate ||= proposed.startDate;
      if (typeof body.changes?.showInGraph === 'boolean') proposed.showInGraph = body.changes.showInGraph;
      else if (defaultShowInGraph(proposed) !== defaultShowInGraph(event)) proposed.showInGraph = defaultShowInGraph(proposed);
      if (typeof body.changes?.internal === 'boolean') proposed.internal = body.changes.internal;
      proposed.blockedUnits = proposed.layerId
        ? ''
        : resolveBlockedUnits(user, draft.units, body.changes?.blockedUnits, event.blockedUnits);
      shapeForLayer(proposed, draft);
      validateEvent(proposed, draft);
      // Nor may the request move the event out of the editor's reach.
      assertCanEditEvent(user, draft, proposed);
      for (const key of EVENT_FIELDS) {
        if (differs(key, (proposed as any)[key], (event as any)[key])) {
          changes[key] = (proposed as any)[key];
          before[key] = (event as any)[key];
        }
      }
      if (!Object.keys(changes).length) throw new ApiError(400, 'לא שונה דבר במופע.');
    }
    return {
      targetId: event.id, action, changes, before, baseVersion: event.version,
      title: event.title, unitId: event.unitId, layerId: event.layerId, startDate: event.startDate, endDate: event.endDate,
    } as const;
  }

  /**
   * An editor's new event, or an event of theirs moved, in dates blocked for them: checked as the
   * change itself would be, except for the block. Decided by the editors of the unit that blocks.
   */
  private blockedRequest(body: any, draft: Data, user: StoredUser, newEventId: string) {
    const action = body.action === UPDATE ? UPDATE : ADD;
    const current = action === UPDATE ? draft.events.find((candidate) => candidate.id === text(body.targetId)) : undefined;
    if (action === UPDATE && !current) throw new ApiError(404, 'המופע לא נמצא');
    if (current?.locked) throw new ApiError(400, 'המופע נעול; יש לבקש את השינוי ממנהל מערכת.');
    if (current) assertCanEditEvent(user, draft, current);

    const proposed = {
      ...(current ?? {
        startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(draft)[0].name, locked: false, id: newEventId,
      }),
      ...this.pickFields(body.changes ?? {}),
    } as CalendarEvent;
    proposed.endDate ||= proposed.startDate;
    if (typeof body.changes?.showInGraph === 'boolean') proposed.showInGraph = body.changes.showInGraph;
    else if (!current || defaultShowInGraph(proposed) !== defaultShowInGraph(current)) proposed.showInGraph = defaultShowInGraph(proposed);
    if (typeof body.changes?.internal === 'boolean') proposed.internal = body.changes.internal;
    else if (!current) proposed.internal = false;
    proposed.blockedUnits = proposed.layerId
      ? ''
      : resolveBlockedUnits(user, draft.units, body.changes?.blockedUnits, current?.blockedUnits ?? '');
    shapeForLayer(proposed, draft);
    validateEvent(proposed, draft);
    assertCanEditEvent(user, draft, proposed);

    const blockers = blockersOf(user, draft, proposed);
    if (!blockers.length) throw new ApiError(400, 'התאריכים אינם חסומים; אפשר לשמור ישירות.');
    // The editors of the one unit that blocks decide; with blocks from several units, an administrator.
    const blockingUnits = [...new Set(blockers.map((blocker) => blocker.unitId))];
    const unitName = (unitId: string) => draft.units.find((unit) => unit.id === unitId)?.name ?? '';

    const changes: Record<string, unknown> = {};
    const before: Record<string, unknown> = {};
    for (const key of EVENT_FIELDS) {
      if (!current || differs(key, (proposed as any)[key], (current as any)[key])) {
        changes[key] = (proposed as any)[key];
        if (current) before[key] = (current as any)[key];
      }
    }
    return {
      targetId: proposed.id, action, changes, before, baseVersion: current?.version ?? 0,
      title: proposed.title, unitId: proposed.unitId, layerId: '', startDate: proposed.startDate, endDate: proposed.endDate,
      // ...and when nobody edits that unit (an administrator's block, say), an administrator too.
      toUnit: blockingUnits.length === 1 && draft.users.some((other) => other.active && other.role !== ADMIN && other.unitId === blockingUnits[0])
        ? blockingUnits[0]
        : '',
      blockers: blockers.map((blocker) => blocker.id).join(','),
      blockedBy: blockers.map((blocker) => `${blocker.title} (${unitName(blocker.unitId)})`).join(', '),
    } as const;
  }

  /**
   * What an editor asks to change in the units beneath their own (or in the colour and icon of
   * their own unit), checked as the change itself would be.
   */
  private unitRequest(body: any, draft: Data, user: StoredUser, newUnitId: string) {
    const action = [ADD, DELETE].includes(body.action) ? body.action : UPDATE;
    const changes: Record<string, unknown> = {};
    const before: Record<string, unknown> = {};
    let unit: Unit;
    if (action === ADD) {
      unit = unitFrom({ name: '', color: '', icon: '', ...body.changes }, draft, null, newUnitId);
      assertMayPlaceUnder(user, draft.units, unit.parentId);
      validateUnit(unit, draft);
      for (const key of UNIT_FIELDS) changes[key] = (unit as any)[key];
    } else {
      const current = draft.units.find((candidate) => candidate.id === text(body.targetId));
      if (!current) throw new ApiError(404, 'המסגרת לא נמצאה');
      // An editor's own unit: only its colour and icon can be asked for.
      const own = user.role !== ADMIN && current.id === user.unitId && action === UPDATE;
      if (!own) assertMayChangeUnit(user, draft.units, current.id);
      unit = current;
      if (action === DELETE) {
        assertUnitDeletable(draft, current);
      } else {
        const proposed = unitFrom(body.changes ?? {}, draft, current, current.id);
        if (!own) assertMayPlaceUnder(user, draft.units, proposed.parentId);
        validateUnit(proposed, { ...draft, units: draft.units.map((other) => (other.id === current.id ? proposed : other)) });
        for (const key of UNIT_FIELDS) {
          if ((proposed as any)[key] !== (current as any)[key]) {
            changes[key] = (proposed as any)[key];
            before[key] = (current as any)[key];
          }
        }
        if (!Object.keys(changes).length) throw new ApiError(400, 'לא שונה דבר במסגרת.');
        if (own && Object.keys(changes).some((key) => !['color', 'icon'].includes(key))) {
          throw new ApiError(403, 'במסגרת שלך אפשר לבקש לשנות רק את הצבע והסמל');
        }
      }
    }
    return {
      targetId: unit.id, action, changes, before, baseVersion: 0,
      title: String(changes.name ?? unit.name), unitId: action === ADD ? unit.parentId : unit.id, layerId: '', startDate: '', endDate: '',
    } as const;
  }

  private decideRequest(id: string, decision: string, body: any) {
    const now = new Date().toISOString();
    return this.database.mutate((draft) => {
      const admin = this.requireUser(draft);
      const request = draft.requests.find((candidate) => candidate.id === id);
      if (!request) throw new ApiError(404, 'הבקשה לא נמצאה');
      if (!mayDecide(admin, request)) throw new ApiError(403, 'אין לך הרשאה להחליט על הבקשה הזו');
      // Decided by this very change, in a save that was cut short.
      if (request.status !== PENDING && request.decidedAt === now) return { ...request, warning: '' };
      if (request.status !== PENDING) throw new ApiError(409, 'כבר הוחלט על הבקשה הזו');
      if (decision === 'approve') applyRequest(draft, request, admin, now);
      Object.assign(request, {
        status: decision === 'approve' ? APPROVED : REJECTED, decidedBy: admin.username, decidedAt: now,
        reason: decision === 'reject' ? text(body.reason) : '',
      });
      return { ...request, warning: '' };
    });
  }

  /**
   * Approves every pending request that needs no closer look, oldest first. Several requests on
   * the same event are approved one after another, unless a later one asks to change a field an
   * earlier one in the same go has changed: that one is left, with its warning. A request that
   * fails when made (a unit still in use, say) is left too.
   */
  private approveAll(body: any) {
    const now = new Date().toISOString();
    // With `ids`, only those requests (the ones in view).
    const only = Array.isArray(body.ids) ? new Set(body.ids.map(String)) : null;
    return this.database.mutate((draft) => {
      const admin = this.requireUser(draft);
      const touched = new Map<string, { version: number; fields: Set<string> }>();
      let approved = 0;
      let left = 0;
      const queue = draft.requests.filter(
        (candidate) => candidate.status === PENDING && mayDecide(admin, candidate) && (!only || only.has(candidate.id)),
      );
      for (const request of queue) {
        let clean: boolean;
        if (request.subject === UNIT || request.subject === BLOCKED) {
          clean = !requestWarning(request, draft);
        } else {
          const event = draft.events.find((candidate) => candidate.id === request.targetId);
          const fields = Object.keys(request.changes);
          const earlier = touched.get(request.targetId);
          clean =
            !!event &&
            (event.version === request.baseVersion ||
              (!!earlier && earlier.version === request.baseVersion && request.action !== DELETE && !fields.some((key) => earlier.fields.has(key))));
          if (clean) {
            if (!earlier) touched.set(request.targetId, { version: event!.version, fields: new Set() });
            for (const key of fields) touched.get(request.targetId)!.fields.add(key);
          }
        }
        if (!clean) {
          left += 1;
          continue;
        }
        try {
          applyRequest(draft, request, admin, now);
        } catch (error) {
          if (!(error instanceof ApiError)) throw error;
          left += 1;
          continue;
        }
        Object.assign(request, { status: APPROVED, decidedBy: admin.username, decidedAt: now, reason: '' });
        approved += 1;
      }
      return { approved, left };
    });
  }

  // ---------- statuses ----------

  private async saveStatus(id: string | null, body: any) {
    // The name the events carry now, read once: a rename touches events in every file, and is
    // made again in full when such a save is cut short.
    const oldName = id ? (await this.data(true)).statuses.find((status) => status.id === id)?.name : undefined;
    const newStatusId = newId('S');
    return this.database.mutate((draft) => {
      this.requireAdmin(draft);
      const current = id ? draft.statuses.find((status) => status.id === id) : null;
      if (id && !current) throw new ApiError(404, 'הסטטוס לא נמצא');
      const hasOrder = body.order !== undefined && body.order !== '' && body.order !== null;
      const status = {
        id: current?.id ?? newStatusId,
        name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
        strike: typeof body.strike === 'boolean' ? body.strike : (current?.strike ?? false),
        order: hasOrder ? Number(body.order) : (current?.order ?? Math.max(0, ...draft.statuses.map((s) => s.order ?? 0)) + 1),
      };
      validateStatus(status, draft.statuses);
      if (current) {
        draft.statuses[draft.statuses.indexOf(current)] = status;
        // Events keep the status by its name, so a renamed status is renamed in them too.
        const renamedFrom = oldName ?? current.name;
        if (renamedFrom !== status.name) {
          for (const event of draft.events) if (event.status === renamedFrom) event.status = status.name;
          for (const { event } of draft.deleted) if (event.status === renamedFrom) event.status = status.name;
        }
      } else {
        draft.statuses.push(status);
      }
      return status;
    });
  }

  private deleteStatus(id: string) {
    return this.database.mutate((draft) => {
      this.requireAdmin(draft);
      const status = draft.statuses.find((candidate) => candidate.id === id);
      if (!status) throw new ApiError(404, 'הסטטוס לא נמצא');
      const events = draft.events.filter((event) => event.status === status.name).length;
      if (events) throw new ApiError(400, `אי אפשר למחוק סטטוס שמשויכים אליו ${events} מופעים. יש לשנות את הסטטוס שלהם קודם.`);
      if (draft.statuses.length === 1) throw new ApiError(400, 'חייב להישאר לפחות סטטוס אחד');
      draft.statuses = draft.statuses.filter((candidate) => candidate.id !== id);
      return undefined;
    });
  }

  // ---------- Excel ----------
  // The Excel code is large and is only loaded when someone exports or imports.

  /** The events passing the filters, as an Excel file. Open to everyone, like viewing. */
  async exportFile(query: URLSearchParams): Promise<ArrayBuffer> {
    const { exportWorkbook } = await import('./excel.ts');
    const data = await this.data(true);
    return exportWorkbook(data, filterEvents(data, query, this.currentUser(data)));
  }

  /** Reports what an uploaded Excel file would change and, unless `dryRun`, makes the changes. */
  async importFile(file: ArrayBuffer, dryRun: boolean) {
    const { importRows, readImport } = await import('./excel.ts');
    const data = await this.data(true);
    const admin = this.requireAdmin(data);
    // New rows get their ids now, once: an import can touch many files, and is made again in full
    // when such a save is cut short - finding the rows it already added.
    const rows = (await readImport(file)).map((row) =>
      row.record.id ? row : { ...row, record: { ...row.record, id: newId('E') } },
    );
    const preview = importRows(rows, structuredClone(data), admin, true);
    // A dry run reports only. So does a file that changes nothing: the data file is not rewritten.
    if (dryRun || preview.added + preview.updated === 0) return { ...preview, applied: false };
    const report = await this.database.mutate((draft) =>
      importRows(rows, draft, this.requireAdmin(draft), false),
    );
    return { ...report, applied: true };
  }
}

/** The events that pass the filters of a query string - the same filters as the hosted version. */
/**
 * Whether an internal event is in view: for the users of its unit and the units beneath it, or
 * for anyone who chose to see internal events. Not a secret - only hidden unless asked for.
 */
export function internalShown(event: { internal?: boolean; unitId: string }, user: StoredUser | null, units: Unit[], showAll: boolean) {
  if (!event.internal || showAll) return true;
  return !!user?.unitId && withDescendants(units, [event.unitId]).has(user.unitId);
}

/**
 * Who a username belongs to, by full name, for showing: the user's current full name; for a user
 * since deleted, the name kept with their latest change log entry; failing both, the username.
 */
export function namesOf(data: Data): (username: string) => string {
  const current = new Map(data.users.map((user) => [user.username, user.fullName]));
  const logged = new Map<string, string>();
  // Oldest first: the latest name kept wins.
  for (const change of data.changes) if (change.userName) logged.set(change.user, change.userName);
  return (username) => current.get(username) || logged.get(username) || username;
}

export function filterEvents(data: Data, query: URLSearchParams, user: StoredUser | null = null): CalendarEvent[] {
  const from = query.get('from');
  const to = query.get('to');
  const units = list(query.get('units'));
  const categories = list(query.get('categories'));
  const statuses = list(query.get('statuses'));
  const layers = list(query.get('layers'));
  // What was unticked in the filters: hidden, whatever else is chosen.
  const hideCategories = list(query.get('hideCategories'));
  const hideStatuses = list(query.get('hideStatuses'));
  const hideLayers = list(query.get('hideLayers'));
  const holidayLayers = new Set(data.layers.filter((layer) => layer.kind === HOLIDAYS).map((layer) => layer.id));
  // With exact=1 only the chosen units themselves, without the units beneath them.
  const unitSet = !units.length ? null : query.get('exact') === '1' ? new Set(units) : withDescendants(data.units, units);
  // A hidden unit hides what is beneath it too, unless the filter is exact.
  const hideUnits = list(query.get('hideUnits'));
  const hiddenUnits = query.get('exact') === '1' ? new Set(hideUnits) : withDescendants(data.units, hideUnits);
  const needle = query.get('q')?.toLowerCase() ?? null;
  const graphOnly = query.get('graph') === '1';
  // Only the events that block units - asked for regardless of the other filters.
  const blockingOnly = query.get('blocking') === '1';

  return data.events.filter((event) => {
    if (from && event.endDate < from) return false;
    if (to && event.startDate > to) return false;
    // The units filter is about the organisation's events, the layers filter about the layers'.
    if (event.layerId) {
      if (layers.length && !layers.includes(event.layerId)) return false;
      if (hideLayers.includes(event.layerId)) return false;
    } else if ((unitSet && !unitSet.has(event.unitId)) || hiddenUnits.has(event.unitId)) {
      return false;
    }
    // A holiday has no category or status, and is always in the graph (as a shaded day).
    const holiday = holidayLayers.has(event.layerId);
    if (!holiday && categories.length && !categories.includes(event.categoryId)) return false;
    if (!holiday && statuses.length && !statuses.includes(event.status)) return false;
    if (!holiday && (hideCategories.includes(event.categoryId) || hideStatuses.includes(event.status))) return false;
    if (graphOnly && !holiday && !event.showInGraph) return false;
    if (blockingOnly && !event.blockedUnits) return false;
    // A block holds whoever sees it; otherwise an internal event is shown to its own units.
    if (!blockingOnly && !internalShown(event, user, data.units, query.get('internal') === '1')) return false;
    if (needle && !`${event.title}\n${event.description}`.toLowerCase().includes(needle)) return false;
    return true;
  });
}

export { EDITOR };
