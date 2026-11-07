// The site's data as files in the SharePoint folder, shared by everyone's browser.
//
// The data is kept in several files, so that people working on different parts of the
// organisation do not save into the same file:
//   calendar-settings.txt          users, units, categories, statuses, layers, site settings
//   calendar-events-<unit id>.txt  the events of a unit that has units beneath it, together with
//                                  those of its units that have none (and their change log)
//   calendar-layers.txt            the events of every layer (and their change log)
// The rest of the site sees one whole (`Data`); a save writes only the files whose part changed.
//
// With no server to put saves in order, each browser does it itself: read the latest files, make
// the change on top of them, save, then read back to make sure the change is really there. A save
// that turns out to have been overwritten by someone else's is simply made again on their version.
import type { CalendarEvent, Category, Change, ChangeRequest, DeletedEvent, Layer, SiteSettings, Status, Unit, User } from '../types';
import { DAY_MS, israelFileStamp } from '../dates.ts';
import { byId } from '../helpers.ts';
import { VERSION } from '../version.ts';
import { applyPalette } from '../palette.ts';
import { unitLevel } from '../units.ts';
import { ApiError, DEFAULT_STATUSES, UNKNOWN_OUTCOME } from './rules.ts';
import { type FileInfo, FolderStorage, StorageError } from './storage.ts';

export const SETTINGS_FILE = 'calendar-settings.txt';
export const LAYERS_FILE = 'calendar-layers.txt';
const EVENTS_PREFIX = 'calendar-events-';
/** The single data file of the versions before the data was split. */
export const LEGACY_FILE = 'calendar-data.txt';
/** A copy of the single data file, kept when it is split. */
export const LEGACY_COPY = 'calendar-data-before-split.txt';
const FORMAT = 2;
const MAX_ATTEMPTS = 12;
const KEPT_WRITES = 30;
/** Daily backups are kept for this many days, today included. */
const KEPT_BACKUPS = 30;
const DAILY_BACKUP = /^calendar-backup-(\d{4}-\d{2}-\d{2})\.txt$/;
/**
 * Copies of all the data kept before a risky action, before a restore and by hand ("גיבוי עכשיו"),
 * all recorded in the settings (`beforeRestore`): the newest this many are kept, together.
 */
export const KEPT_COPIES = 20;
/** Why an action was not made: the copy of the data that was to be kept before it could not be saved. */
export const COPY_FAILED = 'לא ניתן היה לשמור עותק ביטחון, הפעולה לא בוצעה. יש לנסות שוב.';
/** The label of the copy kept before a restore (and of such copies from before labels were kept). */
export const BEFORE_RESTORE = 'המצב שלפני שחזור';
const MANUAL_COPY = 'גיבוי ידני';
/** Change log entries kept in each events file, at most (a safety cap; see KEPT_CHANGES_MS). */
const KEPT_CHANGES = 3000;
/** Change log entries are kept this long. */
export const KEPT_CHANGES_MS = 90 * DAY_MS;
/** Decided requests are kept this long. */
const KEPT_REQUESTS_MS = 7 * DAY_MS;
/** Deleted events stay in the recycle bin this long. */
export const KEPT_DELETED_MS = 30 * DAY_MS;
/** Why nothing is saved from a page older than the version that last wrote the files. */
export const NEWER_VERSION = 'הועלתה גרסה חדשה – יש לרענן את העמוד. עד אז אפשר רק לצפות.';
export { UNKNOWN_OUTCOME };

/**
 * A save that was written, but the folder could not be reached to make sure it is there (see
 * Database.save): it may well have gone through.
 */
export class UnknownOutcomeError extends StorageError {
  constructor() {
    super(UNKNOWN_OUTCOME);
  }
}

/** How long a read may be reused before looking at the folder again. */
const FRESH_MS = 5000;

export type StoredUser = User & { passwordHash: string };

export interface Backup {
  name: string;
  /** ISO timestamp; only the day (YYYY-MM-DD) for a daily backup whose time could not be had. */
  savedAt: string;
  /**
   * A copy recorded in the settings (kept before a restore, before a risky action, or by hand),
   * rather than a daily backup found in the folder.
   */
  beforeRestore: boolean;
  /** What the copy was kept before, as shown in the list; absent in copies from before labels were kept (a restore's). */
  label?: string;
}

/** A backup as listed for an administrator. */
export type ListedBackup = Backup & { size: number };

/** All the data, as the rest of the site sees it. Also the layout of backups and of the old single file. */
export interface Data {
  format: number;
  /** Goes up with every save. */
  revision: number;
  /** Marks of the latest saves; a save looks for its own mark to know it survived. */
  writes: string[];
  events: CalendarEvent[];
  units: Unit[];
  categories: Category[];
  users: StoredUser[];
  /** The change log, oldest first. */
  changes: Change[];
  backups: Backup[];
  settings: SiteSettings;
  /** The statuses an event can have; empty in files from before the list could be edited. */
  statuses: Status[];
  layers: Layer[];
  /** Requests to change locked events, oldest first. */
  requests: ChangeRequest[];
  /** The recycle bin: deleted events, kept for a while (see KEPT_DELETED_MS). */
  deleted: DeletedEvent[];
}

/** What every file carries to keep saves from overwriting each other. */
interface Bookkeeping {
  format: number;
  revision: number;
  writes: string[];
  /** The version of the site that wrote the file; absent in files written before it was kept. */
  siteVersion?: string;
}

type SettingsContent = Pick<Data, 'users' | 'units' | 'categories' | 'statuses' | 'layers' | 'settings' | 'backups'> & {
  /** Every events file there is, so that one is read even after the unit it was named for changed. */
  eventFiles: string[];
};
type EventsContent = Pick<Data, 'events' | 'changes' | 'requests' | 'deleted'>;
type Content = SettingsContent | EventsContent;

export function emptyData(): Data {
  return {
    format: FORMAT,
    revision: 0,
    writes: [],
    events: [],
    units: [{ id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#7a38bf', order: 1, icon: '', internalDefault: false }],
    categories: [
      { id: 'C-EVENT', name: 'אירוע', color: '#1f6feb', edgesOnly: false, colorsDay: false },
      { id: 'C-TRAINING', name: 'הכשרה', color: '#2da44e', edgesOnly: true, colorsDay: false },
      { id: 'C-MEETING', name: 'ישיבה', color: '#bf8700', edgesOnly: false, colorsDay: false },
      { id: 'C-HOLIDAY', name: 'חג/מועד', color: '#d4a72c', edgesOnly: false, colorsDay: true },
    ],
    users: [],
    changes: [],
    backups: [],
    settings: { pinTopUnits: false, siteName: '', siteLogo: '' },
    statuses: structuredClone(DEFAULT_STATUSES),
    layers: [],
    requests: [],
    deleted: [],
  };
}

/**
 * Whether a file was written by a later version of the site than this page. A page left open from
 * before an upgrade knows nothing of what the new version added, and would drop it when saving.
 */
export function isNewerVersion(written: unknown, current = VERSION) {
  if (typeof written !== 'string') return false;
  const parts = (version: string) => version.split('.').map((part) => Number(part) || 0);
  const [a, b] = [parts(written), parts(current)];
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    if ((a[i] ?? 0) !== (b[i] ?? 0)) return (a[i] ?? 0) > (b[i] ?? 0);
  }
  return false;
}

function parse(text: string): any {
  try {
    return JSON.parse(text);
  } catch {
    // Typically SharePoint answering with a sign-in or error page instead of the file.
    throw new StorageError('קובץ הנתונים אינו קריא. ייתכן שפג תוקף החיבור ל-SharePoint; יש לרענן את העמוד.');
  }
}

/** A data file that is not in the expected shape: never taken for a network failure (`network` stays false). */
export class DamagedFileError extends StorageError {
  constructor() {
    super('קובץ הנתונים פגום. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.', 0, false);
  }
}

const damaged = () => new DamagedFileError();

/** Whether a failure is SharePoint not answering at all - the only kind passed by after a write. */
const unreachable = (error: unknown) => error instanceof StorageError && error.network && !(error instanceof DamagedFileError);

/** Whether a failure is SharePoint answering with a refusal (4xx/5xx, a locked file). */
const refusal = (error: unknown) => error instanceof StorageError && !error.network && error.status >= 400 && !(error instanceof DamagedFileError);

const fillEvent = (event: CalendarEvent): CalendarEvent => ({
  ...event, blockedUnits: event.blockedUnits ?? '', layerId: event.layerId ?? '', locked: event.locked === true,
});

/**
 * Fills in what later versions of the site added to the settings, for data saved by earlier ones.
 * The colours of layers and units are made to follow the fixed list (applyPalette) - the same way
 * on every page, so nothing is written until the settings file is saved anyway.
 */
function fillSettings<T extends Partial<SettingsContent>>(data: T) {
  const filled = fillSettingsFields(data);
  return { ...filled, ...applyPalette(filled.units, filled.layers) };
}

function fillSettingsFields<T extends Partial<SettingsContent>>(data: T) {
  const blank = emptyData();
  return {
    ...data,
    // The editor role was called "עורך יחידה" before "יחידה" was renamed to "מסגרת".
    users: (data.users ?? []).map((user) => (user.role === 'עורך יחידה' ? { ...user, role: 'עורך מסגרת' } : user)),
    categories: (data.categories ?? blank.categories).map((category) => ({
      ...category, edgesOnly: category.edgesOnly === true, colorsDay: category.colorsDay === true,
    })),
    units: fillUnits(data.units ?? blank.units),
    statuses: data.statuses?.length ? data.statuses : blank.statuses,
    settings: { ...blank.settings, ...data.settings },
    layers: (data.layers ?? []).map((layer) => ({ ...layer, icon: layer.icon ?? '' })),
    backups: data.backups ?? [],
  };
}

/**
 * Units as read: a unit from before "internal by default" was its own setting gets the level rule
 * (on the second level or deeper - yes; a top unit - no), written with the next save.
 */
function fillUnits(units: Unit[]): Unit[] {
  const unitsById = byId(units);
  return units.map((unit) => ({
    ...unit,
    icon: unit.icon ?? '',
    internalDefault: typeof unit.internalDefault === 'boolean' ? unit.internalDefault : unitLevel(unitsById, unit.id) >= 2,
  }));
}

/** The whole data as one file: a backup, or the single data file of earlier versions. */
export function decode(text: string): Data {
  const data = parse(text);
  if (!data || !Array.isArray(data.events) || !Array.isArray(data.users)) throw damaged();
  return {
    ...emptyData(),
    ...data,
    ...fillSettings(data),
    events: data.events.map(fillEvent),
    changes: data.changes ?? [],
    requests: data.requests ?? [],
    deleted: data.deleted ?? [],
  };
}

function decodeSettings(text: string): SettingsContent & Bookkeeping {
  const data = parse(text);
  if (!data || !Array.isArray(data.users) || !Array.isArray(data.eventFiles)) throw damaged();
  return { revision: 0, writes: [], ...data, ...fillSettings(data) };
}

function decodeEvents(text: string): EventsContent & Bookkeeping {
  const data = parse(text);
  if (!data || !Array.isArray(data.events)) throw damaged();
  return {
    revision: 0, writes: [], ...data,
    events: data.events.map(fillEvent), changes: data.changes ?? [], requests: data.requests ?? [], deleted: data.deleted ?? [],
  };
}

/** File names are made of unit ids; keep them to characters every library accepts. */
const safe = (id: string) => id.replace(/[^A-Za-z0-9_-]/g, '_') || 'none';

/**
 * The file an event is kept in - or a change log entry, which goes with its event. An event of a
 * layer is in the layers file. Any other is in the file of the nearest unit, its own or one above
 * it, that has units beneath it; a top unit with nothing beneath it has a file of its own.
 */
export function fileOf(item: { unitId: string; layerId?: string }, units: Unit[]) {
  if (item.layerId) return LAYERS_FILE;
  const unitsById = byId(units);
  const parents = new Set(units.map((unit) => unit.parentId));
  const seen = new Set<string>();
  for (let unit = unitsById.get(item.unitId); unit && !seen.has(unit.id); unit = unitsById.get(unit.parentId)) {
    seen.add(unit.id);
    if (parents.has(unit.id)) return `${EVENTS_PREFIX}${safe(unit.id)}.txt`;
  }
  return `${EVENTS_PREFIX}${safe(item.unitId)}.txt`;
}

/** The whole data, split into the content of each file. */
function split(data: Data, knownFiles: string[]): Map<string, Content> {
  const files = new Map<string, Content>();
  const eventFiles = new Set([...knownFiles, LAYERS_FILE, ...data.units.map((unit) => fileOf({ unitId: unit.id }, data.units))]);
  const parts = new Map<string, EventsContent>([...eventFiles].map((name) => [name, { events: [], changes: [], requests: [], deleted: [] }]));
  const partOf = (name: string) => {
    if (!parts.has(name)) {
      parts.set(name, { events: [], changes: [], requests: [], deleted: [] });
      eventFiles.add(name);
    }
    return parts.get(name)!;
  };
  // The change log and the recycle bin outlive the unit their event was in. Once the unit is gone,
  // they go to the file of the first top unit - not to a new file named for the deleted unit, which
  // nobody would save again (so nothing in it would ever be dropped), yet would be read every time.
  const unitIds = new Set(data.units.map((unit) => unit.id));
  const top = data.units.find((unit) => !unit.parentId) ?? data.units[0];
  const kept = (item: { unitId: string; layerId?: string }) =>
    item.layerId || unitIds.has(item.unitId) || !top ? fileOf(item, data.units) : fileOf({ unitId: top.id }, data.units);
  for (const event of data.events) partOf(fileOf(event, data.units)).events.push(event);
  for (const change of data.changes) partOf(kept(change)).changes.push(change);
  // A request goes with the event it is about, as the event was when asked about.
  for (const request of data.requests) partOf(fileOf(request, data.units)).requests.push(request);
  // A deleted event goes with the events of its unit, while the unit is there.
  for (const record of data.deleted) partOf(kept(record.event)).deleted.push(record);
  for (const part of parts.values()) part.changes = part.changes.slice(-KEPT_CHANGES);

  const { users, units, categories, statuses, layers, settings, backups } = data;
  files.set(SETTINGS_FILE, { users, units, categories, statuses, layers, settings, backups, eventFiles: [...eventFiles].sort() });
  for (const [name, part] of parts) files.set(name, part);
  return files;
}

/**
 * The files put together. The same event can be in two files for a moment - when it moved from
 * one to the other and the save was cut short between the two - and then its later version counts.
 * The next save that touches the older file leaves it out there.
 */
function assemble(settings: SettingsContent & Bookkeeping, parts: (EventsContent & Bookkeeping)[]): Data {
  const events = new Map<string, CalendarEvent>();
  for (const event of parts.flatMap((part) => part.events)) {
    const other = events.get(event.id);
    const newer = !other || event.version > other.version || (event.version === other.version && event.updatedAt > other.updatedAt);
    if (newer) events.set(event.id, event);
  }
  // The same deleted event can be in two files for a moment too (see above): the latest deletion counts.
  const deleted = new Map<string, DeletedEvent>();
  for (const record of parts.flatMap((part) => part.deleted)) {
    const other = deleted.get(record.event.id);
    if (!other || record.deletedAt > other.deletedAt) deleted.set(record.event.id, record);
  }
  const { eventFiles, revision, writes, format, siteVersion, ...rest } = settings;
  return {
    ...emptyData(),
    ...rest,
    format: FORMAT,
    revision: revision + parts.reduce((sum, part) => sum + part.revision, 0),
    writes: [...writes, ...parts.flatMap((part) => part.writes)],
    events: [...events.values()],
    changes: parts.flatMap((part) => part.changes).sort((a, b) => a.time.localeCompare(b.time)),
    requests: parts.flatMap((part) => part.requests).sort((a, b) => a.time.localeCompare(b.time)),
    deleted: [...deleted.values()].sort((a, b) => a.deletedAt.localeCompare(b.deletedAt)),
  };
}

/** A local date as YYYY-MM-DD, `back` days before today. */
const day = (back = 0) => {
  const now = new Date();
  const date = new Date(now.getFullYear(), now.getMonth(), now.getDate() - back);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
};
const today = () => day(0);
export const dailyBackupName = (date: string) => `calendar-backup-${date}.txt`;
/** The days whose daily backup is kept: today and the KEPT_BACKUPS - 1 days before it. */
const keptDays = () => Array.from({ length: KEPT_BACKUPS }, (_, back) => day(back));

const mark = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** What this browser's saves are doing, for the "saving…" sign and for reporting a failed one. */
export interface SaveState {
  /** Changes already shown on the page but not yet confirmed in the folder. */
  pending: number;
  /** Set once, when a change made in the background could not be saved; it is no longer shown. */
  failed?: string;
  /** With `failed`: what the change was about, as given when it was made - so it can be made again. */
  about?: unknown;
}

interface Pending {
  change: (draft: Data) => unknown;
  /** The marks its save attempts left in the files; once one is there, the change is part of them. */
  marks: string[];
}

/** One file as last read: its content (null when it does not exist) and its version mark. */
interface Loaded<T> {
  content: (T & Bookkeeping) | null;
  etag: string | null;
}

/**
 * What the folder holds. `split`: the files of this version. `legacy`: only the single data file of
 * an earlier version, which an administrator is asked to split. `empty`: nothing yet (first run).
 */
type Mode = 'split' | 'legacy' | 'empty';

interface Snapshot {
  mode: Mode;
  /** One of the files was written by a later version of the site than this page (see isNewerVersion). */
  newer: boolean;
  data: Data | null;
  settings: Loaded<SettingsContent> | null;
  parts: Map<string, Loaded<EventsContent>>;
}

export class Database {
  storage: FolderStorage;
  private cached: { snapshot: Snapshot; at: number } | null = null;
  /** The last version of each file read, so that a file is fetched again only when it changed. */
  private files = new Map<string, { etag: string; content: any }>();
  private listeners: (() => void)[] = [];
  private saveListeners: ((state: SaveState) => void)[] = [];
  private readListeners: ((ok: boolean) => void)[] = [];
  /** Whether the last look at the folder could read it (see onReadState). */
  private readOk = true;
  /** Saves from this browser are made one at a time. */
  private queue: Promise<unknown> = Promise.resolve();
  /** Changes made in the background, in order, until each is confirmed in the folder or fails. */
  private pending: Pending[] = [];
  /** The data as last read with the pending changes applied, kept while neither has changed. */
  private overlay: { base: Data | null; data: Data | null } | null = null;
  /** The day this browser last made sure that day's backup is in the folder (see backUp). */
  private backedUpOn = '';

  constructor(storage: FolderStorage) {
    this.storage = storage;
  }

  /** Called when the data turns out to have changed, by this browser or by someone else's. */
  onChange(listener: () => void) {
    this.listeners.push(listener);
  }

  /**
   * Called when reading the folder starts failing (false) - SharePoint not answering, or refusing -
   * and when it succeeds again (true). Not called for a read like the one before it.
   */
  onReadState(listener: (ok: boolean) => void) {
    this.readListeners.push(listener);
  }

  private announceRead(ok: boolean) {
    if (ok === this.readOk) return;
    this.readOk = ok;
    for (const listener of this.readListeners) listener(ok);
  }

  /** Called whenever a background save starts or ends. */
  onSaveState(listener: (state: SaveState) => void) {
    this.saveListeners.push(listener);
  }

  /** How many changes are still on their way to the folder. */
  get pendingCount() {
    return this.pending.length;
  }

  /** Whether the folder still has the single data file of an earlier version, waiting to be split. */
  async needsSplit() {
    return (await this.snapshot(false)).mode === 'legacy';
  }

  /** Whether a later version of the site has written to the files since this page was loaded. */
  async newerVersion() {
    return (await this.snapshot(false)).newer;
  }

  private announceSave(failed?: string, about?: unknown) {
    const state: SaveState = { pending: this.pending.length, ...(failed ? { failed, about } : {}) };
    for (const listener of this.saveListeners) listener(state);
  }

  /**
   * Reads one file, fetching it only if its version mark changed since it was last read. `listed`
   * holds the marks of all the files in the folder, when they could be had in one request.
   */
  private async readFile<T>(
    name: string, decodeFile: (text: string) => T & Bookkeeping, listed: Map<string, string> | null,
  ): Promise<Loaded<T>> {
    const known = this.files.get(name);
    if (listed) {
      const etag = listed.get(name);
      if (!etag) {
        this.files.delete(name);
        return { content: null, etag: null };
      }
      if (known && etag === known.etag) return { content: known.content, etag };
    } else if (known) {
      const etag = await this.storage.etag(name).catch(() => null);
      if (etag && etag === known.etag) return { content: known.content, etag };
    }
    const file = await this.storage.read(name);
    if (!file) {
      this.files.delete(name);
      return { content: null, etag: null };
    }
    const content = decodeFile(file.text);
    if (file.etag) this.files.set(name, { etag: file.etag, content });
    return { content, etag: file.etag };
  }

  /** Everything in the folder, as it is now; tells onReadState listeners whether it could be read. */
  private async load(): Promise<Snapshot> {
    try {
      const snapshot = await this.loadFiles();
      this.announceRead(true);
      return snapshot;
    } catch (error) {
      // Only a failure to reach or read the folder; not, say, a file that cannot be decoded.
      if (error instanceof StorageError) this.announceRead(false);
      throw error;
    }
  }

  private async loadFiles(): Promise<Snapshot> {
    // One request for the version marks of every file, where SharePoint allows it.
    const listed = await this.storage.etags().catch(() => null);
    // The events files named last time are looked at together with the settings, not after them.
    const known = this.cached?.snapshot.settings?.content?.eventFiles ?? [];
    const early = new Map(
      known.map((name) => {
        const read = this.readFile(name, decodeEvents, listed);
        // A file no longer named is not waited for; its failure must not go unnoticed as an error.
        read.catch(() => undefined);
        return [name, read];
      }),
    );
    const settings = await this.readFile(SETTINGS_FILE, decodeSettings, listed);
    let snapshot: Snapshot;
    if (settings.content) {
      const names = settings.content.eventFiles;
      const loaded = await Promise.all(names.map((name) => early.get(name) ?? this.readFile(name, decodeEvents, listed)));
      const parts = new Map(names.map((name, index) => [name, loaded[index]]));
      const data = assemble(
        settings.content,
        loaded.map((part) => part.content ?? { events: [], changes: [], requests: [], deleted: [], format: FORMAT, revision: 0, writes: [] }),
      );
      const newer = [settings, ...loaded].some((file) => isNewerVersion(file.content?.siteVersion));
      snapshot = { mode: 'split', newer, data, settings, parts };
    } else {
      const legacy = await this.storage.read(LEGACY_FILE);
      snapshot = {
        mode: legacy ? 'legacy' : 'empty', newer: false, data: legacy ? decode(legacy.text) : null, settings: null, parts: new Map(),
      };
    }
    const changed = this.cached && this.cached.snapshot.data?.writes.join() !== snapshot.data?.writes.join();
    this.cached = { snapshot, at: Date.now() };
    if (changed) for (const listener of this.listeners) listener();
    return snapshot;
  }

  private async snapshot(fresh: boolean): Promise<Snapshot> {
    if (!fresh && this.cached && Date.now() - this.cached.at < FRESH_MS) return this.cached.snapshot;
    return this.load();
  }

  /** The data as read from the folder, with this browser's not-yet-saved changes on top. */
  private withPending(base: Data | null): Data | null {
    if (!this.pending.length) return base;
    if (this.overlay?.base === base) return this.overlay.data;
    let data = base;
    for (const { change, marks } of this.pending) {
      if (marks.some((mark) => base?.writes.includes(mark))) continue;
      // Each change on its own copy: one that no longer applies (say, its event was deleted by
      // someone else meanwhile) is left out without leaving half of it behind.
      const draft = structuredClone(data ?? emptyData());
      try {
        change(draft);
        data = draft;
      } catch {
        // Its own save will fail too, and say so.
      }
    }
    this.overlay = { base, data };
    return data;
  }

  /** The current data, for reading. Null when the folder has no data yet (first run). */
  async read(fresh = false): Promise<Data | null> {
    return this.withPending((await this.snapshot(fresh)).data);
  }

  /**
   * Like `mutate`, but does not wait for the folder: `change` is tried at once on the data as this
   * browser sees it - so anything it refuses is refused right away - and from then on the page
   * shows the change while it is being saved. The save itself is exactly the one `mutate` makes,
   * with all its care against overwriting others. If it fails in the end, the change disappears
   * from the page and `onSaveState` listeners hear why, prefixed with `label`.
   *
   * `change` must give the same outcome every time it runs (ids and times chosen outside it),
   * since it runs once now and again on the latest data when saved.
   */
  async mutateInBackground<T>(label: string, change: (draft: Data) => T, about?: unknown): Promise<T> {
    // A quick look at the files' version marks first (a file is fetched only if it changed), so
    // that a change already outdated is refused now rather than later.
    const current = await this.read(true);
    this.assertCanSave(await this.snapshot(false));
    const draft = structuredClone(current ?? emptyData());
    const result = change(draft);

    const entry: Pending = { change, marks: [] };
    this.pending.push(entry);
    this.overlay = null;
    this.announceSave();

    const run = this.queue.then(() => this.save(change, entry.marks));
    this.queue = run.catch(() => undefined);
    run.then(
      () => this.settle(entry),
      (error) => {
        // A save that may have gone through is not said to have failed: its message stands alone.
        const failed = error instanceof UnknownOutcomeError ? error.message : `${label}: ${error instanceof Error ? error.message : String(error)}`;
        this.settle(entry, failed, about);
        // The page still shows the change; have it look again.
        for (const listener of this.listeners) listener();
      },
    );
    return result;
  }

  /** Resolves once every save started so far (in the background or not) has ended, one way or the other. */
  async settled() {
    do await this.queue;
    while (this.pending.length);
  }

  private settle(entry: Pending, failed?: string, about?: unknown) {
    this.pending = this.pending.filter((other) => other !== entry);
    this.overlay = null;
    this.announceSave(failed, about);
  }

  /** Looks at the folder again; listeners hear about it if someone else saved. */
  async refresh() {
    await this.load().catch(() => null);
  }

  /**
   * Makes a change: `change(draft)` edits a copy of the latest data, and may throw to refuse.
   * Resolves with what `change` returned, once the change is confirmed to be in the folder.
   *
   * A change that touches several files can be cut short between them, and is then made again on
   * the latest data - so it must come out the same when part of it is already there (ids and
   * times chosen outside it; finding its own work already done counts as done).
   */
  mutate<T>(change: (draft: Data) => T | Promise<T>): Promise<T> {
    const run = this.queue.then(() => this.save(change));
    this.queue = run.catch(() => undefined);
    return run;
  }

  // Until an administrator splits the single file of an earlier version, nothing is saved: a save
  // into the new files would be missed by anyone still on the earlier version, and the other way round.
  // Nor from a page older than the version that last wrote the files: it would drop what it does not know.
  private assertCanSave(snapshot: Snapshot) {
    if (snapshot.mode === 'legacy') {
      throw new StorageError('האתר עודכן, ומנהל מערכת צריך לפתוח אותו ולאשר את עדכון קובצי הנתונים. עד אז אפשר רק לצפות.', 409);
    }
    if (snapshot.newer) throw new StorageError(NEWER_VERSION, 409);
  }

  /** `marks` collects the mark of each attempt, for `withPending`. */
  private async save<T>(change: (draft: Data) => T | Promise<T>, marks: string[] = []): Promise<T> {
    // Does this SharePoint refuse a save based on an old version? Then nobody can overwrite anybody.
    // Otherwise the steps marked (*) below guard against it.
    const strict = await this.storage.refusesStaleSaves();
    // Once a file of this save was written (or may have been: a write that got no answer), a
    // failure of the folder no longer means the save failed. Not answering at all: not confirmed
    // yet - looked at again, and should the attempts run out, said to be unknown
    // (UnknownOutcomeError). A refusal (4xx/5xx, a locked file): unknown at once. A damaged or
    // unreadable file fails as before. Before any write, a failure fails the save at once.
    let wrote = false;
    /** Whether `error`, met after a write, means "look again"; throws when the save is to stop. */
    const lookAgain = (error: unknown): true => {
      if (!wrote) throw error;
      if (unreachable(error)) return true;
      if (refusal(error)) throw new UnknownOutcomeError();
      throw error;
    };

    attempts: for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
      if (attempt > 1) {
        // Someone else's save got in the way (or the folder could not be reached): wait a moment
        // (not the same moment as they do) and make the change again on top of theirs.
        await pause(100 * attempt + Math.random() * 400);
      }
      let snapshot: Snapshot;
      try {
        snapshot = await this.load();
      } catch (error) {
        if (lookAgain(error)) continue attempts;
        throw error;
      }
      this.assertCanSave(snapshot);
      const before = snapshot.data;
      const draft: Data = structuredClone(before ?? emptyData());
      const result = await change(draft);

      const mine = mark();
      marks.push(mine);
      if (before) {
        try {
          await this.backUp(before);
        } catch (error) {
          if (lookAgain(error)) continue attempts;
        }
      }

      // Only the files whose part changed are written.
      const loaded = (name: string): Loaded<Content> =>
        name === SETTINGS_FILE ? (snapshot.settings ?? { content: null, etag: null }) : (snapshot.parts.get(name) ?? { content: null, etag: null });
      const known = snapshot.settings?.content?.eventFiles ?? [];
      const changed = [...split(draft, known)].filter(([name, content]) => !sameContent(content, loaded(name).content));
      if (!changed.length) return result;

      // The settings last: a new events file is then in place before the list that names it.
      changed.sort(([a], [b]) => Number(a === SETTINGS_FILE) - Number(b === SETTINGS_FILE));
      const started = Date.now();
      for (const [name, content] of changed) {
        const { content: old, etag } = loaded(name);
        const file = {
          ...withoutOld(content),
          format: FORMAT,
          siteVersion: VERSION,
          revision: (old?.revision ?? 0) + 1,
          writes: [...(old?.writes ?? []), mine].slice(-KEPT_WRITES),
        };
        let outcome: 'ok' | 'conflict' | 'changed';
        try {
          // (*) A last cheap look: if the file changed while the change was being made, start over.
          if (!strict && etag && (await this.storage.etag(name)) !== etag) outcome = 'changed';
          else outcome = await this.storage.write(name, JSON.stringify(file), etag);
        } catch (error) {
          // A write that got no answer may well have gone through.
          if (unreachable(error)) wrote = true;
          if (lookAgain(error)) continue attempts;
          throw error;
        }
        if (outcome !== 'ok') continue attempts;
        wrote = true;
      }

      // (*) Let anyone who was saving at the same moment finish, so that the check below sees it.
      if (!strict) await pause(Math.max(400, (Date.now() - started) * 2));

      // Is the change really there, in every file it went to? If a save by someone else replaced
      // one of them, make it again (on top of what did get through).
      for (const [name] of changed) {
        let after: Awaited<ReturnType<FolderStorage['read']>>;
        try {
          after = await this.storage.read(name);
        } catch (error) {
          // No answer at all: not confirmed yet, looked at again as when the file is missing.
          if (lookAgain(error)) continue attempts;
          throw error;
        }
        if (!after) continue attempts;
        const content = name === SETTINGS_FILE ? decodeSettings(after.text) : decodeEvents(after.text);
        if (after.etag) this.files.set(name, { etag: after.etag, content });
        if (!content.writes.includes(mine)) continue attempts;
      }
      // Read what is now there (only version marks are fetched for the files just checked). The save
      // is confirmed already: should the folder not answer now, the next look will catch up.
      await this.load().catch(() => undefined);
      return result;
    }
    if (wrote) throw new UnknownOutcomeError();
    throw new StorageError('השמירה לא הצליחה כי אחרים שומרים באותו רגע. יש לנסות שוב.');
  }

  // Before the first save of each day, all the data as it was is kept under a dated name. Whether
  // the day's backup is there already is told by the file itself - not recorded in the settings,
  // which would make the day's first save write the settings file too. Looked at once a day by
  // each browser. Two browsers making the day's first save at the same moment may both write it.
  // When it cannot be told whether the file is there, nothing is written (an existing backup must
  // never be overwritten with later data), and the next save looks again.
  private async backUp(before: Data) {
    const date = today();
    if (this.backedUpOn === date) return;
    const name = dailyBackupName(date);
    const there = await this.storage.exists(name).catch(() => null);
    if (there === null) return;
    if (!there) {
      await this.storage.write(name, JSON.stringify(before));
      await this.removeOldBackups();
    }
    this.backedUpOn = date;
  }

  /**
   * Daily backups past the newest KEPT_BACKUPS (by the date in their name) are deleted, but only
   * those SharePoint itself last saved more than KEPT_BACKUPS days ago - by its own clock, taken
   * from the newest file in the folder (the backup just written), not by this computer's, which may
   * be wrong. Only where the folder can be listed.
   */
  private async removeOldBackups() {
    const files = await this.storage.list().catch(() => null);
    if (!files) return;
    const times = files.map((file) => Date.parse(file.modified)).filter((time) => !Number.isNaN(time));
    if (!times.length) return;
    const before = Math.max(...times) - KEPT_BACKUPS * DAY_MS;
    const daily = files.filter((file) => DAILY_BACKUP.test(file.name)).sort((a, b) => b.name.localeCompare(a.name));
    for (const file of daily.slice(KEPT_BACKUPS)) {
      const saved = Date.parse(file.modified);
      if (!Number.isNaN(saved) && saved < before) this.storage.remove(file.name).catch(() => undefined);
    }
  }

  /**
   * The backups an administrator can restore, newest first: the daily backups found in the folder,
   * and the copies kept before a restore or a risky action, or by hand (recorded in the settings). Without REST the folder
   * cannot be listed, so the name of each of the last KEPT_BACKUPS days is asked about.
   */
  async listBackups(): Promise<ListedBackup[]> {
    const data = await this.read(true);
    const found: ListedBackup[] = (data?.backups ?? []).filter((backup) => backup.beforeRestore).map((backup) => ({ ...backup, label: backup.label ?? BEFORE_RESTORE, size: 0 }));
    const listed = await this.storage.list().catch(() => null);
    let daily: (FileInfo | null)[];
    if (listed) {
      daily = listed.filter((file) => DAILY_BACKUP.test(file.name));
    } else {
      // Most of these days have no backup: the "not found" answers are summed up in one line.
      daily = await Promise.all(keptDays().map((date) => this.storage.info(dailyBackupName(date), true).catch(() => null)));
      this.storage.remark(`daily backups looked for by name: ${daily.filter(Boolean).length} of ${daily.length} found`);
    }
    for (const file of daily) {
      if (!file) continue;
      found.push({ name: file.name, savedAt: file.modified || file.name.match(DAILY_BACKUP)![1], beforeRestore: false, size: file.size });
    }
    return found.sort((a, b) => b.savedAt.localeCompare(a.savedAt));
  }

  /** Whether `name` is a backup that can be restored: a copy recorded in the settings, or a daily backup in the folder. */
  async hasBackup(name: string) {
    const data = await this.read(true);
    if (data?.backups.some((backup) => backup.beforeRestore && backup.name === name)) return true;
    return DAILY_BACKUP.test(name) && (await this.storage.exists(name).catch(() => null)) === true;
  }

  /**
   * Makes a change like `mutate`, but first keeps a copy of all the data as it was, recorded in the
   * settings among the backups - when `labelFor` gives the copy a label (it is told the data before
   * the change and what the change returned; null: the change does nothing worth a copy, so none is
   * kept). If the copy cannot be saved, nothing is changed (COPY_FAILED). The newest KEPT_COPIES
   * copies are kept; the files of older ones are deleted once the change is saved (only where the
   * folder can be reached by REST - otherwise they leave the list but stay in the folder).
   *
   * The copy's name and time are chosen once. A save made again after it was cut short writes the
   * copy only if this change has not written it yet (it must stay the data as it was before), and
   * records it if it is not recorded yet - but always makes the change itself again.
   */
  async mutateWithCopy<T>(
    labelFor: (before: Data, result: T) => string | null,
    change: (draft: Data) => T | Promise<T>,
    prefix = 'calendar-copy',
  ): Promise<T> {
    const name = `${prefix}-${israelFileStamp(new Date())}-${Math.random().toString(36).slice(2, 6)}.txt`;
    const savedAt = new Date().toISOString();
    /** Set once the copy is written. */
    let label: string | null = null;
    /** Copies taken off the list by an attempt of this change, whose files are to go. */
    const dropped = new Set<string>();
    let result: T;
    try {
      result = await this.mutate(async (draft) => {
        const before = structuredClone(draft);
        const result = await change(draft);
        if (draft.backups.some((backup) => backup.name === name)) return result;
        if (label === null) {
          const wanted = labelFor(before, result);
          if (wanted === null) return result;
          let outcome: 'ok' | 'conflict' | null = null;
          try {
            outcome = await this.storage.write(name, JSON.stringify(before));
          } catch {
            // Any failure: the action waits until a copy can be kept.
          }
          if (outcome !== 'ok') throw new ApiError(503, COPY_FAILED);
          label = wanted;
        }
        draft.backups = [...draft.backups, { name, savedAt, beforeRestore: true, label }];
        const copies = draft.backups.filter((backup) => backup.beforeRestore).sort((a, b) => b.savedAt.localeCompare(a.savedAt));
        const old = new Set(copies.slice(KEPT_COPIES).map((backup) => backup.name));
        for (const gone of old) dropped.add(gone);
        draft.backups = draft.backups.filter((backup) => !old.has(backup.name));
        return result;
      });
    } catch (error) {
      // The copy was written but the change failed: its file is not left behind, unless the save
      // may have gone through after all, or the copy is listed (best effort; any doubt keeps it).
      if (label !== null && !(error instanceof UnknownOutcomeError)) {
        const listed = (await this.read(true).catch(() => undefined))?.backups.some((backup) => backup.name === name);
        if (listed === false) await this.storage.remove(name).catch(() => undefined);
      }
      throw error;
    }
    if (dropped.size) {
      const kept = new Set(((await this.read().catch(() => null))?.backups ?? []).map((backup) => backup.name));
      for (const gone of dropped) {
        if (!kept.has(gone)) await this.storage.remove(gone).catch(() => undefined);
      }
    }
    return result;
  }

  /** "גיבוי עכשיו": a copy of all the data, kept like the copies before a risky action. */
  backUpNow(check: (draft: Data) => void) {
    return this.mutateWithCopy(() => MANUAL_COPY, (draft) => {
      check(draft);
    });
  }

  /**
   * Brings back events, units, categories, statuses and layers from a backup. Users, the change log,
   * requests and the recycle bin stay; so does any unit a user belongs to, with the units above it.
   * The data as it was is kept first (see mutateWithCopy), so that the restore can be undone.
   */
  async restore(name: string) {
    const file = await this.storage.read(name);
    if (!file) throw new StorageError('קובץ הגיבוי לא נמצא בתיקייה.', 404);
    const saved = decode(file.text);
    // Made again in full when its save is cut short - even once the copy is recorded.
    await this.mutateWithCopy(() => BEFORE_RESTORE, (draft) => {
      draft.events = saved.events;
      // The users stay as they are, and an editor must belong to an existing unit: a unit missing
      // from the backup that someone belongs to is kept, together with the units above it.
      const units = [...saved.units];
      const have = new Set(units.map((unit) => unit.id));
      const current = new Map(draft.units.map((unit) => [unit.id, unit]));
      for (const user of draft.users) {
        for (let unit = current.get(user.unitId); unit && !have.has(unit.id); unit = current.get(unit.parentId)) {
          units.push(unit);
          have.add(unit.id);
        }
      }
      draft.units = units;
      draft.categories = saved.categories;
      draft.statuses = saved.statuses;
      draft.layers = saved.layers;
    }, 'calendar-before-restore');
  }

  /**
   * Splits the single data file of an earlier version into this version's files. The single file
   * is kept as it was under another name, and is then replaced by a short note, so that a page
   * still open on the earlier version stops saving into it instead of saving where nobody looks.
   */
  async splitLegacy() {
    await this.queue;
    const legacy = await this.storage.read(LEGACY_FILE);
    if (!legacy || (await this.storage.read(SETTINGS_FILE))) return;
    const data = decode(legacy.text);
    await this.storage.write(LEGACY_COPY, legacy.text);
    const mine = mark();
    const files = [...split(data, [])].sort(([a], [b]) => Number(a === SETTINGS_FILE) - Number(b === SETTINGS_FILE));
    for (const [name, content] of files) {
      if ('events' in content && isEmpty(content)) continue;
      await this.storage.write(name, JSON.stringify({ ...content, format: FORMAT, revision: 1, writes: [mine], siteVersion: VERSION }));
    }
    await this.storage.write(LEGACY_FILE, JSON.stringify({ movedTo: SETTINGS_FILE, note: 'הנתונים פוצלו לכמה קבצים. יש לרענן את האתר.' }));
    this.files.clear();
    await this.load();
  }
}

const isEmpty = (content: EventsContent) =>
  !content.events.length && !content.changes.length && !content.requests.length && !content.deleted.length;

/** Whether a file's part is the same as what was read (a missing events file equals an empty one). */
function sameContent(content: Content, old: (Content & Bookkeeping) | null) {
  if (!old) return 'events' in content && isEmpty(content);
  const { format, revision, writes, siteVersion, ...rest } = old;
  return JSON.stringify(content) === JSON.stringify(rest);
}

/**
 * A file being written anyway sheds the requests decided more than a week ago, the deleted events
 * past their time in the recycle bin, and the change log entries older than KEPT_CHANGES_MS; the
 * settings file sheds the daily backups recorded by earlier versions. (Only then: a file nobody
 * saves to is not rewritten just to drop old ones.)
 */
function withoutOld(content: Content): Content {
  // Daily backups were recorded in the settings by earlier versions; they are found in the folder now.
  if (!('requests' in content)) return { ...content, backups: content.backups.filter((backup) => backup.beforeRestore) };
  const since = Date.now() - KEPT_REQUESTS_MS;
  const binSince = Date.now() - KEPT_DELETED_MS;
  const changesSince = new Date(Date.now() - KEPT_CHANGES_MS).toISOString();
  return {
    ...content,
    changes: content.changes.filter((change) => change.time > changesSince),
    requests: content.requests.filter((request) => request.status === 'ממתינה' || Date.parse(request.decidedAt) > since),
    deleted: content.deleted.filter((record) => Date.parse(record.deletedAt) > binSince),
  };
}
