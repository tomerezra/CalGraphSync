// The site's data as one file in the SharePoint folder, shared by everyone's browser.
//
// With no server to put saves in order, each browser does it itself: read the latest file, make
// the change on top of it, save, then read back to make sure the change is really there. A save
// that turns out to have been overwritten by someone else's is simply made again on their version.
import type { CalendarEvent, Category, Change, SiteSettings, Status, Unit, User } from '../types';
import { DEFAULT_STATUSES } from './rules.ts';
import { FolderStorage, StorageError } from './storage.ts';

export const DATA_FILE = 'calendar-data.txt';
const FORMAT = 1;
const MAX_ATTEMPTS = 12;
const KEPT_WRITES = 30;
const KEPT_BACKUPS = 30;
/** How long a read may be reused before looking at the folder again. */
const FRESH_MS = 5000;

export type StoredUser = User & { passwordHash: string };

export interface Backup {
  name: string;
  /** ISO timestamp */
  savedAt: string;
  beforeRestore: boolean;
}

export interface Data {
  format: number;
  /** Goes up by one with every save. */
  revision: number;
  /** Marks of the latest saves, newest last; a save looks for its own mark to know it survived. */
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
}

export function emptyData(): Data {
  return {
    format: FORMAT,
    revision: 0,
    writes: [],
    events: [],
    units: [{ id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#1f6feb', order: 1, icon: '' }],
    categories: [
      { id: 'C-EVENT', name: 'אירוע', color: '#1f6feb', edgesOnly: false, colorsDay: false },
      { id: 'C-TRAINING', name: 'הכשרה', color: '#2da44e', edgesOnly: true, colorsDay: false },
      { id: 'C-MEETING', name: 'ישיבה', color: '#bf8700', edgesOnly: false, colorsDay: false },
      { id: 'C-HOLIDAY', name: 'חג/מועד', color: '#d4a72c', edgesOnly: false, colorsDay: true },
    ],
    users: [],
    changes: [],
    backups: [],
    settings: { pinTopUnits: false },
    statuses: structuredClone(DEFAULT_STATUSES),
  };
}

function decode(text: string): Data {
  let data: Data;
  try {
    data = JSON.parse(text);
  } catch {
    // Typically SharePoint answering with a sign-in or error page instead of the file.
    throw new StorageError('קובץ הנתונים אינו קריא. ייתכן שפג תוקף החיבור ל-SharePoint; יש לרענן את העמוד.');
  }
  if (!data || !Array.isArray(data.events) || !Array.isArray(data.users)) {
    throw new StorageError('קובץ הנתונים פגום. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.');
  }
  // Fields added in later versions of the site are filled in for older files.
  const blank = emptyData();
  return {
    ...blank,
    ...data,
    events: data.events.map((event) => ({ ...event, blockedUnits: event.blockedUnits ?? '' })),
    // The editor role was called "עורך יחידה" before "יחידה" was renamed to "מסגרת".
    users: data.users.map((user) => (user.role === 'עורך יחידה' ? { ...user, role: 'עורך מסגרת' } : user)),
    categories: (data.categories ?? blank.categories).map((category) => ({
      ...category, edgesOnly: category.edgesOnly === true, colorsDay: category.colorsDay === true,
    })),
    units: (data.units ?? blank.units).map((unit) => ({ ...unit, icon: unit.icon ?? '' })),
    statuses: data.statuses?.length ? data.statuses : blank.statuses,
    settings: { ...blank.settings, ...data.settings },
  };
}

const today = () => {
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
};

const mark = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

export class Database {
  storage: FolderStorage;
  private cached: { data: Data | null; etag: string | null; at: number } | null = null;
  private listeners: (() => void)[] = [];
  /** Saves from this browser are made one at a time. */
  private queue: Promise<unknown> = Promise.resolve();

  constructor(storage: FolderStorage) {
    this.storage = storage;
  }

  /** Called when the data turns out to have changed, by this browser or by someone else's. */
  onChange(listener: () => void) {
    this.listeners.push(listener);
  }

  private async load(): Promise<{ data: Data | null; etag: string | null }> {
    const file = await this.storage.read(DATA_FILE);
    if (!file) {
      this.cached = { data: null, etag: null, at: Date.now() };
      return { data: null, etag: null };
    }
    const data = decode(file.text);
    const changed = this.cached && this.cached.data?.revision !== data.revision;
    this.cached = { data, etag: file.etag, at: Date.now() };
    if (changed) for (const listener of this.listeners) listener();
    return { data, etag: file.etag };
  }

  /** The current data, for reading. Null when the folder has no data file yet (first run). */
  async read(fresh = false): Promise<Data | null> {
    if (!fresh && this.cached && Date.now() - this.cached.at < FRESH_MS) return this.cached.data;
    // The file can be large; fetch it again only if its version mark says it changed.
    if (this.cached?.data && this.cached.etag) {
      const etag = await this.storage.etag(DATA_FILE).catch(() => null);
      if (etag === this.cached.etag) {
        this.cached.at = Date.now();
        return this.cached.data;
      }
    }
    return (await this.load()).data;
  }

  /** Looks at the folder again; listeners hear about it if someone else saved. */
  async refresh() {
    await this.load().catch(() => null);
  }

  /**
   * Makes a change: `change(draft)` edits a copy of the latest data, and may throw to refuse.
   * Resolves with what `change` returned, once the change is confirmed to be in the folder.
   */
  mutate<T>(change: (draft: Data) => T | Promise<T>): Promise<T> {
    const run = this.queue.then(() => this.save(change));
    this.queue = run.catch(() => undefined);
    return run;
  }

  private async save<T>(change: (draft: Data) => T | Promise<T>): Promise<T> {
    // Does this SharePoint refuse a save based on an old version? Then nobody can overwrite anybody.
    // Otherwise the steps marked (*) below guard against it.
    const strict = await this.storage.refusesStaleSaves();

    for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
      if (attempt > 1) {
        // Someone else's save got in the way: wait a moment (not the same moment as they do) and
        // make the change again on top of theirs.
        await pause(100 * attempt + Math.random() * 400);
      }
      const { data, etag } = await this.load();
      const draft: Data = structuredClone(data ?? emptyData());
      const result = await change(draft);

      const mine = mark();
      draft.format = FORMAT;
      draft.revision += 1;
      draft.writes = [...draft.writes, mine].slice(-KEPT_WRITES);
      if (data) await this.backUp(data, draft);

      // (*) A last cheap look: if the file changed while the change was being made, start over.
      if (!strict && etag && (await this.storage.etag(DATA_FILE)) !== etag) continue;

      const started = Date.now();
      const outcome = await this.storage.write(DATA_FILE, JSON.stringify(draft), etag);
      if (outcome !== 'ok') continue;

      // (*) Let anyone who was saving at the same moment finish, so that the check below sees it.
      if (!strict) await pause(Math.max(400, (Date.now() - started) * 2));

      // Is the change really there? If a save by someone else replaced it, make it again.
      const after = await this.load();
      if (after.data?.writes.includes(mine)) return result;
    }
    throw new StorageError('השמירה לא הצליחה כי אחרים שומרים באותו רגע. יש לנסות שוב.');
  }

  // Before the first save of each day, the file as it was is kept under a dated name.
  private async backUp(before: Data, draft: Data) {
    const name = `calendar-backup-${today()}.txt`;
    if (draft.backups.some((backup) => backup.name === name)) return;
    await this.storage.write(name, JSON.stringify(before));
    draft.backups = [...draft.backups, { name, savedAt: new Date().toISOString(), beforeRestore: false }];

    const daily = draft.backups.filter((backup) => !backup.beforeRestore);
    for (const old of daily.slice(0, Math.max(0, daily.length - KEPT_BACKUPS))) {
      draft.backups = draft.backups.filter((backup) => backup.name !== old.name);
      this.storage.remove(old.name).catch(() => undefined);
    }
  }

  /** Brings back events, units and categories from a backup. Users and the change log stay. */
  async restore(name: string) {
    const file = await this.storage.read(name);
    if (!file) throw new StorageError('קובץ הגיבוי לא נמצא בתיקייה.', 404);
    const saved = decode(file.text);
    await this.mutate(async (draft) => {
      const stamp = new Date().toISOString().slice(0, 19).replace(/:/g, '-');
      const undo = `calendar-before-restore-${stamp}.txt`;
      await this.storage.write(undo, JSON.stringify(draft));
      draft.backups = [...draft.backups, { name: undo, savedAt: new Date().toISOString(), beforeRestore: true }];
      draft.events = saved.events;
      draft.units = saved.units;
      draft.categories = saved.categories;
    });
  }
}
