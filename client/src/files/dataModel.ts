// The shape of the site's data (see database.ts): the files it is kept in, how long things are kept,
// and the whole data as the rest of the site sees it.
import type { CalendarEvent, Category, Change, ChangeRequest, DeletedEvent, Layer, Location, SiteSettings, Space, Status, Stay, Unit, User } from '../types';
import { DAY_MS } from '../dates.ts';
import { VERSION } from '../version.ts';
import { DEFAULT_STATUSES } from './rules.ts';

export const SETTINGS_FILE = 'calendar-settings.txt';
export const LAYERS_FILE = 'calendar-layers.txt';
export const EVENTS_PREFIX = 'calendar-events-';
/** SharePoint version, "תעסוקה": the stays of every plan (see Stay). Not written until there is one. */
export const SPACES_FILE = 'calendar-spaces.txt';
/** The single data file of the versions before the data was split. */
export const LEGACY_FILE = 'calendar-data.txt';
/** A copy of the single data file, kept when it is split. */
export const LEGACY_COPY = 'calendar-data-before-split.txt';
export const FORMAT = 2;
/**
 * Copies of all the data kept before a risky action, before a restore and by hand ("גיבוי עכשיו"),
 * all recorded in the settings (`beforeRestore`): the newest this many are kept, together.
 */
export const KEPT_COPIES = 20;
/** Why an action was not made: the copy of the data that was to be kept before it could not be saved. */
export const COPY_FAILED = 'לא ניתן היה לשמור עותק ביטחון, הפעולה לא בוצעה. יש לנסות שוב.';
/** The label of the copy kept before a restore (and of such copies from before labels were kept). */
export const BEFORE_RESTORE = 'המצב שלפני שחזור';
export const MANUAL_COPY = 'גיבוי ידני';
/** Change log entries kept in each events file, at most (a safety cap; see KEPT_CHANGES_MS). */
export const KEPT_CHANGES = 3000;
/** Change log entries are kept this long. */
export const KEPT_CHANGES_MS = 90 * DAY_MS;
/** Decided requests are kept this long. */
export const KEPT_REQUESTS_MS = 7 * DAY_MS;
/** Deleted events stay in the recycle bin this long. */
export const KEPT_DELETED_MS = 30 * DAY_MS;
/** Why nothing is saved from a page older than the version that last wrote the files. */
export const NEWER_VERSION = 'הועלתה גרסה חדשה – יש לרענן את העמוד. עד אז אפשר רק לצפות.';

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
  /**
   * The events files that were damaged when the copy was kept (see Database.mutateWithCopy): the
   * copy lacks their events. Absent when nothing was missing.
   */
  partial?: string[];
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
  /** The places events can be booked at (see Location); empty in files from before it existed. */
  locations: Location[];
  /** "תעסוקה": the spaces (see Space); empty in files from before it existed. */
  spaces: Space[];
  /** "תעסוקה": the stays of every plan (see Stay), kept in SPACES_FILE; empty in files from before it existed. */
  stays: Stay[];
  /** Requests to change locked events, oldest first. */
  requests: ChangeRequest[];
  /** The recycle bin: deleted events, kept for a while (see KEPT_DELETED_MS). */
  deleted: DeletedEvent[];
}

/** What every file carries to keep saves from overwriting each other. */
export interface Bookkeeping {
  format: number;
  revision: number;
  writes: string[];
  /** The version of the site that wrote the file; absent in files written before it was kept. */
  siteVersion?: string;
}

export type SettingsContent = Pick<Data, 'users' | 'units' | 'categories' | 'statuses' | 'layers' | 'settings' | 'backups'> & {
  /** The places of the list; absent when there are none (see placesOf in dataFiles.ts), and in older files. */
  locations?: Data['locations'];
  /** The spaces of "תעסוקה"; absent when there are none (see spacesOf in dataFiles.ts), and in older files. */
  spaces?: Data['spaces'];
  /** Every events file there is, so that one is read even after the unit it was named for changed. */
  eventFiles: string[];
};
export type EventsContent = Pick<Data, 'events' | 'changes' | 'requests' | 'deleted'>;
/** What SPACES_FILE holds. */
export type SpacesContent = Pick<Data, 'stays'>;
export type Content = SettingsContent | EventsContent | SpacesContent;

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
    settings: { siteName: '', siteLogo: '' },
    statuses: structuredClone(DEFAULT_STATUSES),
    layers: [],
    locations: [],
    spaces: [],
    stays: [],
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
