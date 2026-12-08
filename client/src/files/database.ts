// The site's data as files in the SharePoint folder, shared by everyone's browser.
//
// The data is kept in several files, so that people working on different parts of the
// organisation do not save into the same file:
//   calendar-settings.txt          users, units, categories, statuses, layers, places, site settings
//   calendar-events-<unit id>.txt  the events of a unit that has units beneath it, together with
//                                  those of its units that have none (and their change log)
//   calendar-layers.txt            the events of every layer (and their change log)
//   calendar-spaces.txt            "תעסוקה": the stays of every plan (written once there is one)
// The rest of the site sees one whole (`Data`); a save writes only the files whose part changed.
//
// With no server to put saves in order, each browser does it itself: read the latest files, make
// the change on top of them, save, then read back to make sure the change is really there. A save
// that turns out to have been overwritten by someone else's is simply made again on their version.
import { DAY_MS, israelFileStamp, toIsoDate } from '../dates.ts';
import { VERSION } from '../version.ts';
import {
  ADMIN, ApiError, DAMAGED_ACTION, DAMAGED_ACTION_EDITOR, DamagedSaveError, OVERWRITTEN, PARTIAL_COPY, PARTIAL_SPACES_COPY, REPAIR_EMPTY, REPAIR_NOT_DAMAGED,
  REPAIR_PARTIAL, SpacesDamagedError, UNKNOWN_OUTCOME,
} from './rules.ts';
import { type FileInfo, FolderStorage, SignedOutError, StorageError } from './storage.ts';
import {
  BEFORE_RESTORE, type Content, COPY_FAILED, type Data, EVENTS_PREFIX, type EventsContent, FORMAT, LAYERS_FILE, KEPT_COPIES, LEGACY_COPY,
  LEGACY_FILE, type ListedBackup, MANUAL_COPY, NEWER_VERSION, SETTINGS_FILE, type Bookkeeping, type SettingsContent,
  isNewerVersion, SPACES_FILE, type SpacesContent,
} from './dataModel.ts';
import { decode, decodeEvents, decodeSettings, decodeSpaces, DamagedFileError, newSiteData, parseFile, undecodable } from './dataDecode.ts';
import { assemble, fileOf, isEmptyPart, namesOfFile, ownerOfFile, sameContent, split, wholeText, withoutOld } from './dataFiles.ts';

// The data's shape, reading and splitting live in dataModel.ts, dataDecode.ts and dataFiles.ts;
// everything they offer the rest of the site is still imported from here.
export {
  COPY_FAILED, emptyData, isNewerVersion, KEPT_COPIES, KEPT_DELETED_MS, LAYERS_FILE,
  LEGACY_COPY, LEGACY_FILE, NEWER_VERSION, SETTINGS_FILE, SPACES_FILE,
} from './dataModel.ts';
export type { Data, StoredUser } from './dataModel.ts';
export { decode, newSiteData } from './dataDecode.ts';
export { fileOf } from './dataFiles.ts';

const MAX_ATTEMPTS = 12;
const KEPT_WRITES = 30;
/** Daily backups are kept for this many days, today included. */
const KEPT_BACKUPS = 30;
const DAILY_BACKUP = /^calendar-backup-(\d{4}-\d{2}-\d{2})\.txt$/;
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

/** What the page says when the folder has the site's data files but not its settings file. */
export const SETTINGS_MISSING = 'קובץ ההגדרות חסר. יש לשחזר אותו מהיסטוריית הגרסאות של SharePoint.';

/**
 * The folder holds the site's data - events files, backups, copies - but no settings file (deleted
 * or moved by mistake, say): the site stops, saves nothing, and does not offer to set up a new
 * site, which would make the first visitor its administrator and leave the events files unlinked.
 * Not a failure to read the folder (see Database.load).
 */
export class SettingsMissingError extends StorageError {
  constructor() {
    super(SETTINGS_MISSING, 0, false);
  }
}

/** The names of the files the site keeps in the folder, besides the settings file (see the list at the top). */
const DATA_FILE = /^calendar-(events-.+|layers|spaces|backup-.+|copy-.+|before-restore-.+|data-before-split)\.txt$/;

/** Whether the single data file of earlier versions is only the note the split leaves in it (see splitLegacy). */
function movedNote(text: string, json?: unknown) {
  try {
    const data = parseFile(text, json);
    return !!data && typeof data === 'object' && 'movedTo' in data;
  } catch {
    return false;
  }
}

/** How long a read may be reused before looking at the folder again. */
const FRESH_MS = 5000;

/** Whether a failure is SharePoint not answering at all - the only kind passed by after a write. */
const unreachable = (error: unknown) => error instanceof StorageError && error.network && !(error instanceof DamagedFileError);

/** Whether a failure is SharePoint answering with a refusal (4xx/5xx, a locked file). */
const refusal = (error: unknown) => error instanceof StorageError && !error.network && error.status >= 400 && !(error instanceof DamagedFileError);

/** A local date as YYYY-MM-DD, `back` days before today. */
const day = (back = 0) => {
  const now = new Date();
  return toIsoDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() - back));
};
const today = () => day(0);
export const dailyBackupName = (date: string) => `calendar-backup-${date}.txt`;
/** The days whose daily backup is kept: today and the KEPT_BACKUPS - 1 days before it. */
const keptDays = () => Array.from({ length: KEPT_BACKUPS }, (_, back) => day(back));

/** A data file as read back, decoded by its kind. */
const decodeFile = (name: string, text: string, json?: unknown) =>
  name === SETTINGS_FILE ? decodeSettings(text, json) : name === SPACES_FILE ? decodeSpaces(text, json) : decodeEvents(text, json);

const mark = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** What this browser's saves are doing, for the "saving…" sign and for reporting a failed one. */
export interface SaveState {
  /** Changes already shown on the page but not yet confirmed in the folder. */
  pending: number;
  /**
   * Set once, when a change made in the background could not be saved (it is no longer shown), or
   * when a confirmed event change was overwritten later and could not be made again (OVERWRITTEN).
   */
  failed?: string;
  /** With `failed`: what the change was about, as given when it was made - so it can be made again. */
  about?: unknown;
}

/**
 * Asks for a confirmed save to be watched (see Database.watchSave): a while after it, the browser
 * looks whether someone else's save replaced it, and if so makes the change again - once.
 */
export interface Watch {
  /** The event's title, for the notice when the change could not be made again. */
  title: string;
  /** The notice itself, when the change is not to an event (OVERWRITTEN by default). */
  notice?: string;
  /**
   * The change to make again, built from the data the confirmed save started from (say, to make a
   * delete again only if the event is still the one deleted). By default, the change itself.
   */
  again?: (before: Data) => (draft: Data) => unknown;
}

/**
 * Whether a save may write damaged events files anew (a restore): false - never; a list - yes, all
 * but the files named (which the backup lacks, see Backup.partial); `only` - that one file alone
 * (see repairFile).
 */
type Repair = false | string[] | { only: string };

/** One file a save wrote: the mark it left in it, and the revision it gave it. */
interface Written {
  name: string;
  mark: string;
  revision: number;
}

/** After a confirmed save is watched: when to look (ms after it), each time. */
const WATCH_DELAYS = [20_000, 60_000, 120_000];

export interface DatabaseOptions {
  /** When the lost-save watch looks again after a confirmed save (ms after it); tests use short ones. */
  watchDelays?: number[];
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
  /** The file is there but could not be decoded (see readFile's `tolerant`); `content` is then null. */
  damaged?: boolean;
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
  /**
   * The events files named in the settings that are there but could not be decoded (not JSON, or
   * the wrong shape), with their version mark: the site is put together without them, and nothing
   * is written to them but a restore (see `repair` in save). Not in `parts`.
   */
  damaged: Map<string, string | null>;
  /**
   * SPACES_FILE ("תעסוקה"): its content (null when it is not there yet), or `damaged` when it could
   * not be decoded - the site then goes on without stays, and nothing is written to it but a
   * restore (see assertNotIntoDamaged). Not one of the events files: the notices about a damaged
   * events file are not about it.
   */
  spaces: Loaded<SpacesContent>;
}

/** A look at the folder, kept until the next one (see Database.cached). */
interface Look {
  snapshot: Snapshot;
  /** When it was made (Date.now()), for FRESH_MS. */
  at: number;
  /** Database.dataWrites when the look started: a data file written since makes it out of date for a save. */
  writes: number;
  /** No save of this browser was on its way when the look started. */
  quiet: boolean;
  /**
   * Put together after a confirmed save from the save's own look and the files it read back (see
   * afterSave), not read from the folder as a whole: shown, but never a save's starting point.
   */
  built?: boolean;
}

/**
 * An events file that could not be read, for the notice: the unit its file is named for, null for
 * the layers file; and the names of all the units whose events it holds (see namesOfFile).
 */
export interface DamagedFile {
  file: string;
  unit: string | null;
  units: string[] | null;
}

export class Database {
  storage: FolderStorage;
  private cached: Look | null = null;
  /**
   * The look a request of the site made when it started (see holdLook), reused by the rest of that
   * request - its later reads, and the first attempt of a save it starts - instead of reading the
   * folder again, while it can be (see reusable). `holding`: how many requests hold one now.
   */
  private held: Look | null = null;
  private holding = 0;
  /** Raised before every write of a data file by this browser. */
  private dataWrites = 0;
  /** This browser's saves started (mutate, mutateInBackground) and not yet ended. */
  private running = 0;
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
  private watchDelays: number[];
  /** The lost-save watches still running (see watched). */
  private watches = new Set<Promise<void>>();
  /** Raised by stopWatches: a watch started before it neither makes its change again nor speaks. */
  private watchGeneration = 0;
  /** The timers of the watches waiting for their next look, to end them at once (see stopWatches). */
  private watchTimers = new Set<{ timer: unknown; resolve: () => void }>();

  constructor(storage: FolderStorage, options: DatabaseOptions = {}) {
    this.storage = storage;
    this.watchDelays = options.watchDelays ?? WATCH_DELAYS;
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

  /**
   * The data files as last read - the settings first, then each events file it names - each with
   * its content as in the file (before the files are put together), or null when it is not in the
   * folder. Before the split (see splitLegacy), the single data file of an earlier version alone;
   * empty when the folder has no data yet. For the diagnostics panel.
   */
  async loadedFiles(fresh = false): Promise<{ name: string; content: ((Content | Data) & Bookkeeping) | null; damaged?: boolean }[]> {
    const snapshot = await this.snapshot(fresh);
    if (snapshot.mode === 'legacy' && snapshot.data) return [{ name: LEGACY_FILE, content: snapshot.data }];
    if (!snapshot.settings) return [];
    // SPACES_FILE only once it is there (a site without "תעסוקה" lists its files as before).
    const { spaces } = snapshot;
    return [
      { name: SETTINGS_FILE, content: snapshot.settings.content },
      ...(snapshot.settings.content?.eventFiles ?? []).map((name) =>
        snapshot.damaged.has(name) ? { name, content: null, damaged: true } : { name, content: snapshot.parts.get(name)?.content ?? null },
      ),
      ...(spaces.damaged ? [{ name: SPACES_FILE, content: null, damaged: true }] : spaces.content ? [{ name: SPACES_FILE, content: spaces.content }] : []),
    ];
  }

  /**
   * The events files that could not be read in the last look (see Snapshot.damaged), each with the
   * unit it is named for. Looked at again with every look, so a file that reads again drops out.
   */
  async damagedFiles(fresh = false): Promise<DamagedFile[]> {
    const snapshot = await this.snapshot(fresh);
    const units = snapshot.data?.units ?? [];
    return [...snapshot.damaged.keys()].map((file) => ({ file, unit: ownerOfFile(file, units), units: namesOfFile(file, units) }));
  }

  /**
   * Refuses an administrator's change that must reach every events file (or that changes the units
   * tree, which decides which file an event is kept in) while one of them is damaged: it would miss
   * the events in it. Called inside the change, which runs on the look just made. `role`: whoever
   * is not an administrator (an editor renaming or deleting a place, deciding a request, importing
   * from Excel) is told to turn to an administrator, not sent to "ייבוא וגיבוי", which is not theirs.
   */
  requireIntact(role: string = ADMIN) {
    if (this.cached?.snapshot.damaged.size) throw new ApiError(409, role === ADMIN ? DAMAGED_ACTION : DAMAGED_ACTION_EDITOR);
  }

  /**
   * Whether SPACES_FILE could not be decoded in the last look: changes to the stays are refused
   * (SpacesDamagedError), and so is deleting a מסגרת, which would miss its stays in it.
   */
  requireSpacesIntact() {
    if (this.cached?.snapshot.spaces.damaged) throw new SpacesDamagedError();
  }

  /** Refuses a change that would write into a damaged events file (or SPACES_FILE): it would replace what is in it. */
  private assertNotIntoDamaged(snapshot: Snapshot, draft: Data, repairs: (name: string) => boolean = () => false) {
    if (!snapshot.damaged.size && !snapshot.spaces.damaged) return;
    const known = snapshot.settings?.content?.eventFiles ?? [];
    for (const [name, content] of split(draft, known)) {
      if (name === SPACES_FILE) {
        if (snapshot.spaces.damaged && !repairs(name) && !sameContent(content, null)) throw new SpacesDamagedError();
        continue;
      }
      if (snapshot.damaged.has(name) && !repairs(name) && !sameContent(content, null)) throw new DamagedSaveError(ownerOfFile(name, draft.units));
    }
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
    name: string, decodeFile: (text: string, json?: unknown) => T & Bookkeeping, listed: Map<string, string> | null, tolerant = false,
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
    let content: T & Bookkeeping;
    try {
      content = decodeFile(file.text, file.json);
    } catch (error) {
      // `tolerant`: a file that is there but cannot be decoded is told apart rather than thrown. It
      // is not kept in `files`, so every look reads it again (until it is repaired).
      if (!tolerant || !undecodable(error)) throw error;
      this.files.delete(name);
      return { content: null, etag: file.etag, damaged: true };
    }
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
      // Only a failure to reach or read the folder. A file that was read but cannot be decoded
      // (damaged, unreadable - both StorageErrors), or a folder read well that lacks its settings
      // file, means the folder was reached: say so (clears an earlier "no connection").
      if (undecodable(error) || error instanceof SettingsMissingError) this.announceRead(true);
      else if (error instanceof StorageError) this.announceRead(false);
      throw error;
    }
  }

  private async loadFiles(): Promise<Snapshot> {
    const writes = this.dataWrites;
    const quiet = this.running === 0;
    // One request for the version marks of every file, where SharePoint allows it.
    const listed = await this.storage.etags().catch(() => null);
    // The events files named last time are looked at together with the settings, not after them.
    const known = this.cached?.snapshot.settings?.content?.eventFiles ?? [];
    const early = new Map(
      known.map((name) => {
        const read = this.readFile(name, decodeEvents, listed, true);
        // A file no longer named is not waited for; its failure must not go unnoticed as an error.
        read.catch(() => undefined);
        return [name, read];
      }),
    );
    // Read together with the settings; a damaged one is told apart (see Snapshot.spaces).
    const spacesRead = this.readFile(SPACES_FILE, decodeSpaces, listed, true);
    spacesRead.catch(() => undefined);
    const settings = await this.readFile(SETTINGS_FILE, decodeSettings, listed);
    let snapshot: Snapshot;
    if (settings.content) {
      const names = settings.content.eventFiles;
      const read = await Promise.all(names.map((name) => early.get(name) ?? this.readFile(name, decodeEvents, listed, true)));
      // An events file that cannot be decoded, while the settings could: the site goes on without
      // it (a damaged settings file, or a network failure, still fails the whole look).
      const damaged = new Map<string, string | null>();
      const parts = new Map<string, Loaded<EventsContent>>();
      names.forEach((name, index) => {
        if (read[index].damaged) damaged.set(name, read[index].etag);
        else parts.set(name, read[index]);
      });
      const loaded = [...parts.values()];
      const spaces = await spacesRead;
      const data = assemble(
        settings.content,
        loaded.map((part) => part.content ?? { events: [], changes: [], requests: [], deleted: [], format: FORMAT, revision: 0, writes: [] }),
        spaces.content,
      );
      const newer = [settings, ...loaded, spaces].some((file) => isNewerVersion(file.content?.siteVersion));
      snapshot = { mode: 'split', newer, data, settings, parts, damaged, spaces };
    } else {
      // No settings file: the single data file of an earlier version, still to be split (legacy);
      // a folder with none of the site's files (empty: first run); or a folder that has its data
      // but lost its settings - after the split, the single file is only a note of where it went.
      const legacy = await this.storage.read(LEGACY_FILE);
      if (legacy && movedNote(legacy.text, legacy.json)) throw new SettingsMissingError();
      if (!legacy && (await this.hasDataFiles(listed, await spacesRead))) throw new SettingsMissingError();
      snapshot = {
        mode: legacy ? 'legacy' : 'empty', newer: false, data: legacy ? decode(legacy.text, legacy.json) : null, settings: null, parts: new Map(),
        damaged: new Map(), spaces: { content: null, etag: null },
      };
    }
    this.keep({ snapshot, at: Date.now(), writes, quiet });
    return snapshot;
  }

  /**
   * Whether the folder, which has no settings file, still has other files of the site (see
   * DATA_FILE): from the folder's listing - or, without one, by asking about the files every used
   * site has one of: the layers file, the top unit's events file, SPACES_FILE (already read), the
   * copy kept by the split, and the daily backups of the days they are kept. A file that cannot be
   * told about counts as there: setting up a new site over existing data is what is guarded against.
   */
  private async hasDataFiles(listed: Map<string, string> | null, spaces: Loaded<SpacesContent>): Promise<boolean> {
    if (listed) return [...listed.keys()].some((name) => DATA_FILE.test(name));
    if (spaces.content || spaces.damaged) return true;
    const names = [LAYERS_FILE, `${EVENTS_PREFIX}U-ROOT.txt`, LEGACY_COPY, ...keptDays().map(dailyBackupName)];
    const found = await Promise.all(names.map((name) => this.storage.exists(name).catch(() => null)));
    return found.some((there) => there !== false);
  }

  /** Makes `look` the last look; listeners hear about it if the data changed since the one before. */
  private keep(look: Look) {
    const { snapshot } = look;
    // A file found damaged, or reading again, counts as a change too: the page then says so.
    const changed = this.cached && (
      this.cached.snapshot.data?.writes.join() !== snapshot.data?.writes.join()
      || [...this.cached.snapshot.damaged.keys()].join() !== [...snapshot.damaged.keys()].join()
      || !!this.cached.snapshot.spaces.damaged !== !!snapshot.spaces.damaged
    );
    this.cached = look;
    if (changed) for (const listener of this.listeners) listener();
  }

  /**
   * Whether `look` may still stand for the folder as it is now, in place of reading it again: it is
   * still the last look, read from the folder (not put together after a save), started while no
   * save of this browser was on its way, and this browser wrote no data file since.
   */
  private reusable(look: Look | null): look is Look {
    return !!look && this.cached === look && !look.built && look.quiet && look.writes === this.dataWrites;
  }

  /** The look a request holds, while it may be reused (see holdLook). */
  private heldLook(): Look | null {
    return this.holding && this.reusable(this.held) ? this.held : null;
  }

  private async snapshot(fresh: boolean): Promise<Snapshot> {
    const held = this.heldLook();
    if (held) return held.snapshot;
    if (!fresh && this.cached && Date.now() - this.cached.at < FRESH_MS) return this.cached.snapshot;
    return this.load();
  }

  /**
   * A look at the folder made now, for a request that changes something (see Backend.handle) - say,
   * to see that the user's password was not changed in another browser - and held until
   * releaseLook: the rest of the request reuses it, its fresh reads too, and so does the first
   * attempt of a save the request starts, instead of reading the folder again - for as long as it
   * may (see reusable). Resolves with the data, as `read`.
   */
  async holdLook(): Promise<Data | null> {
    const snapshot = await this.load();
    this.holding += 1;
    this.held = this.cached;
    return this.withPending(snapshot.data);
  }

  /** Ends the hold of holdLook (called once for each holdLook that resolved). */
  releaseLook() {
    this.holding = Math.max(0, this.holding - 1);
    if (!this.holding) this.held = null;
  }

  /** A look at the folder made now, whatever is held (see holdLook). Resolves with the data, as `read`. */
  async look(): Promise<Data | null> {
    return this.withPending((await this.load()).data);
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
      const draft = structuredClone(data ?? newSiteData());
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
  async mutateInBackground<T>(label: string, change: (draft: Data) => T, about?: unknown, watch?: Watch): Promise<T> {
    // A quick look at the files' version marks first (a file is fetched only if it changed), so
    // that a change already outdated is refused now rather than later.
    const current = await this.read(true);
    const snapshot = await this.snapshot(false);
    this.assertCanSave(snapshot);
    const draft = structuredClone(current ?? newSiteData());
    const result = change(draft);
    // Refused now, while the form is still open with what was typed in it.
    this.assertNotIntoDamaged(snapshot, draft);

    const entry: Pending = { change, marks: [] };
    this.pending.push(entry);
    this.overlay = null;
    this.announceSave();

    // The watch belongs to the moment the change is made (see stopWatches), not to when it is saved.
    const confirmed = this.watcher(change, watch);
    const run = this.queued((start) => this.save(change, entry.marks, confirmed, false, start), this.heldLook());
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
   *
   * With `watch`, the saved change is watched for a while after it is confirmed (see watchSave).
   * With `repair` (a restore), damaged events files are written too (see save).
   */
  mutate<T>(change: (draft: Data) => T | Promise<T>, watch?: Watch, repair: Repair = false): Promise<T> {
    const confirmed = this.watcher(change, watch);
    return this.queued((start) => this.save(change, [], confirmed, repair, start), this.heldLook());
  }

  /**
   * Puts a save in line after this browser's other saves. `start`: the look held by the request
   * that makes it (see holdLook), for the save's first attempt - taken now, used only if it may
   * still be reused when the save starts.
   */
  private queued<T>(save: (start: Look | null) => Promise<T>, start: Look | null): Promise<T> {
    this.running += 1;
    const run = this.queue.then(() => save(start));
    this.queue = run.catch(() => undefined);
    run.then(() => { this.running -= 1; }, () => { this.running -= 1; });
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

  /**
   * `marks` collects the mark of each attempt, for `withPending`. `confirmed` hears, once the save
   * is confirmed, the data its last attempt started from and the files it wrote (not called when
   * nothing needed writing). A damaged events file (see Snapshot.damaged) is never written - a
   * change that would write into it is refused - unless `repair` (a restore, which puts back all
   * the events): then it is written whatever its part, replacing it - except the files `repair`
   * names, which the backup lacks, and which stay as they are. `start`: the look the first attempt
   * starts from, if it may still be reused (see holdLook) - else, and in every later attempt, the
   * folder is read again.
   */
  private async save<T>(
    change: (draft: Data) => T | Promise<T>, marks: string[] = [],
    confirmed?: (before: Data | null, files: Written[]) => void, repair: Repair = false, start: Look | null = null,
  ): Promise<T> {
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
        snapshot = attempt === 1 && this.reusable(start) ? start.snapshot : await this.load();
      } catch (error) {
        if (lookAgain(error)) continue attempts;
        throw error;
      }
      this.assertCanSave(snapshot);
      const before = snapshot.data;
      const draft: Data = structuredClone(before ?? newSiteData());
      const result = await change(draft);

      /** Whether `name` is a damaged file this save is to write anew (a repair). */
      const damagedNow = (name: string) => (name === SPACES_FILE ? !!snapshot.spaces.damaged : snapshot.damaged.has(name));
      const repairs = (name: string) => repair !== false && damagedNow(name)
        && (Array.isArray(repair) ? !repair.includes(name) : name === repair.only);
      this.assertNotIntoDamaged(snapshot, draft, repairs);

      const mine = mark();
      marks.push(mine);
      if (before && (snapshot.damaged.size || snapshot.spaces.damaged)) {
        // The day's backup would lack the damaged file's events: none is kept today until it is
        // repaired (backedUpOn stays, so the next save after the repair keeps it).
        this.remarkNoBackup(snapshot);
      } else if (before) {
        try {
          await this.backUp(before);
        } catch (error) {
          if (lookAgain(error)) continue attempts;
        }
      }

      // Only the files whose part changed are written - and, in a repair, every damaged one.
      const loaded = (name: string): Loaded<Content> =>
        name === SETTINGS_FILE ? (snapshot.settings ?? { content: null, etag: null })
          : name === SPACES_FILE ? { content: snapshot.spaces.content, etag: snapshot.spaces.etag }
            : snapshot.damaged.has(name) ? { content: null, etag: snapshot.damaged.get(name) ?? null }
              : (snapshot.parts.get(name) ?? { content: null, etag: null });
      const known = snapshot.settings?.content?.eventFiles ?? [];
      const changed = [...split(draft, known)].filter(
        ([name, content]) => repairs(name) || !sameContent(content, loaded(name).content),
      );
      if (!changed.length) return result;

      // The settings last: a new events file is then in place before the list that names it.
      changed.sort(([a], [b]) => Number(a === SETTINGS_FILE) - Number(b === SETTINGS_FILE));
      const started = Date.now();
      const written: Written[] = [];
      // Whether a file was written with no version mark (a new file): nothing then stops someone
      // else's create of the same file, made at the same moment, from replacing it - strict or not.
      let created = false;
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
          else {
            this.dataWrites += 1;
            outcome = await this.storage.write(name, JSON.stringify(file), etag);
          }
        } catch (error) {
          // A write that got no answer may well have gone through.
          if (unreachable(error)) wrote = true;
          if (lookAgain(error)) continue attempts;
          throw error;
        }
        if (outcome !== 'ok') continue attempts;
        wrote = true;
        if (!etag) created = true;
        written.push({ name, mark: mine, revision: file.revision });
      }

      // (*) Let anyone who was saving at the same moment finish, so that the check below sees it.
      // Also when this SharePoint refuses stale saves, if a file was created: there was no mark to refuse by.
      if (!strict || created) await pause(Math.max(400, (Date.now() - started) * 2));

      // Is the change really there, in every file it went to? If a save by someone else replaced
      // one of them, make it again (on top of what did get through).
      const readBack = new Map<string, Loaded<Content>>();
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
        const content = decodeFile(name, after.text, after.json);
        if (after.etag) this.files.set(name, { etag: after.etag, content });
        if (!content.writes.includes(mine)) continue attempts;
        readBack.set(name, { content, etag: after.etag });
      }
      confirmed?.(before, written);
      // What is now there: this attempt's look with the files just read back - no further request
      // (see afterSave). Else read again (only version marks are fetched for the files just
      // checked). The save is confirmed already: should the folder not answer now, the next look
      // will catch up.
      if (!this.afterSave(snapshot, readBack)) await this.load().catch(() => undefined);
      return result;
    }
    if (wrote) throw new UnknownOutcomeError();
    throw new StorageError('השמירה לא הצליחה כי אחרים שומרים באותו רגע. יש לנסות שוב.');
  }

  /**
   * The look after a confirmed save, put together without a request: `start`, the look the save's
   * last attempt started from, with `readBack`, the files it wrote as just read back. It becomes the
   * last look (listeners hear of the change), but is never a save's starting point (Look.built).
   * Not made - false, and the folder is read again instead - when it could not stand for the folder
   * as well as a look would: in a folder not yet split, with a damaged file, a file read back without
   * a version mark, an events file named that the look lacks, or when a file not written was read
   * since in a newer version than the look has.
   */
  private afterSave(start: Snapshot, readBack: Map<string, Loaded<Content>>): boolean {
    if (start.mode !== 'split' || !start.settings || start.damaged.size || start.spaces.damaged) return false;
    if ([...readBack.values()].some((file) => !file.etag)) return false;
    const settings = (readBack.get(SETTINGS_FILE) ?? start.settings) as Loaded<SettingsContent>;
    if (!settings.content) return false;
    const spaces = (readBack.get(SPACES_FILE) ?? start.spaces) as Loaded<SpacesContent>;
    const parts = new Map<string, Loaded<EventsContent>>();
    for (const name of settings.content.eventFiles) {
      const part = (readBack.get(name) ?? start.parts.get(name)) as Loaded<EventsContent> | undefined;
      if (!part) return false;
      parts.set(name, part);
    }
    // A file not written must be as the look has it, by the last version of it read (see `files`).
    const kept: [string, Loaded<unknown>][] = [[SETTINGS_FILE, settings], [SPACES_FILE, spaces], ...parts];
    for (const [name, file] of kept) {
      if (!readBack.has(name) && (this.files.get(name)?.etag ?? null) !== (file.etag ?? null)) return false;
    }
    const loaded = [...parts.values()];
    const data = assemble(
      settings.content,
      loaded.map((part) => part.content ?? { events: [], changes: [], requests: [], deleted: [], format: FORMAT, revision: 0, writes: [] }),
      spaces.content,
    );
    const newer = [settings, ...loaded, spaces].some((file) => isNewerVersion(file.content?.siteVersion));
    const snapshot: Snapshot = { mode: 'split', newer, data, settings, parts, damaged: new Map(), spaces };
    this.keep({ snapshot, at: Date.now(), writes: this.dataWrites, quiet: false, built: true });
    this.announceRead(true);
    return true;
  }

  /**
   * What `save` calls once a watched change is confirmed: starts its watch - unless stopWatches was
   * called since the change was made (a save still pending at logout is not watched at all).
   */
  private watcher(change: (draft: Data) => unknown, watch?: Watch) {
    if (!watch) return undefined;
    const generation = this.watchGeneration;
    return (before: Data | null, files: Written[]) => {
      if (generation !== this.watchGeneration) return;
      const again = watch.again ? watch.again(before ?? newSiteData()) : change;
      const running = this.watchSave(watch.title, again, files, generation, watch.notice).catch(() => undefined);
      this.watches.add(running);
      running.then(() => this.watches.delete(running));
    };
  }

  /**
   * Ends every lost-save watch at once (on logout): the change is not made again in the name of
   * whoever logged out, nor is the next user told about it. Changes made before this call and
   * still being saved are not watched once confirmed either. A change already being made again
   * finishes (logout waits for it, see settled), but says nothing.
   */
  stopWatches() {
    this.watchGeneration += 1;
    for (const waiting of this.watchTimers) {
      clearTimeout(waiting.timer as ReturnType<typeof setTimeout>);
      waiting.resolve();
    }
    this.watchTimers.clear();
  }

  /** Resolves once every lost-save watch started so far has ended (for tests). */
  async watched() {
    while (this.watches.size) await Promise.all(this.watches);
  }

  /**
   * The lost-save watch. Without a server, a slow save by someone else that started before this one
   * can still replace a file after this save was confirmed. So at each of `watchDelays` (by plain
   * timers, which run in a hidden tab too) the files this save wrote are read again, to see that its
   * mark is still among their recent ones. When a mark is gone while the file was written fewer than
   * KEPT_WRITES times since (else the mark simply made way for newer ones, and nothing can be told),
   * the change is made again on the latest data - once, and not watched again (changes are safe to
   * repeat). Done quietly, with a line on the diagnostics screen; if it cannot be made (the event
   * was deleted or changed meanwhile), `onSaveState` listeners hear OVERWRITTEN as a failure.
   * When the folder cannot be reached, the next look tries again; after the last, only a line on
   * the diagnostics screen. A page closed meanwhile ends the watch.
   */
  private async watchSave(title: string, again: (draft: Data) => unknown, files: Written[], generation: number, notice?: string) {
    const stopped = () => generation !== this.watchGeneration;
    let waited = 0;
    for (const [index, delay] of this.watchDelays.entries()) {
      const last = index === this.watchDelays.length - 1;
      if (stopped()) return;
      await new Promise<void>((resolve) => {
        const waiting = { timer: null as unknown, resolve };
        const timer: any = setTimeout(() => {
          this.watchTimers.delete(waiting);
          resolve();
        }, Math.max(0, delay - waited));
        waiting.timer = timer;
        this.watchTimers.add(waiting);
        // In Node (the tests) a watch must not keep the process running.
        timer?.unref?.();
      });
      if (stopped()) return;
      waited = delay;
      let lost: Written | null = null;
      let unclear: Written | null = null;
      try {
        for (const file of files) {
          const found = await this.storage.read(file.name);
          const content = found ? decodeFile(file.name, found.text, found.json) : null;
          if (content?.writes.includes(file.mark)) continue;
          if ((content?.revision ?? 0) - file.revision >= KEPT_WRITES) unclear ??= file;
          else lost ??= file;
        }
      } catch {
        if (stopped()) return;
        if (last) this.storage.remark(`lost-save watch: "${title}" could not be checked (the folder could not be read)`);
        continue;
      }
      if (stopped()) return;
      if (!lost && unclear) {
        this.storage.remark(`lost-save watch: "${title}" - ${unclear.name} was written ${KEPT_WRITES}+ times since; not checked`);
        return;
      }
      if (!lost) continue;
      try {
        await this.mutate(again);
        this.storage.remark(`lost-save watch: the change to "${title}" was overwritten in ${lost.name}, and was made again`);
        return;
      } catch (error) {
        if (stopped()) return;
        // SharePoint not answering (before or after writing), or answering with a sign-in page:
        // looked at again at the next check.
        if (unreachable(error) || error instanceof UnknownOutcomeError || error instanceof SignedOutError) {
          if (!last) continue;
          this.storage.remark(`lost-save watch: the change to "${title}" was overwritten in ${lost.name}; making it again could not be confirmed`);
          return;
        }
        this.storage.remark(
          `lost-save watch: the change to "${title}" was overwritten in ${lost.name}, and could not be made again: ${error instanceof Error ? error.message : String(error)}`,
        );
        this.announceSave(notice ?? OVERWRITTEN(title));
        return;
      }
    }
  }

  // Before the first save of each day, all the data as it was is kept under a dated name. Whether
  // the day's backup is there already is told by the file itself - not recorded in the settings,
  // which would make the day's first save write the settings file too. Looked at once a day by
  // each browser. Two browsers making the day's first save at the same moment may both write it.
  // When it cannot be told whether the file is there, nothing is written (an existing backup must
  // never be overwritten with later data), and the next save looks again.
  /** The day a missing daily backup was last noted on the diagnostics screen (see save). */
  private noBackupNotedOn = '';

  private remarkNoBackup(snapshot: Snapshot) {
    const date = today();
    if (this.backedUpOn === date || this.noBackupNotedOn === date) return;
    this.noBackupNotedOn = date;
    const damaged = [...snapshot.damaged.keys(), ...(snapshot.spaces.damaged ? [SPACES_FILE] : [])];
    this.storage.remark(`daily backup not kept: ${damaged.join(', ')} could not be read (damaged)`);
  }

  private async backUp(before: Data) {
    const date = today();
    if (this.backedUpOn === date) return;
    const name = dailyBackupName(date);
    const there = await this.storage.exists(name).catch(() => null);
    if (there === null) return;
    if (!there) {
      await this.storage.write(name, wholeText(before));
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
    repair: Repair = false,
  ): Promise<T> {
    const name = `${prefix}-${israelFileStamp(new Date())}-${Math.random().toString(36).slice(2, 6)}.txt`;
    const savedAt = new Date().toISOString();
    /** Set once the copy is written. */
    let label: string | null = null;
    /** The damaged events files whose events the copy lacks, set with `label`. */
    let partial: string[] = [];
    /** Copies taken off the list by an attempt of this change, whose files are to go. */
    const dropped = new Set<string>();
    let result: T;
    try {
      result = await this.mutate(async (draft) => {
        const before = structuredClone(draft);
        const result = await change(draft);
        if (draft.backups.some((backup) => backup.name === name)) return result;
        // A copy kept while an events file (or SPACES_FILE) is damaged lacks its events (or the
        // stays): it says so (see Backup.partial).
        const damagedEvents = [...(this.cached?.snapshot.damaged.keys() ?? [])];
        const spacesDamaged = !!this.cached?.snapshot.spaces.damaged;
        const damaged = [...damagedEvents, ...(spacesDamaged ? [SPACES_FILE] : [])];
        if (label === null) {
          let wanted = labelFor(before, result);
          if (wanted === null) return result;
          if (damagedEvents.length) wanted += PARTIAL_COPY(damagedEvents.map((file) => namesOfFile(file, before.units)));
          if (spacesDamaged) wanted += PARTIAL_SPACES_COPY;
          let outcome: 'ok' | 'conflict' | null = null;
          try {
            outcome = await this.storage.write(name, wholeText(before));
          } catch {
            // Any failure: the action waits until a copy can be kept.
          }
          if (outcome !== 'ok') throw new ApiError(503, COPY_FAILED);
          label = wanted;
          partial = damaged;
        }
        draft.backups = [...draft.backups, { name, savedAt, beforeRestore: true, label, ...(partial.length ? { partial } : {}) }];
        const copies = draft.backups.filter((backup) => backup.beforeRestore).sort((a, b) => b.savedAt.localeCompare(a.savedAt));
        const old = new Set(copies.slice(KEPT_COPIES).map((backup) => backup.name));
        for (const gone of old) dropped.add(gone);
        draft.backups = draft.backups.filter((backup) => !old.has(backup.name));
        return result;
      }, undefined, repair);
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
   * Brings back events, units, categories, statuses, layers and places from a backup. Users, the change log,
   * requests and the recycle bin stay; so does any unit a user belongs to, with the units above it.
   * The data as it was is kept first (see mutateWithCopy), so that the restore can be undone.
   * Allowed while an events file is damaged, and writes it from the backup too (`repair`): the
   * events of its units, as they were in the backup.
   *
   * A copy kept while some events files were damaged (see Backup.partial) lacks them: their events
   * are not taken from it. Those files stay as they are now - a file that reads keeps its events
   * (with the units, layers and categories they need), and a damaged one is not written at all.
   */
  async restore(name: string) {
    const file = await this.storage.read(name);
    if (!file) throw new StorageError('קובץ הגיבוי לא נמצא בתיקייה.', 404);
    // The copy is read once (see parseFile); what it holds is looked at before it is decoded.
    const parsed = parseFile(file.text, file.json);
    // A copy from before places existed - or of a site that had none then (see wholeText) - holds
    // no places field: the places stay as they are (see below).
    const hasLocations = Array.isArray(parsed?.locations);
    // So does a copy from before "תעסוקה", or of a site that had no spaces nor stays (see wholeText):
    // the spaces, stays and owners of the drafts stay as they are, as does SPACES_FILE when damaged.
    const hasOccupancy = Array.isArray(parsed?.spaces) || Array.isArray(parsed?.stays);
    const saved = decode(file.text, parsed);
    // Chosen once, outside the change: the files the copy lacks.
    const partial = (await this.read(true))?.backups.find((backup) => backup.name === name)?.partial ?? [];
    const lacking = hasOccupancy || partial.includes(SPACES_FILE) ? partial : [...partial, SPACES_FILE];
    const lacks = (event: { unitId: string; layerId?: string }, units: Data['units']) => lacking.includes(fileOf(event, units));
    // Made again in full when its save is cut short - even once the copy is recorded.
    await this.mutateWithCopy(() => BEFORE_RESTORE, (draft) => {
      // The events now in the files the copy lacks stay; the copy's events go everywhere else.
      const kept = draft.events.filter((event) => lacks(event, draft.units));
      draft.events = [...saved.events.filter((event) => !lacks(event, saved.units)), ...kept];
      // The users stay as they are, and an editor must belong to an existing unit: a unit missing
      // from the backup that someone belongs to is kept, together with the units above it - and so
      // is the unit of an event kept.
      const units = [...saved.units];
      const have = new Set(units.map((unit) => unit.id));
      const current = new Map(draft.units.map((unit) => [unit.id, unit]));
      for (const unitId of [...draft.users.map((user) => user.unitId), ...kept.map((event) => event.unitId)]) {
        for (let unit = current.get(unitId); unit && !have.has(unit.id); unit = current.get(unit.parentId)) {
          units.push(unit);
          have.add(unit.id);
        }
      }
      const keepWith = <T extends { id: string }>(restored: T[], now: T[], wanted: Set<string>) =>
        [...restored, ...now.filter((item) => wanted.has(item.id) && !restored.some((other) => other.id === item.id))];
      draft.units = units;
      // The colours editors chose for the units go with the units: those of the copy (an old copy's
      // earlier shades, moved to the colour table when read - see migrateColors).
      if (saved.settings.unitColorChoices) draft.settings.unitColorChoices = saved.settings.unitColorChoices;
      else delete draft.settings.unitColorChoices;
      draft.categories = keepWith(saved.categories, draft.categories, new Set(kept.map((event) => event.categoryId)));
      // Statuses are kept by name in events.
      const usedStatuses = new Set(kept.map((event) => event.status));
      draft.statuses = [
        ...saved.statuses,
        ...draft.statuses.filter((status) => usedStatuses.has(status.name) && !saved.statuses.some((other) => other.name === status.name)),
      ];
      draft.layers = keepWith(saved.layers, draft.layers, new Set(kept.map((event) => event.layerId)));
      // The places of the copy, and those the events kept are booked at. An event at a place that
      // is not there keeps its name as typed text, without the id (as when a place is deleted).
      if (hasLocations) {
        draft.locations = keepWith(saved.locations, draft.locations, new Set(kept.map((event) => event.locationId ?? '')));
      }
      const places = new Set(draft.locations.map((location) => location.id));
      for (const event of draft.events) if (event.locationId && !places.has(event.locationId)) delete event.locationId;
      // "תעסוקה": the spaces, the owners of the drafts and the stays of the copy - the stays only when
      // the copy holds them (a copy kept while SPACES_FILE was damaged does not).
      if (hasOccupancy) {
        draft.spaces = saved.spaces;
        if (saved.settings.draftOwners) draft.settings.draftOwners = saved.settings.draftOwners;
        else delete draft.settings.draftOwners;
        // The colour of the stays in the calendar (the category "תעסוקה"), as the copy had it.
        if (saved.settings.occupancyColor) draft.settings.occupancyColor = saved.settings.occupancyColor;
        else delete draft.settings.occupancyColor;
        if (!lacking.includes(SPACES_FILE)) draft.stays = saved.stays;
      }
    }, 'calendar-before-restore', lacking);
  }

  /**
   * The events of backup `saved` that restoring the damaged events file `file` alone brings back
   * (see repairFile), on top of `now`: those that belong in that file by today's units, of a unit
   * (or a layer) that is still there, and not already in another file.
   */
  private repairEvents(saved: Data, now: Data, file: string) {
    const units = new Set(now.units.map((unit) => unit.id));
    const layers = new Set(now.layers.map((layer) => layer.id));
    const have = new Set(now.events.map((event) => event.id));
    return saved.events.filter((event) =>
      !have.has(event.id) && (event.layerId ? layers.has(event.layerId) : units.has(event.unitId)) && fileOf(event, now.units) === file);
  }

  /** Reads backup `name` for a repair of `file`, refusing a copy that lacks the file or a file that is not damaged. */
  private async repairSource(name: string, file: string) {
    const backup = await this.storage.read(name);
    if (!backup) throw new StorageError('קובץ הגיבוי לא נמצא בתיקייה.', 404);
    const saved = decode(backup.text, backup.json);
    const now = await this.read(true);
    if (!this.cached?.snapshot.damaged.has(file)) throw new ApiError(409, REPAIR_NOT_DAMAGED);
    if (now?.backups.find((listed) => listed.name === name)?.partial?.includes(file)) {
      throw new ApiError(409, REPAIR_PARTIAL(namesOfFile(file, now.units)));
    }
    return { saved, now: now ?? newSiteData() };
  }

  /** How many events restoring the damaged events file `file` alone from backup `name` would bring back. */
  async repairCount(name: string, file: string) {
    const { saved, now } = await this.repairSource(name, file);
    return this.repairEvents(saved, now, file).length;
  }

  /**
   * Restores the damaged events file `file` alone from backup `name` (an administrator's repair):
   * the file is written anew - nothing of what is in it now is kept - with the backup's events
   * that belong in it today (see repairEvents). Everything else stays exactly as it is: the other
   * files, units, layers, categories - and the file's own change log, requests and recycle bin do
   * not come back. Refused when the backup has no such events. The data as it was is kept first,
   * like before a restore. `check` refuses whoever may not (run on the latest data). Resolves with
   * how many events came back.
   *
   * Made again when its save is cut short: should the file read again by then - this very repair
   * got through - nothing more is added.
   */
  async repairFile(name: string, file: string, check: (draft: Data) => void) {
    const { saved } = await this.repairSource(name, file);
    let started = false;
    let count = 0;
    await this.mutateWithCopy(() => BEFORE_RESTORE, (draft) => {
      check(draft);
      if (!this.cached?.snapshot.damaged.has(file)) {
        if (started) return;
        throw new ApiError(409, REPAIR_NOT_DAMAGED);
      }
      started = true;
      // An event at a place of the list that is no longer there keeps its name as typed text (see fitLocation).
      const places = new Set(draft.locations.map((location) => location.id));
      const events = this.repairEvents(saved, draft, file).map(({ locationId, ...event }) =>
        (locationId && places.has(locationId) ? { ...event, locationId } : event));
      if (!events.length) throw new ApiError(409, REPAIR_EMPTY(namesOfFile(file, draft.units)));
      draft.events = [...draft.events, ...events];
      count = events.length;
    }, 'calendar-before-restore', { only: file });
    this.storage.remark(`repair: ${file} written anew from ${name} (${count} events)`);
    return count;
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
    const data = decode(legacy.text, legacy.json);
    this.dataWrites += 1;
    await this.storage.write(LEGACY_COPY, legacy.text);
    const mine = mark();
    const files = [...split(data, [])].sort(([a], [b]) => Number(a === SETTINGS_FILE) - Number(b === SETTINGS_FILE));
    for (const [name, content] of files) {
      if (isEmptyPart(content)) continue;
      this.dataWrites += 1;
      await this.storage.write(name, JSON.stringify({ ...content, format: FORMAT, revision: 1, writes: [mine], siteVersion: VERSION }));
    }
    this.dataWrites += 1;
    await this.storage.write(LEGACY_FILE, JSON.stringify({ movedTo: SETTINGS_FILE, note: 'הנתונים פוצלו לכמה קבצים. יש לרענן את האתר.' }));
    this.files.clear();
    await this.load();
  }
}
