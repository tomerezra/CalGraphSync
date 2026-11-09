// The diagnostics data panel and the "בדיקת תקינות" health check of the settings page (SharePoint
// version only). Both only look: nothing here changes a file.
//
// The health check reads every file itself, as it is in the folder, rather than the data the site
// put together: putting the files together merges an event found in two files into one, and
// leaves a damaged events file out (see Database.loadFiles) - both are things the check is meant to find.
import { type CalendarEvent, HOLIDAYS } from '../types.ts';
import { showDate } from '../dates.ts';
import { type Context } from './context.ts';
import { type FileInfo, type FolderStorage } from './storage.ts';
import { type Data, EVENTS_PREFIX, LEGACY_FILE, SETTINGS_FILE } from './dataModel.ts';
import { statusesOf } from './rules.ts';

/** How a data file was found in the folder. */
export type FileState = 'ok' | 'missing' | 'empty' | 'damaged' | 'unreadable';

/** One data file in the panel. */
export interface FileRow {
  name: string;
  state: FileState;
  /** Bytes; null when it could not be had. */
  size: number | null;
  /** ISO timestamp of the last save; "" when it could not be had. */
  modified: string;
  /** Events in the file itself (an event in two files is counted in each); null for the settings file. */
  events: number | null;
  revision: number | null;
  /** The site version that last wrote the file; "" when the file is older than that mark. */
  siteVersion: string;
}

export interface DataPanel {
  /** Whether the folder could be listed (REST); without it sizes and times are asked file by file. */
  listed: boolean;
  files: FileRow[];
}

/** One line of the health check. `eventId`: the line is about that event, which opens on a click. */
export interface Finding {
  text: string;
  eventId?: string;
}

export interface HealthReport {
  findings: Finding[];
  /** Whether unused files were looked for (only possible when the folder can be listed). */
  unusedChecked: boolean;
}

export { NO_PROBLEMS, UNUSED_NOT_CHECKED } from './rules.ts';

/** A file as read for the check: its state, and its content when it could be read. */
export interface RawFile {
  name: string;
  state: FileState;
  content?: any;
  /** Why it could not be read (state 'unreadable'). */
  error?: string;
}

export interface HealthInput {
  settings: RawFile;
  /** The events files the settings name, in their order. */
  files: RawFile[];
  /** The names of all the files in the folder; null when it cannot be listed. */
  listed: string[] | null;
}

/** Reads one file for the check, never throwing. Only parsing is checked here, not the shape. */
export async function readRaw(storage: FolderStorage, name: string): Promise<RawFile> {
  let text: string;
  try {
    const file = await storage.read(name);
    if (!file) return { name, state: 'missing' };
    text = file.text;
  } catch (error) {
    return { name, state: 'unreadable', error: error instanceof Error ? error.message : String(error) };
  }
  if (!text.trim()) return { name, state: 'empty' };
  try {
    return { name, state: 'ok', content: JSON.parse(text) };
  } catch {
    return { name, state: 'damaged' };
  }
}

const COPY = /^calendar-(copy|before-restore)-.*\.txt$/;

const eventName = (event: Partial<CalendarEvent>) =>
  `"${String(event.title ?? '')}"${typeof event.startDate === 'string' && event.startDate ? ` (${showDate(event.startDate)})` : ''}`;

/** The single data file of an earlier version stands for the settings before the split. */
const fileLabel = (name: string, settings: boolean) =>
  name === LEGACY_FILE ? `קובץ הנתונים ${name}` : settings ? `קובץ ההגדרות ${name}` : `הקובץ ${name}`;

function fileProblem(file: RawFile, settings: boolean): string | null {
  const what = fileLabel(file.name, settings);
  if (file.state === 'missing') return settings ? `${what} חסר בתיקייה.` : null;
  if (file.state === 'empty') return `${what} ריק (0 בתים).`;
  if (file.state === 'damaged') return `${what} פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.`;
  if (file.state === 'unreadable') return `לא ניתן היה לקרוא את ${what}${file.error ? `: ${file.error}` : '.'}`;
  return null;
}

/**
 * The findings of the health check, from the files as read. Reports only.
 *
 * A listed events file that is missing is not a problem: a file is written only once something is
 * kept in it, so a מסגרת with no events yet has none. Checked: empty or damaged files, the same
 * event twice (in two files - left by a move between files that was cut short, harmless - or twice
 * in one), live events whose מסגרת, layer or category is gone (a day of a holidays layer has no
 * category), users whose מסגרת is gone, and - only when the folder can be listed - events files
 * and copies nothing points to. The change log and the recycle bin are not checked.
 */
export function checkHealth({ settings, files, listed }: HealthInput): HealthReport {
  const findings: Finding[] = [];
  const settingsProblem = fileProblem(settings, true);
  if (settingsProblem) findings.push({ text: settingsProblem });
  const content = settings.state === 'ok' && settings.content && typeof settings.content === 'object' ? settings.content : null;
  if (settings.state === 'ok' && (!content || !Array.isArray(content.users) || !Array.isArray(content.eventFiles))) {
    findings.push({ text: `${fileLabel(settings.name, true)} פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.` });
  }

  // Each event file's events, as they are in the file.
  const placed = new Map<string, { event: Partial<CalendarEvent>; files: string[] }>();
  for (const file of files) {
    const problem = fileProblem(file, false);
    if (problem) {
      findings.push({ text: problem });
      continue;
    }
    if (file.state !== 'ok') continue;
    if (!file.content || !Array.isArray(file.content.events)) {
      findings.push({ text: `הקובץ ${file.name} פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.` });
      continue;
    }
    for (const event of file.content.events as Partial<CalendarEvent>[]) {
      const id = String(event?.id ?? '');
      const seen = placed.get(id);
      if (seen) seen.files.push(file.name);
      else placed.set(id, { event, files: [file.name] });
    }
  }

  for (const [id, { event, files: where }] of placed) {
    if (where.length < 2) continue;
    const distinct = [...new Set(where)];
    if (distinct.length === 1) {
      const times = where.length === 2 ? 'פעמיים' : `${where.length} פעמים`;
      findings.push({ text: `המופע ${eventName(event)} מופיע ${times} בקובץ ${distinct[0]}.`, eventId: id });
    } else {
      findings.push({
        text: `המופע ${eventName(event)} שמור ביותר מקובץ אחד (${distinct.join(', ')}). זה קורה כשהעברה של מופע בין קבצים נקטעה. `
          + 'האתר מציג אותו פעם אחת, והשמירה הבאה בקובץ שממנו הועבר תסדר זאת.',
        eventId: id,
      });
    }
  }

  if (content && Array.isArray(content.users)) {
    const ids = (list: unknown) => new Set((Array.isArray(list) ? list : []).map((item: any) => String(item?.id)));
    const units = ids(content.units);
    const categories = ids(content.categories);
    // An empty or missing list means the default statuses, as when the site reads the file.
    const statuses = new Set(statusesOf({ statuses: Array.isArray(content.statuses) ? content.statuses : [] }).map((status) => String(status?.name)));
    const layers = new Map<string, any>((Array.isArray(content.layers) ? content.layers : []).map((layer: any) => [String(layer?.id), layer]));
    // Places of the list: none in files from before they existed.
    const places: any[] = Array.isArray(content.locations) ? content.locations : [];
    const placeIds = ids(places);
    for (const [id, { event }] of placed) {
      if (event.locationId && !placeIds.has(String(event.locationId))) {
        findings.push({ text: `המופע ${eventName(event)} משויך למיקום מהרשימה שאינו קיים.`, eventId: id });
      }
      if (event.layerId) {
        const layer = layers.get(String(event.layerId));
        if (!layer) {
          findings.push({ text: `המופע ${eventName(event)} שייך לשכבה שאינה קיימת.`, eventId: id });
          continue;
        }
        if (layer.kind === HOLIDAYS) continue;
      } else if (!units.has(String(event.unitId ?? ''))) {
        findings.push({ text: `המופע ${eventName(event)} שייך למסגרת שאינה קיימת.`, eventId: id });
      }
      if (!categories.has(String(event.categoryId ?? ''))) {
        findings.push({ text: `למופע ${eventName(event)} יש קטגוריה שאינה קיימת.`, eventId: id });
      }
      if (!statuses.has(String(event.status ?? ''))) {
        findings.push({ text: `למופע ${eventName(event)} יש סטטוס שאינו קיים.`, eventId: id });
      }
    }
    for (const place of places) {
      if (!units.has(String(place?.unitId ?? ''))) {
        findings.push({ text: `המיקום "${place?.name ?? ''}" שייך למסגרת שאינה קיימת.` });
      }
    }
    for (const user of content.users as any[]) {
      if (user?.unitId && !units.has(String(user.unitId))) {
        findings.push({ text: `המשתמש "${user.fullName || user.username}" (${user.username}) משויך למסגרת שאינה קיימת.` });
      }
    }
  }

  if (listed && content && Array.isArray(content.eventFiles)) {
    const named = new Set<string>([SETTINGS_FILE, ...content.eventFiles.map(String)]);
    const copies = new Set<string>((Array.isArray(content.backups) ? content.backups : []).map((backup: any) => String(backup?.name)));
    for (const name of [...listed].sort()) {
      if (name.startsWith(EVENTS_PREFIX) && name.endsWith('.txt') && !named.has(name)) {
        findings.push({ text: `הקובץ ${name} אינו בשימוש: הוא אינו ברשימת קובצי המופעים, והאתר אינו קורא אותו.` });
      } else if (COPY.test(name) && !copies.has(name)) {
        findings.push({ text: `הקובץ ${name} אינו בשימוש: הוא אינו ברשימת הגיבויים.` });
      }
    }
  }

  return { findings, unusedChecked: !!listed };
}

/** Sizes and save times of the files, from one listing of the folder or else file by file. */
async function fileInfos(storage: FolderStorage, names: string[]) {
  const listed = await storage.list().catch(() => null);
  if (listed) return { listed: true, infos: new Map(listed.map((file) => [file.name, file])) };
  const infos = await Promise.all(names.map((name) => storage.info(name, true).catch(() => null)));
  return { listed: false, infos: new Map(infos.filter((info): info is FileInfo => !!info).map((info) => [info.name, info])) };
}

/** The data panel: each data file - its size, events, last save, revision and the version that wrote it. */
export async function dataPanel(ctx: Context): Promise<DataPanel> {
  ctx.requireAdmin(await ctx.data(true));
  const files = await ctx.database.loadedFiles();
  const { listed, infos } = await fileInfos(ctx.database.storage, files.map((file) => file.name));
  return {
    listed,
    files: files.map(({ name, content, damaged }) => {
      const info = infos.get(name);
      return {
        name,
        state: damaged ? 'damaged' : content ? 'ok' : 'missing',
        size: info ? info.size : null,
        modified: info?.modified ?? '',
        events: name === SETTINGS_FILE || damaged ? null : (content && 'events' in content ? content.events.length : 0),
        revision: content ? content.revision : null,
        siteVersion: content?.siteVersion ?? '',
      };
    }),
  };
}

/** "בדיקת תקינות": reads every data file as it is in the folder and reports what looks wrong. */
export async function healthCheck(ctx: Context): Promise<HealthReport> {
  const storage = ctx.database.storage;
  const [read, listing] = await Promise.all([readRaw(storage, SETTINGS_FILE), storage.list().catch(() => null)]);
  let settings = read;
  let legacy: RawFile | null = null;
  // Before the split, the single data file of an earlier version holds everything: it is checked
  // as both the settings and the one events file (with no events files named besides it).
  if (read.state === 'missing') {
    const old = await readRaw(storage, LEGACY_FILE);
    if (old.state !== 'missing') {
      legacy = old;
      settings = old.state === 'ok' && old.content && typeof old.content === 'object' ? { ...old, content: { ...old.content, eventFiles: [] } } : old;
    }
  }
  // Who asks is checked against the settings file as read here, so that the check runs on the
  // files as they are, whatever the site's own reading of the data made of them.
  if (Array.isArray(settings.content?.users)) ctx.requireAdmin({ users: settings.content.users } as Data);
  else ctx.requireAdmin(await ctx.data(true));
  const names: string[] = settings.state === 'ok' && Array.isArray(settings.content?.eventFiles) ? settings.content.eventFiles.map(String) : [];
  const files = legacy ? (legacy.state === 'ok' ? [legacy] : []) : await Promise.all(names.map((name) => readRaw(storage, name)));
  return checkHealth({ settings, files, listed: listing && listing.map((file) => file.name) });
}
