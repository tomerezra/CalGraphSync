// SharePoint version: the Excel events tool, done in the browser. The file holds events only, in
// eight columns; every fixed value (the מסגרת or layer, the category, the type) is chosen from a
// list kept on a hidden sheet. The exported file is also the form of the import: fill in rows (in an
// empty file or an exported one) and import them. An import only adds new events; each row it
// cannot add is skipped with its reason.
import { type CalendarEvent, HOLIDAYS } from '../types.ts';
import type { Data, StoredUser } from './database.ts';
import {
  ADMIN, ancestorDuplicate, ApiError, assertCanEditUnit, assertCategoryAllowed, assertNotBlocked, defaultShowInGraph,
  DuplicateError, nameKey, placeOf, recordChange, statusesOf, twinKey, validateEvent,
} from './rules.ts';
import { assertLocationAllowed, assertLocationChoosable } from './locations.ts';
import { assertNoApprovalNeeded } from './approval.ts';
import { categoryAllowed } from '../categoryScope.ts';
import { isSeniors, PARENT_AUDIENCE, parentUnitOf, PUBLIC_NAME, SENIORS_AUDIENCE, SENIORS_NAME, termName, termOf } from '../audience.ts';
import { audienceByDefault } from '../units.ts';
import { DELETED_LAYER, DELETED_UNIT } from '../orphans.ts';
import { excelOwners, LAYER_PREFIX, PATH_SEPARATOR, unitPathNames } from '../excelTool.ts';

export const EVENTS_SHEET = 'מופעים';
/** The hidden sheet of the lists the dropdowns offer. */
export const LISTS_SHEET = 'רשימות';

/** The file's columns, in their order. */
export const COLUMNS = [
  { key: 'title', header: 'כותרת', width: 32 },
  { key: 'startDate', header: 'תאריך התחלה', width: 14 },
  { key: 'endDate', header: 'תאריך סיום', width: 14 },
  { key: 'startTime', header: 'שעת התחלה', width: 12 },
  { key: 'endTime', header: 'שעת סיום', width: 12 },
  { key: 'owner', header: 'מסגרת / שכבה', width: 30 },
  { key: 'category', header: 'קטגוריה', width: 20 },
  { key: 'type', header: 'סוג מופע', width: 16 },
] as const;
type Key = (typeof COLUMNS)[number]['key'];

/** The dropdowns reach this row at least (or 1000 rows past the exported ones). */
export const DROPDOWN_ROWS = 2000;

/** A file of the layout used before the tool (an id column, or columns missing). */
export const OLD_FORMAT = 'הקובץ בפורמט ישן. יש לייצא קובץ חדש מהאתר ולהעתיק אליו את השורות.';
/** Why a row whose event is already on the site is skipped: an import only adds new events. */
export const ALREADY_THERE = 'המופע כבר קיים, הייבוא מוסיף רק מופעים חדשים';
/** Why a row whose event is in a recycle bin is skipped. */
export const IN_RECYCLE_BIN = 'המופע נמחק, מי שמחק אותו יכול לשחזר אותו מסל המחזור';
export const UNIT_NOT_FOUND = 'המסגרת לא נמצאה';
export const LAYER_NOT_FOUND = 'השכבה לא נמצאה';
export const NO_OWNER = 'חובה לבחור שכבה או מסגרת';
export const HOLIDAYS_LAYER = 'לא ניתן לייבא מופעים לשכבת חגים';
export const NO_LAYER_RIGHTS = 'אין הרשאה לייבא מופעים לשכבה';
export const NO_CATEGORY = 'חובה לבחור קטגוריה';
export const CATEGORY_NOT_FOUND = 'הקטגוריה אינה קיימת';
export const BAD_TYPE = 'סוג המופע אינו תקין';
export const LOCAL_IN_TOP = 'במסגרת עליונה אין מופע "מקומי". יש לבחור "משותף", "ציבורי רגיל" או "ציבורי בכירים"';
export const IN_FILE_TWICE = (row: number) => `מופע זהה מופיע כבר בקובץ, בשורה ${row}.`;
/** What Excel says when a value typed into a dropdown column is not on its list. */
export const NOT_ON_LIST = 'יש לבחור ערך מהרשימה';

// "ציבורי בכירים" last. Files of earlier versions may say "ציבורי (כולם)" or "ציבורי" for the usual
// public, and "ציבורי – בכירים" (see audienceOfType).
const TYPES = [termName('local'), termName('shared'), PUBLIC_NAME, SENIORS_NAME];
/** A type as typed: any dash (or none) between two words is a space ("ציבורי – בכירים" is "ציבורי בכירים"). */
const typeKey = (key: string) => key.replace(/\s*[-–—־]\s*/g, ' ');
/** The usual public as typed, now and in files of earlier versions. */
const PUBLIC_KEYS = new Set([PUBLIC_NAME, 'ציבורי (כולם)', 'ציבורי'].map((name) => typeKey(nameKey(name))));

async function loadExcel() {
  const module: any = await import('exceljs');
  return module.default ?? module;
}

const pad = (n: number) => String(n).padStart(2, '0');

/** A date cell: Excel keeps no time zone, so the cell's UTC parts are the day. */
const dateCell = (value: string) => {
  const [y, m, d] = value.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d));
};
/** A time cell: a time of Excel's day zero (30.12.1899), shown as "08:30". */
const timeCell = (value: string) => {
  const [h, m] = value.split(':').map(Number);
  return new Date(Date.UTC(1899, 11, 30, h, m));
};

/** What the file offers in its dropdowns, for this user. */
export function excelLists(data: Data, user: StoredUser) {
  const owners = excelOwners(user, data.units, data.layers);
  const ownUnits = owners.units.map((unit) => unit.id);
  // Not the categories that need a place (the file has none); for an editor, only those allowed
  // in at least one of their מסגרות.
  const categories = data.categories
    .filter((category) => !category.needsLocation)
    .filter((category) => user.role === ADMIN || ownUnits.some((unitId) => categoryAllowed(category, unitId, data.units)))
    .map((category) => category.name);
  // Layers always come before מסגרות in the dropdown.
  return { owners, ownerLabels: [...owners.layers.map((layer) => layer.label), ...owners.units.map((unit) => unit.label)], categories };
}

/**
 * The events as an Excel file (none: the empty file for an import), with the dropdowns of this
 * user's lists.
 */
export async function eventsWorkbook(data: Data, user: StoredUser, events: CalendarEvent[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcel();
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(EVENTS_SHEET, { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }] });
  sheet.columns = COLUMNS.map(({ key, header, width }) => ({
    key, header, width,
    style: key.endsWith('Date') ? { numFmt: 'dd/mm/yyyy' } : key.endsWith('Time') ? { numFmt: 'hh:mm' } : {},
  }));
  sheet.getRow(1).font = { bold: true };

  const units = new Map(data.units.map((unit) => [unit.id, unit]));
  const layers = new Map(data.layers.map((layer) => [layer.id, layer]));
  const categories = new Map(data.categories.map((category) => [category.id, category.name]));
  for (const event of events) {
    sheet.addRow({
      title: event.title,
      startDate: dateCell(event.startDate),
      endDate: dateCell(event.endDate),
      startTime: event.startTime ? timeCell(event.startTime) : null,
      endTime: event.endTime ? timeCell(event.endTime) : null,
      owner: event.layerId ? `${LAYER_PREFIX}${layers.get(event.layerId)?.name ?? ''}` : unitPathNames(units, event.unitId).join(PATH_SEPARATOR),
      category: categories.get(event.categoryId) ?? null,
      // A layer's event is everyone's.
      type: event.layerId ? PUBLIC_NAME : isSeniors(event) && termOf(event, units) === 'all' ? SENIORS_NAME : termName(termOf(event, units)),
    });
  }

  const lists = excelLists(data, user);
  const listsSheet = workbook.addWorksheet(LISTS_SHEET, { state: 'veryHidden' });
  const columns: [string, string[]][] = [['A', lists.ownerLabels], ['B', lists.categories], ['C', TYPES]];
  columns.forEach(([letter, values]) => values.forEach((value, index) => {
    listsSheet.getCell(`${letter}${index + 1}`).value = value;
  }));
  const lastRow = Math.max(DROPDOWN_ROWS, events.length + 1 + 1000);
  const targets: Record<string, string> = { A: 'F', B: 'G', C: 'H' };
  for (const [letter, values] of columns) {
    // A list with nothing in it would make a dropdown that refuses everything: none then.
    if (!values.length) continue;
    sheet.dataValidations.add(`${targets[letter]}2:${targets[letter]}${lastRow}`, {
      type: 'list',
      allowBlank: true,
      formulae: [`'${LISTS_SHEET}'!$${letter}$1:$${letter}$${values.length}`],
      showErrorMessage: true,
      error: NOT_ON_LIST,
    });
  }
  return workbook.xlsx.writeBuffer();
}

// Cells may hold rich text, hyperlinks or formulas when the file was edited by hand.
function plain(value: any): any {
  if (value == null) return '';
  if (value instanceof Date) return value;
  if (typeof value === 'object') {
    if (Array.isArray(value.richText)) return value.richText.map((part: any) => part.text).join('');
    if ('result' in value) return plain(value.result);
    if ('text' in value) return plain(value.text);
    return '';
  }
  return value;
}

/** A date cell (or "31/12/2026", "2026-12-31", or a day number) as YYYY-MM-DD; anything else as typed. */
export function dateText(raw: unknown): string {
  const value = plain(raw);
  if (value instanceof Date) return `${value.getUTCFullYear()}-${pad(value.getUTCMonth() + 1)}-${pad(value.getUTCDate())}`;
  if (typeof value === 'number' && value > 0) return dateText(new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86_400_000));
  const text = String(value).trim();
  const dmy = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
  if (dmy) return `${dmy[3]}-${pad(Number(dmy[2]))}-${pad(Number(dmy[1]))}`;
  const ymd = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (ymd) return `${ymd[1]}-${pad(Number(ymd[2]))}-${pad(Number(ymd[3]))}`;
  return text;
}

/** A time cell (or "8:30", "08:30:00", or a part of a day) as HH:MM; anything else as typed. */
export function timeText(raw: unknown): string {
  const value = plain(raw);
  const DAY = 24 * 60;
  const ofMinutes = (minutes: number) => {
    const inDay = ((minutes % DAY) + DAY) % DAY;
    return `${pad(Math.floor(inDay / 60))}:${pad(inDay % 60)}`;
  };
  // Excel keeps a time as a part of a day; read back as a moment, it may be a millisecond off. A
  // date with a time keeps the time.
  if (value instanceof Date) return ofMinutes(Math.round((value.getTime() - Date.UTC(1899, 11, 30)) / 60_000));
  if (typeof value === 'number' && value >= 0 && value < 1) return ofMinutes(Math.round(value * DAY));
  const text = String(value).trim();
  const typed = text.match(/^(\d{1,2})[:.](\d{2})(?::\d{2})?$/);
  if (typed && Number(typed[1]) < 24 && Number(typed[2]) < 60) return `${pad(Number(typed[1]))}:${typed[2]}`;
  return text;
}

export type ImportRecord = Record<Key, string>;
export interface ImportRow { row: number; record: ImportRecord }

/** The rows of an uploaded file. Refuses a file that is not in the tool's layout. */
export async function readImport(file: ArrayBuffer): Promise<ImportRow[]> {
  const ExcelJS = await loadExcel();
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(file);
  } catch {
    throw new ApiError(400, 'הקובץ אינו קובץ אקסל תקין');
  }
  const sheet = workbook.getWorksheet(EVENTS_SHEET);
  if (!sheet) throw new ApiError(400, `הגיליון "${EVENTS_SHEET}" חסר בקובץ`);

  const position = new Map<string, number>();
  sheet.getRow(1).eachCell((cell: any, index: number) => position.set(String(plain(cell.value)).trim(), index));
  if (position.has('מזהה') || COLUMNS.some(({ header }) => !position.has(header))) throw new ApiError(400, OLD_FORMAT);

  const rows: ImportRow[] = [];
  sheet.eachRow((row: any, rowNumber: number) => {
    if (rowNumber === 1) return;
    const cell = (key: Key) => row.getCell(position.get(COLUMNS.find((column) => column.key === key)!.header)).value;
    const record = {} as ImportRecord;
    for (const { key } of COLUMNS) {
      const raw = cell(key);
      record[key] = key.endsWith('Date') ? dateText(raw) : key.endsWith('Time') ? timeText(raw) : String(plain(raw)).trim();
    }
    // Rows with nothing in them are left out.
    if (COLUMNS.some(({ key }) => record[key])) rows.push({ row: rowNumber, record });
  });
  return rows;
}

export interface ImportReport {
  added: number;
  invalid: { row: number; title: string; error: string }[];
}

const fail = (message: string): never => {
  throw new ApiError(400, message);
};

const realDate = (value: string) => /^\d{4}-\d{2}-\d{2}$/.test(value) && dateText(new Date(`${value}T00:00:00Z`)) === value;

const normalPath = (text: string) => nameKey(text.split('/').map((part) => part.trim()).join(PATH_SEPARATOR));

/**
 * The מסגרת or layer a row names (by its path, or by a name no other מסגרת has). Only those that
 * exist: a deleted one is not found. "מסגרת שנמחקה" / "שכבה שנמחקה" (how the site shows a deleted
 * one) name nothing - not even a מסגרת or layer that happens to be called so.
 */
function ownerOf(data: Data, text: string): { unitId: string; layerId: string } {
  if (!text) fail(NO_OWNER);
  const placeholder = (name: string) => [DELETED_UNIT, DELETED_LAYER].some((words) => nameKey(words) === nameKey(name));
  if (placeholder(text)) fail(nameKey(text) === nameKey(DELETED_LAYER) ? LAYER_NOT_FOUND : UNIT_NOT_FOUND);
  if (text.startsWith(LAYER_PREFIX.trim())) {
    const name = nameKey(text.slice(LAYER_PREFIX.trim().length));
    if (placeholder(name)) fail(LAYER_NOT_FOUND);
    const layer = data.layers.find((candidate) => nameKey(candidate.name) === name) ?? fail(LAYER_NOT_FOUND);
    if (layer.kind === HOLIDAYS) fail(HOLIDAYS_LAYER);
    return { unitId: '', layerId: layer.id };
  }
  const units = new Map(data.units.map((unit) => [unit.id, unit]));
  if (text.split('/').some(placeholder)) fail(UNIT_NOT_FOUND);
  const wanted = normalPath(text);
  const byPath = data.units.filter((unit) => nameKey(unitPathNames(units, unit.id).join(PATH_SEPARATOR)) === wanted);
  const byName = data.units.filter((unit) => nameKey(unit.name) === nameKey(text));
  const found = byPath.length === 1 ? byPath[0] : byName.length === 1 ? byName[0] : fail(UNIT_NOT_FOUND);
  return { unitId: found.id, layerId: '' };
}

/**
 * "מקומי" / "משותף" / "ציבורי רגיל" / "ציבורי בכירים" as the saved level (and the older words of the
 * usual public, "ציבורי (כולם)" or "ציבורי", and "ציבורי – בכירים"); blank: the מסגרת's default, as a
 * new event on the site.
 */
function audienceOfType(data: Data, unitId: string, type: string): Pick<CalendarEvent, 'internal' | 'audience'> {
  const units = new Map(data.units.map((unit) => [unit.id, unit]));
  const top = !parentUnitOf(units, unitId);
  const key = nameKey(type);
  if (!key) {
    const start = audienceByDefault(units, unitId);
    return start.audience ? { internal: false, audience: PARENT_AUDIENCE } : { internal: start.internal };
  }
  if (key === nameKey(termName('local'))) return top ? fail(LOCAL_IN_TOP) : { internal: true };
  if (key === nameKey(termName('shared'))) return top ? { internal: true } : { internal: false, audience: PARENT_AUDIENCE };
  if (PUBLIC_KEYS.has(typeKey(key))) return { internal: false };
  if (typeKey(key) === typeKey(nameKey(SENIORS_NAME))) return { internal: false, audience: SENIORS_AUDIENCE };
  return fail(BAD_TYPE);
}

/**
 * Works out which rows add events, and adds them to `data` (in a dry run, `data` is a copy). An
 * import only adds: a row that cannot be added is skipped, listed with its reason; nothing is
 * changed or deleted. Each row's id (`id`) and the time (`now`) are chosen outside the change, so a
 * save that was cut short and made again finds the events it already added (they count as added,
 * once). `binSince`: a recycle-bin record deleted before it no longer counts (see binSince).
 *
 * The checks, in order: the row's own fields (title, dates, מסגרת or layer); the same event already
 * there (first, so an exported row left as it is always says so); in a recycle bin; the category
 * found; the type; the times (validateEvent); the user's right to the מסגרת or layer; the category
 * allowed in it; a category that needs a place; the same event in a מסגרת above; approval and
 * blocked dates as the site would ask of this user; the same event earlier in the file.
 */
export function importRows(
  rows: (ImportRow & { id: string })[], data: Data, user: StoredUser, dryRun: boolean, binSince: string, now: string,
): ImportReport {
  const report: ImportReport = { added: 0, invalid: [] };
  const twins = new Map<string, string[]>();
  const keep = (event: CalendarEvent) => twins.set(twinKey(event), [...(twins.get(twinKey(event)) ?? []), event.id]);
  data.events.forEach(keep);
  const binned = new Set(data.deleted.filter((record) => record.deletedAt > binSince).map((record) => twinKey(record.event)));
  /** The row of each event this import added. */
  const rowOf = new Map<string, number>();
  const status = statusesOf(data)[0]?.name ?? '';

  for (const { row, record, id } of rows) {
    try {
      // Made again after a save that was cut short: added already.
      if (data.events.some((event) => event.id === id)) {
        rowOf.set(id, row);
        report.added += 1;
        continue;
      }
      const title = record.title;
      if (!title) fail('חובה למלא כותרת');
      const startDate = record.startDate;
      const endDate = record.endDate || startDate;
      if (!realDate(startDate)) fail('תאריך התחלה אינו תקין');
      if (!realDate(endDate)) fail('תאריך סיום אינו תקין');
      if (endDate < startDate) fail('תאריך הסיום לפני תאריך ההתחלה');
      const owner = ownerOf(data, record.owner);
      const event: CalendarEvent = {
        id, title, startDate, endDate, startTime: record.startTime, endTime: record.endTime, ...owner,
        categoryId: '', location: '', description: '', status, showInGraph: defaultShowInGraph({ startDate, endDate }),
        blockedUnits: '', locked: false, internal: false, links: [],
        createdBy: user.username, createdAt: now, updatedBy: user.username, updatedAt: now, version: 1,
      } as CalendarEvent;

      const same = twins.get(twinKey(event)) ?? [];
      const there = same.find((other) => !rowOf.has(other));
      if (there) fail(ALREADY_THERE);
      if (binned.has(twinKey(event))) fail(IN_RECYCLE_BIN);

      if (!record.category) fail(NO_CATEGORY);
      const category = data.categories.find((candidate) => nameKey(candidate.name) === nameKey(record.category)) ?? fail(CATEGORY_NOT_FOUND);
      event.categoryId = category.id;
      // A layer's event is everyone's: its type is not read.
      if (!event.layerId) Object.assign(event, audienceOfType(data, event.unitId, record.type));
      if (!event.audience) delete event.audience;

      validateEvent(event, data);
      if (event.layerId) {
        if (user.role !== ADMIN) fail(NO_LAYER_RIGHTS);
      } else {
        assertCanEditUnit(user, data.units, event.unitId);
      }
      assertCategoryAllowed(data, event);
      // A category that needs a place: the file has none.
      assertLocationAllowed(data, event);
      assertLocationChoosable(data, event);
      // The same event in a מסגרת above: skipped for everyone, naming that מסגרת.
      const above = ancestorDuplicate(data, event);
      if (above) throw new DuplicateError(placeOf(data, { ...event, layerId: '', unitId: above }), true);
      // A מסגרת that needs approval - only when the site would ask this user for it.
      assertNoApprovalNeeded(user, data, null, event);
      // Blocked dates (editors only, as on the site).
      assertNotBlocked(user, data, event);
      const inFile = same.find((other) => rowOf.has(other));
      if (inFile) fail(IN_FILE_TWICE(rowOf.get(inFile)!));

      data.events.push(event);
      keep(event);
      rowOf.set(id, row);
      report.added += 1;
      if (!dryRun) recordChange(data, user.username, 'יצירה', null, event);
    } catch (error) {
      if (!(error instanceof ApiError)) throw error;
      report.invalid.push({ row, title: record.title ?? '', error: error.message });
    }
  }
  return report;
}
