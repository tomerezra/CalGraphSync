// Excel export and import, done in the browser. The data itself is kept in the data file; Excel is
// the way to take a copy out (to read, print or edit in bulk) and to bring bulk edits back in.
// The layout is the same as the hosted version's, so files move freely between the two.
import type { CalendarEvent } from '../types';
import { DELETED_LAYER, DELETED_UNIT, ownerLabel } from '../orphans.ts';
import { israelWallClock } from '../dates.ts';
import { linksCell, parseLinksCell } from '../links.ts';
import type { Data, StoredUser } from './database.ts';
import {
  ApiError, assertCategoryAllowed, defaultShowInGraph, DuplicateError, FIELD_LABELS, inHolidaysLayer, type Keyed, nameKey, newId, placeOf, recordChange,
  resolveBlockedUnits, shapeForLayer, statusesOf, TEXT_FIELDS, twinKey, validateEvent,
} from './rules.ts';
import { assertLocationAllowed, fitLocation } from './locations.ts';
import { audienceName, levelName } from '../audience.ts';

/** 'stamp': a saved moment (ISO time), written as a date-and-time cell in Israel time. */
type Kind = 'text' | 'date' | 'stamp' | 'bool' | 'number';
/** `wrap`: a cell of several lines (the links, one per line). */
interface Column { key: string; header: string; kind: Kind; width: number; wrap?: boolean }

const column = (key: string, header: string, kind: Kind = 'text', width = 18, wrap = false): Column => ({ key, header, kind, width, wrap });

const EVENT_COLUMNS: Column[] = [
  column('id', 'מזהה', 'text', 14),
  column('title', FIELD_LABELS.title, 'text', 32),
  column('startDate', FIELD_LABELS.startDate, 'date', 14),
  column('endDate', FIELD_LABELS.endDate, 'date', 14),
  column('startTime', FIELD_LABELS.startTime, 'text', 12),
  column('endTime', FIELD_LABELS.endTime, 'text', 12),
  column('unitId', FIELD_LABELS.unitId, 'text', 14),
  column('layerId', FIELD_LABELS.layerId, 'text', 14),
  column('categoryId', FIELD_LABELS.categoryId, 'text', 14),
  column('location', FIELD_LABELS.location, 'text', 20),
  column('description', FIELD_LABELS.description, 'text', 40),
  column('status', FIELD_LABELS.status, 'text', 12),
  column('showInGraph', FIELD_LABELS.showInGraph, 'bool', 12),
  column('blockedUnits', FIELD_LABELS.blockedUnits, 'text', 24),
  column('locked', FIELD_LABELS.locked, 'bool', 8),
  // SharePoint version: who it is shown to, in words (פנימי / the name of the unit above / כולם;
  // see audience.ts). Never read by an import.
  column('internal', 'למי מוצג', 'text', 16),
  column('createdBy', 'נוצר ע״י'),
  column('createdAt', 'נוצר בתאריך', 'stamp', 18),
  column('updatedBy', 'עודכן ע״י'),
  column('updatedAt', 'עודכן בתאריך', 'stamp', 18),
  column('version', 'גרסה', 'number', 8),
  column('unitName', 'שם מסגרת', 'text', 24),
  column('layerName', 'שם שכבה', 'text', 18),
  column('categoryName', 'שם קטגוריה', 'text', 18),
  // Added last, so that the columns before it stay where they were. Optional on import: files
  // exported before links existed do not have it.
  column('links', FIELD_LABELS.links, 'text', 40, true),
];
const UNIT_COLUMNS = [column('id', 'מזהה', 'text', 14), column('name', 'שם', 'text', 28), column('parentId', 'מזהה מסגרת אב', 'text', 16), column('color', 'צבע', 'text', 10), column('order', 'סדר תצוגה', 'number', 12), column('internalDefault', 'פנימי כברירת מחדל', 'bool', 18), column('needsApproval', 'דורשת אישור', 'bool', 14)];
const CATEGORY_COLUMNS = [column('id', 'מזהה', 'text', 14), column('name', 'שם', 'text', 24), column('color', 'צבע', 'text', 10), column('edgesOnly', 'רק תחילה וסיום', 'bool', 16)];
const LAYER_COLUMNS = [column('id', 'מזהה', 'text', 14), column('name', 'שם', 'text', 24), column('color', 'צבע', 'text', 10), column('kind', 'סוג', 'text', 10), column('editors', 'עורכים', 'text', 30), column('order', 'סדר תצוגה', 'number', 12)];
const EVENTS_SHEET = 'מופעים';
/**
 * An import must have these columns, so that a partial file can never blank out existing details.
 * The layer column is not among them: files exported before layers existed do not have it.
 */
const REQUIRED = ['id', ...TEXT_FIELDS.filter((key) => key !== 'layerId')];

async function loadExcel() {
  const module: any = await import('exceljs');
  return module.default ?? module;
}

function addSheet(workbook: any, name: string, columns: Column[], rows: Record<string, unknown>[]) {
  const sheet = workbook.addWorksheet(name, { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }] });
  sheet.columns = columns.map(({ key, header, width, kind, wrap }) => ({
    key, header, width,
    style: kind === 'date' ? { numFmt: 'dd/mm/yyyy' } : kind === 'stamp' ? { numFmt: 'dd/mm/yyyy hh:mm' } : wrap ? { alignment: { wrapText: true } } : {},
  }));
  sheet.getRow(1).font = { bold: true };
  for (const row of rows) {
    const cells: Record<string, unknown> = {};
    for (const { key, kind } of columns) {
      const value = row[key];
      if (value === undefined || value === null || value === '') cells[key] = null;
      else if (kind === 'date') {
        const [y, m, d] = String(value).split('-').map(Number);
        cells[key] = new Date(Date.UTC(y, m - 1, d));
      } else if (kind === 'stamp') {
        // Excel has no time zones and ExcelJS writes a Date's UTC parts, so the cell gets a Date whose
        // UTC parts are the Israel wall-clock time. A value that is not a time stays as it is.
        cells[key] = Number.isNaN(Date.parse(String(value))) ? value : israelWallClock(String(value));
      } else if (kind === 'bool') cells[key] = value ? 'כן' : 'לא';
      else cells[key] = value;
    }
    sheet.addRow(cells);
  }
}

/** The given events as an Excel file, with the units and categories alongside for reference. */
export async function exportWorkbook(data: Data, events: CalendarEvent[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcel();
  const units = new Map(data.units.map((unit) => [unit.id, unit]));
  const categoryNames = new Map(data.categories.map((category) => [category.id, category.name]));
  const layers = new Map(data.layers.map((layer) => [layer.id, layer]));
  const workbook = new ExcelJS.Workbook();
  // The name columns: "מסגרת שנמחקה" / "שכבה שנמחקה" when it is gone (the id columns as they are).
  addSheet(workbook, EVENTS_SHEET, EVENT_COLUMNS, events.map((event) => ({
    ...event,
    unitName: event.layerId ? (units.get(event.unitId)?.name ?? '') : ownerLabel({ unitId: event.unitId }, units, layers, true),
    layerName: event.layerId ? ownerLabel({ layerId: event.layerId }, units, layers) : '',
    categoryName: categoryNames.get(event.categoryId) ?? '',
    internal: event.layerId ? levelName('all', undefined) : audienceName(event, units),
    links: linksCell(event.links),
  })));
  // A unit never marked "דורשת אישור" has no such field: "לא".
  addSheet(workbook, 'מסגרות', UNIT_COLUMNS, data.units.map((unit) => ({ ...unit, needsApproval: unit.needsApproval === true })) as any);
  addSheet(workbook, 'קטגוריות', CATEGORY_COLUMNS, data.categories as any);
  addSheet(workbook, 'שכבות', LAYER_COLUMNS, data.layers as any);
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

function cellText(raw: unknown, kind: Kind): string {
  const value = plain(raw);
  const pad = (n: number) => String(n).padStart(2, '0');
  if (kind === 'date') {
    if (value instanceof Date) return `${value.getUTCFullYear()}-${pad(value.getUTCMonth() + 1)}-${pad(value.getUTCDate())}`;
    const dmy = String(value).trim().match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/);
    if (dmy) return `${dmy[3]}-${pad(Number(dmy[2]))}-${pad(Number(dmy[1]))}`;
  }
  return value instanceof Date ? value.toISOString() : String(value).trim();
}

export interface ImportRow { row: number; record: Record<string, string> }

/** The rows of an uploaded file's events sheet. Refuses a file that is not in the export's layout. */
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
  // Files exported when a "מסגרת" was still called "יחידה" are read by their old headers.
  for (const { header } of EVENT_COLUMNS) {
    const old = header.replace('מסגרות', 'יחידות').replace('מסגרת', 'יחידה');
    if (!position.has(header) && position.has(old)) position.set(header, position.get(old)!);
  }
  for (const { key, header } of EVENT_COLUMNS) {
    if (REQUIRED.includes(key) && !position.has(header)) {
      throw new ApiError(400, `העמודה "${header}" חסרה בגיליון "${EVENTS_SHEET}"`);
    }
  }

  const rows: ImportRow[] = [];
  sheet.eachRow((row: any, rowNumber: number) => {
    if (rowNumber === 1) return;
    const record: Record<string, string> = {};
    for (const { key, header, kind } of EVENT_COLUMNS) {
      const index = position.get(header);
      // A column the file does not have is left out, to tell "no column" from "empty cell".
      if (index === undefined && (key === 'blockedUnits' || key === 'layerId' || key === 'locked' || key === 'links')) continue;
      // Whether an event is internal is set on the site; an import leaves it as it is.
      if (key === 'internal') continue;
      record[key] = index === undefined ? '' : cellText(row.getCell(index).value, kind === 'bool' || kind === 'stamp' ? 'text' : kind);
    }
    // Rows without an id are new events; rows with nothing in them are skipped.
    if (TEXT_FIELDS.some((key) => record[key])) rows.push({ row: rowNumber, record });
  });
  return rows;
}

export interface ImportReport {
  added: number;
  invalid: { row: number; title: string; error: string }[];
}

/** Why a row whose event is already on the site is skipped: an import only adds new events. */
export const ALREADY_THERE = 'המופע כבר קיים, הייבוא מוסיף רק מופעים חדשים';
/** Why a row whose event is in the recycle bin is skipped. */
export const IN_RECYCLE_BIN = 'המופע נמחק, אפשר לשחזר אותו מסל המחזור';

/**
 * Works out which rows would add events and - unless `dryRun` - adds them to `data`. An import only
 * adds: a row whose event is already on the site, or in the recycle bin, is skipped (listed with its
 * reason); nothing is changed or deleted.
 *
 * `fresh`: the ids the import itself gave its rows (rows without an id, and rows whose id was not
 * known; see importFile). Such an event found on the site was added by this same import, in a save
 * that was cut short and is now made again - it counts as added, and is not added twice.
 *
 * `binSince`: a recycle-bin record deleted before this moment has expired (it is no longer shown in
 * the bin), so its row counts as unknown (chosen outside the change; see binSince in events.ts).
 */
export function importRows(
  rows: ImportRow[], data: Data, importer: StoredUser, dryRun: boolean, fresh: ReadonlySet<string> = new Set(), binSince = '',
): ImportReport {
  const username = importer.username;
  const hasBlockedColumn = rows.some(({ record }) => record.blockedUnits !== undefined);
  const report: ImportReport = { added: 0, invalid: [] };
  const existing = new Set(data.events.map((event) => event.id));
  const binned = new Set(data.deleted.filter((record) => record.deletedAt > binSince).map((record) => record.event.id));
  const seen = new Set<string>();
  const now = new Date().toISOString();
  // The events as the import leaves them (also in a dry run), to find the same event twice - in the
  // folder or in the file (see twinKey): the ids of each key, and the row of each event from the file.
  const current = new Map<string, Keyed>(data.events.map((event) => [event.id, event]));
  const twins = new Map<string, Set<string>>();
  const keep = (event: Keyed) => {
    const key = twinKey(event);
    if (!twins.has(key)) twins.set(key, new Set());
    twins.get(key)!.add(event.id);
  };
  data.events.forEach(keep);
  const rowOf = new Map<string, number>();
  // An id is what counts; a name is accepted when the id is missing and the name is unambiguous.
  const resolve = (id: string, name: string, items: { id: string; name: string }[]) => {
    if (items.some((item) => item.id === id)) return id;
    // "מסגרת שנמחקה" / "שכבה שנמחקה" (see exportWorkbook) names nothing, even if something is called so.
    const named = name && name !== DELETED_UNIT && name !== DELETED_LAYER ? items.filter((item) => item.name === name) : [];
    return named.length === 1 ? named[0].id : id;
  };

  for (const { row, record } of rows) {
    try {
      const id = record.id || newId('E');
      if (seen.has(id)) throw new ApiError(400, 'המזהה מופיע בקובץ יותר מפעם אחת');
      seen.add(id);
      if (existing.has(id)) {
        if (!fresh.has(id)) throw new ApiError(400, ALREADY_THERE);
        // Added by this import already (see above).
        rowOf.set(id, row);
        report.added += 1;
        continue;
      }
      if (binned.has(id)) throw new ApiError(400, IN_RECYCLE_BIN);

      const fields: any = Object.fromEntries(TEXT_FIELDS.map((key) => [key, record[key] ?? '']));
      fields.endDate ||= fields.startDate;
      fields.status ||= statusesOf(data)[0].name;
      fields.layerId = fields.layerId || record.layerName ? resolve(fields.layerId, record.layerName ?? '', data.layers) : '';
      fields.unitId = fields.layerId ? '' : resolve(fields.unitId, record.unitName, data.units);
      fields.categoryId = resolve(fields.categoryId, record.categoryName, data.categories);
      const graph = (record.showInGraph ?? '').toLowerCase();
      fields.showInGraph = ['כן', 'true'].includes(graph) || (!['לא', 'false'].includes(graph) && defaultShowInGraph(fields));
      // One link per line; a file without the column (exported before links existed) adds none.
      fields.links = parseLinksCell(record.links ?? '');
      // SharePoint version: in a category that needs a place, a place named as one of the list is
      // booked there (Excel has the name only); any other name stays typed text.
      const category = data.categories.find((candidate) => candidate.id === fields.categoryId);
      const place = category?.needsLocation && fields.location ? data.locations.find((location) => nameKey(location.name) === nameKey(fields.location)) : undefined;
      if (place) fields.locationId = place.id;
      shapeForLayer(fields, data);
      fitLocation(fields, data);
      validateEvent(fields, data);
      // A category of another מסגרת is skipped, with the reason (see assertCategoryAllowed).
      assertCategoryAllowed(data, fields);
      // So is a row without the place its category needs, or at a place of the list without both times.
      assertLocationAllowed(data, fields);
      fields.locked = ['כן', 'true'].includes((record.locked ?? '').toLowerCase());
      // Whether an event is internal is set on the site.
      fields.internal = false;
      fields.blockedUnits = resolveBlockedUnits(importer, data.units, hasBlockedColumn ? record.blockedUnits : undefined, '');
      // A day of a holidays layer blocks nothing; an events layer's event may (an import is an administrator's).
      if (inHolidaysLayer(data, fields)) fields.blockedUnits = '';
      // The same event twice in one unit or layer is skipped.
      const candidate: Keyed = { ...fields, id };
      const twin = [...(twins.get(twinKey(candidate)) ?? [])][0];
      // A twin new from this file is named by its row; one already in the folder, by its unit or layer.
      if (twin && rowOf.has(twin)) throw new ApiError(400, `מופע זהה מופיע כבר בקובץ, בשורה ${rowOf.get(twin)}.`);
      if (twin) throw new DuplicateError(placeOf(data, current.get(twin)!), false);
      keep(candidate);
      current.set(id, candidate);
      rowOf.set(id, row);

      report.added += 1;
      if (dryRun) continue;
      const event: CalendarEvent = { ...fields, id, createdBy: username, createdAt: now, updatedBy: username, updatedAt: now, version: 1 };
      data.events.push(event);
      recordChange(data, username, 'יצירה', null, event);
    } catch (error) {
      if (!(error instanceof ApiError)) throw error;
      report.invalid.push({ row, title: record.title ?? '', error: error.message });
    }
  }
  return report;
}
