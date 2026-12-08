// Reading the data files: each file decoded, with what later versions added filled in for data
// saved by earlier ones.
import {
  type CalendarEvent, type Category, LOCAL_PLACE, type Location, PUBLIC_PLACE, SHARED_PLACE, type SiteSettings, type Space, type Stay, type Unit,
} from '../types.ts';
import { byId } from '../helpers.ts';
import { applyColors } from '../palette.ts';
import { migrateColors, needsColorMigration } from '../colorMigration.ts';
import { unitLevel } from '../units.ts';
import { StorageError } from './storage.ts';
import { type Bookkeeping, type Data, emptyData, type EventsContent, type SettingsContent, type SpacesContent } from './dataModel.ts';

/**
 * A data file that is not JSON at all: the file itself is damaged (an events file, when the
 * settings file read fine in the same look, is left out; see Database.loadFiles). A sign-in or
 * error page served instead of the file - redirected, or as HTML - is told apart before decoding
 * (SignedOutError in storage.ts), so it never lands here. Never taken for a network failure.
 */
export class UnreadableFileError extends StorageError {
  constructor() {
    super('קובץ הנתונים אינו קריא. יש לפנות למנהל המערכת.', 0, false);
  }
}

/**
 * The file's JSON: `json` when the storage already read it (see StoredFile.json - it is then not
 * read a second time), else the text read now.
 */
export function parseFile(text: string, json?: unknown): any {
  if (json !== undefined) return json;
  try {
    return JSON.parse(text);
  } catch {
    throw new UnreadableFileError();
  }
}

/** A data file that is not in the expected shape: never taken for a network failure (`network` stays false). */
export class DamagedFileError extends StorageError {
  constructor() {
    super('קובץ הנתונים פגום. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.', 0, false);
  }
}

const damaged = () => new DamagedFileError();

/** Whether a failure is a file that was read but could not be decoded (not JSON, or the wrong shape). */
export const undecodable = (error: unknown) => error instanceof DamagedFileError || error instanceof UnreadableFileError;

// ---------- the shape of the items inside a file ----------
// A file whose top level is right can still hold an item that is not: one null, a list that is not
// one, a text that is an object (edited by hand, say). Such a file is damaged as a whole (never its
// bad items quietly dropped, which the next save would make final): an events file is then left out
// alone (see Database.loadFiles), the settings file stops the site. Only what valid data never holds
// is refused - a field missing (from before it existed) is fine; one that is there must be of its kind.

const isRecord = (value: unknown): boolean => typeof value === 'object' && value !== null && !Array.isArray(value);

/** Throws DamagedFileError unless `item` is an object whose `required` fields are texts and `texts` fields, where present, too. */
function checkRecord(item: unknown, required: readonly string[], texts: readonly string[] = []): asserts item is Record<string, any> {
  if (!isRecord(item)) throw damaged();
  const record = item as Record<string, unknown>;
  for (const field of required) if (typeof record[field] !== 'string') throw damaged();
  for (const field of texts) if (record[field] !== undefined && typeof record[field] !== 'string') throw damaged();
}

/** A list (when `optional`, also none at all) whose every item passes `check`. */
function checkList(list: unknown, check: (item: unknown) => void, optional = true) {
  if (list === undefined && optional) return;
  if (!Array.isArray(list)) throw damaged();
  list.forEach(check);
}

const textList = (item: unknown) => {
  if (typeof item !== 'string') throw damaged();
};

const EVENT_TEXTS = [
  'title', 'startDate', 'endDate', 'startTime', 'endTime', 'unitId', 'layerId', 'categoryId', 'location', 'locationId',
  'description', 'status', 'blockedUnits', 'audience', 'createdBy', 'createdAt', 'updatedBy', 'updatedAt', 'updatedByName', 'createdByName',
] as const;

function checkEvent(event: unknown) {
  checkRecord(event, ['id'], EVENT_TEXTS);
  checkList(event.links, (link) => checkRecord(link, [], ['url', 'name']));
}

function checkChange(change: unknown) {
  checkRecord(change, ['time'], [
    'user', 'userName', 'action', 'eventId', 'title', 'unitId', 'layerId', 'startDate', 'endDate', 'approvedFor', 'approvedForName', 'audience',
  ]);
  checkList(change.changed, textList);
}

function checkRequest(request: unknown) {
  checkRecord(request, ['id', 'time'], [
    'subject', 'targetId', 'action', 'note', 'user', 'userName', 'status', 'decidedBy', 'decidedAt', 'reason', 'title', 'unitId', 'layerId',
    'startDate', 'endDate', 'toUnit', 'blockers', 'blockedBy', 'stepNote', 'warning',
  ]);
  for (const field of ['changes', 'before']) if (request[field] !== undefined && request[field] !== null && !isRecord(request[field])) throw damaged();
  checkList(request.steps, (step) => checkRecord(step, [], ['unitId', 'approvedBy', 'approvedAt']));
}

function checkDeleted(record: unknown) {
  checkRecord(record, ['deletedAt'], ['deletedBy']);
  checkEvent(record.event);
}

/** What every file carries (see Bookkeeping): `writes`, when there, is a list of texts. */
const checkBookkeeping = (data: Record<string, unknown>) => checkList(data.writes, textList);

/** The items of an events file (or of the whole data: a backup, the single file of earlier versions). */
function checkEventsItems(data: Record<string, unknown>) {
  checkBookkeeping(data);
  checkList(data.events, checkEvent, false);
  checkList(data.changes, checkChange);
  checkList(data.requests, checkRequest);
  checkList(data.deleted, checkDeleted);
}

/** The items of the settings (or of the whole data). */
function checkSettingsItems(data: Record<string, unknown>) {
  checkBookkeeping(data);
  checkList(data.users, (user) => {
    checkRecord(user, ['id', 'username'], ['fullName', 'role', 'unitId', 'passwordHash', 'lastLoginAt']);
    if (user.defaultFilter !== undefined && !isRecord(user.defaultFilter)) throw damaged();
  }, false);
  checkList(data.units, (unit) => checkRecord(unit, ['id'], ['name', 'parentId', 'color', 'icon', 'occupancyColor']));
  checkList(data.categories, (category) => checkRecord(category, ['id'], ['name', 'color']));
  checkList(data.statuses, (status) => checkRecord(status, ['id'], ['name', 'color']));
  checkList(data.layers, (layer) => checkRecord(layer, ['id'], ['name', 'color', 'kind', 'editors', 'icon']));
  checkList(data.backups, (backup) => checkRecord(backup, ['name'], ['savedAt', 'label']));
  // Places and spaces: a list that is not one counts as none, as before (see fillLocations, fillSpaces).
  for (const list of [data.locations, data.spaces]) {
    if (Array.isArray(list)) list.forEach((item) => checkRecord(item, [], ['name', 'unitId', 'classification']));
  }
  if (data.settings !== undefined && !isRecord(data.settings)) throw damaged();
  if (isRecord(data.settings)) checkRecord(data.settings, [], ['siteName', 'siteLogo', 'occupancyColor']);
}

/**
 * Runs `decodeItems` on a file whose items passed their checks: anything that still fails while
 * filling in (a shape no check foresaw) is a damaged file too, never a failure of the site.
 */
function decoded<T>(decodeItems: () => T): T {
  try {
    return decodeItems();
  } catch (error) {
    if (error instanceof StorageError) throw error;
    throw damaged();
  }
}

const fillEvent = (event: CalendarEvent): CalendarEvent => ({
  ...event, blockedUnits: event.blockedUnits ?? '', layerId: event.layerId ?? '', locked: event.locked === true,
});

/**
 * Fills in what later versions of the site added to the settings, for data saved by earlier ones.
 * Data saved before the colour table is moved to it (migrateColors) - judged by the settings as
 * found in the file itself, since the filled-in settings take the blank site's fields; then the
 * colours of layers and units are made to follow the table (applyColors). Both the same way on
 * every page, so nothing is written until the settings file is saved anyway.
 */
function fillSettings<T extends Partial<SettingsContent>>(data: T) {
  const fields = fillSettingsFields(data);
  const filled = needsColorMigration(data.settings) ? migrateColors(fields) : fields;
  return { ...filled, ...applyColors(filled.units, filled.layers) };
}

/**
 * The site settings as read, without those the site no longer has: `pinTopUnits` (freezing the top
 * units in the yearly graph, an administrator's setting until each user chose their own frozen
 * rows) is dropped quietly, and leaves the file with its next save.
 */
function withoutRetired(settings: Partial<SiteSettings> & { pinTopUnits?: unknown } | undefined): Partial<SiteSettings> {
  const { pinTopUnits: _retired, ...kept } = settings ?? {};
  return kept;
}

function fillSettingsFields<T extends Partial<SettingsContent>>(given: T) {
  const blank = emptyData();
  // The places and spaces are filled in below (none: no field).
  const { locations: _places, spaces: _spaces, ...data } = given;
  return {
    ...data,
    // The editor role was called "עורך יחידה" before "יחידה" was renamed to "מסגרת".
    users: (data.users ?? []).map((user) => (user.role === 'עורך יחידה' ? { ...user, role: 'עורך מסגרת' } : user)),
    categories: fillCategories(data.categories ?? blank.categories, data.units ?? blank.units),
    units: fillUnits(data.units ?? blank.units),
    statuses: data.statuses?.length ? data.statuses : blank.statuses,
    settings: { ...blank.settings, ...withoutRetired(data.settings) },
    layers: (data.layers ?? []).map((layer) => ({ ...layer, icon: layer.icon ?? '' })),
    // None: no field, as the files keep it (see placesOf in dataFiles.ts); the data gets [] (emptyData).
    ...fillLocations(given.locations),
    ...fillSpaces(given.spaces),
    backups: data.backups ?? [],
  };
}

/**
 * The places as read: none in files from before places existed (a list that is not one counts as
 * none). A place without a classification (from before it existed), or with one not known, is left
 * without it - "ציבורי" (see classificationOf); the file is not rewritten for it.
 */
function fillLocations(locations: Location[] | undefined): { locations?: Location[] } {
  if (!Array.isArray(locations) || !locations.length) return {};
  const known: unknown[] = [LOCAL_PLACE, SHARED_PLACE, PUBLIC_PLACE];
  return {
    locations: locations.map((location) => ({
      id: String(location.id), name: String(location.name ?? ''), unitId: String(location.unitId ?? ''),
      order: typeof location.order === 'number' ? location.order : null,
      ...(known.includes(location.classification) ? { classification: location.classification } : {}),
    })),
  };
}

/**
 * The spaces of "תעסוקה" as read: none in files from before they existed (a list that is not one
 * counts as none). A classification not known is "ציבורי"; `active` is true unless false; `order`
 * only when it is a number.
 */
function fillSpaces(spaces: Space[] | undefined): { spaces?: Space[] } {
  if (!Array.isArray(spaces) || !spaces.length) return {};
  const known: unknown[] = [LOCAL_PLACE, SHARED_PLACE, PUBLIC_PLACE];
  return {
    spaces: spaces.map((space) => ({
      id: String(space.id), name: String(space.name ?? ''), unitId: String(space.unitId ?? ''),
      classification: known.includes(space.classification) ? space.classification : PUBLIC_PLACE,
      active: space.active !== false,
      // The place among the rows: kept only as a number (older files have none, see orderedSpaces).
      ...(typeof space.order === 'number' && Number.isFinite(space.order) ? { order: space.order } : {}),
    })),
  };
}

/**
 * The stays as read: only those with an id and their days (a list that is not one counts as none).
 * The draft a stay was copied from (copiedFrom) is kept only as 'B' or 'C', with its time; stays from
 * before it existed have none.
 */
function fillStays(stays: unknown): Stay[] {
  if (!Array.isArray(stays)) return [];
  return stays.filter((stay: any) => stay && typeof stay.id === 'string' && typeof stay.start === 'string' && typeof stay.end === 'string')
    .map((stay: any) => {
      const { copiedFrom, copiedAt, ...rest } = stay;
      const copied = copiedFrom === 'B' || copiedFrom === 'C'
        ? { copiedFrom, ...(typeof copiedAt === 'string' ? { copiedAt } : {}) }
        : {};
      return { ...rest, ...copied, version: Number(stay.version) || 0, updatedAt: String(stay.updatedAt ?? ''), updatedBy: String(stay.updatedBy ?? '') };
    });
}

/**
 * Categories as read. One from before categories could belong to a מסגרת belongs to none (every
 * event may use it, see categoryAllowed); so does one whose מסגרת no longer exists (a backup
 * restored without it, say) - its owner is dropped, and leaves the file with the next save.
 */
function fillCategories(categories: Category[], units: Unit[]): Category[] {
  const unitIds = new Set(units.map((unit) => unit.id));
  return categories.map(({ ownerUnit, ownerScope, needsLocation, ...category }) => ({
    ...category, edgesOnly: category.edgesOnly === true, colorsDay: category.colorsDay === true,
    ...(typeof ownerUnit === 'string' && unitIds.has(ownerUnit) ? { ownerUnit, ownerScope: ownerScope === 'tree' ? 'tree' : 'self' } : {}),
    // Kept only when set (see Category.needsLocation): a category from before it needs no place.
    ...(needsLocation === true ? { needsLocation: true } : {}),
  }));
}

/**
 * Units as read: a unit from before "internal by default" was its own setting gets the level rule
 * (on the second level or deeper - yes; a top unit - no), written with the next save.
 */
function fillUnits(units: Unit[]): Unit[] {
  const unitsById = byId(units);
  return units.map(({ audienceDefault, ...unit }) => {
    const internalDefault = typeof unit.internalDefault === 'boolean' ? unit.internalDefault : unitLevel(unitsById, unit.id) >= 2;
    // "משותף" as a starting value (17.11) is kept only as 'parent' and not with "internal"; on a
    // top unit it is that unit's "משותף", its internal level (as when moved there, see unitFrom).
    const parent = audienceDefault === 'parent' && !internalDefault;
    const top = parent && unitLevel(unitsById, unit.id) <= 1;
    return {
      ...unit,
      icon: unit.icon ?? '',
      internalDefault: internalDefault || top,
      ...(parent && !top ? { audienceDefault } : {}),
    };
  });
}

/**
 * The data of a site with no data file yet: the blank site as read, so its first save already
 * carries the colour table and its marker (see migrateColors).
 */
export const newSiteData = (): Data => decode(JSON.stringify(emptyData()));

/** The whole data as one file: a backup, or the single data file of earlier versions. */
export function decode(text: string, json?: unknown): Data {
  const data = parseFile(text, json);
  if (!isRecord(data) || !Array.isArray(data.events) || !Array.isArray(data.users)) throw damaged();
  checkEventsItems(data);
  checkSettingsItems(data);
  return decoded(() => {
    const settings = fillSettings(data);
    return {
      ...emptyData(),
      ...data,
      ...settings,
      locations: settings.locations ?? [],
      spaces: settings.spaces ?? [],
      stays: fillStays(data.stays),
      events: data.events.map(fillEvent),
      changes: data.changes ?? [],
      requests: data.requests ?? [],
      deleted: data.deleted ?? [],
    };
  });
}

export function decodeSettings(text: string, json?: unknown): SettingsContent & Bookkeeping {
  const data = parseFile(text, json);
  if (!isRecord(data) || !Array.isArray(data.users) || !Array.isArray(data.eventFiles)) throw damaged();
  checkSettingsItems(data);
  checkList(data.eventFiles, textList);
  // The places and spaces only as filled in (see fillLocations, fillSpaces), never as found.
  const { locations: _places, spaces: _spaces, ...rest } = data;
  return decoded(() => ({ revision: 0, writes: [], ...rest, ...fillSettings(data) }));
}

export function decodeEvents(text: string, json?: unknown): EventsContent & Bookkeeping {
  const data = parseFile(text, json);
  if (!isRecord(data) || !Array.isArray(data.events)) throw damaged();
  checkEventsItems(data);
  return decoded(() => ({
    revision: 0, writes: [], ...data,
    events: data.events.map(fillEvent), changes: data.changes ?? [], requests: data.requests ?? [], deleted: data.deleted ?? [],
  }));
}

/** SPACES_FILE: the stays of every plan. */
export function decodeSpaces(text: string, json?: unknown): SpacesContent & Bookkeeping {
  const data = parseFile(text, json);
  if (!isRecord(data) || !Array.isArray(data.stays)) throw damaged();
  checkBookkeeping(data);
  return decoded(() => ({ revision: 0, writes: [], ...data, stays: fillStays(data.stays) }));
}
