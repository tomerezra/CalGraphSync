// The whole data split into the content of each file, and put together again from the files;
// and what a file sheds of old records when it is written.
import type { CalendarEvent, DeletedEvent, Unit } from '../types';
import { byId } from '../helpers.ts';
import { unitTree } from '../units.ts';
import {
  type Bookkeeping, type Content, type Data, emptyData, EVENTS_PREFIX, type EventsContent, FORMAT, KEPT_CHANGES,
  KEPT_CHANGES_MS, KEPT_DELETED_MS, KEPT_REQUESTS_MS, LAYERS_FILE, SETTINGS_FILE, type SettingsContent, SPACES_FILE, type SpacesContent,
} from './dataModel.ts';

/** File names are made of unit ids; keep them to characters every library accepts. */
const safe = (id: string) => id.replace(/[^A-Za-z0-9_-]/g, '_') || 'none';

/**
 * The file an event is kept in - or a change log entry, which goes with its event. An event of a
 * layer is in the layers file. Any other is in the file of the nearest unit, its own or one above
 * it, that has units beneath it; a top unit with nothing beneath it has a file of its own.
 */
export function fileOf(item: { unitId: string; layerId?: string }, units: Unit[]) {
  return fileFinder(units)(item);
}

/**
 * fileOf for many items of the same units (a whole save): the units are looked at once, and each
 * unit's file worked out once. The units must not change while it is used.
 */
export function fileFinder(units: Unit[]): (item: { unitId: string; layerId?: string }) => string {
  const unitsById = byId(units);
  const parents = new Set(units.map((unit) => unit.parentId));
  const files = new Map<string, string>();
  const unitFile = (unitId: string) => {
    const seen = new Set<string>();
    for (let unit = unitsById.get(unitId); unit && !seen.has(unit.id); unit = unitsById.get(unit.parentId)) {
      seen.add(unit.id);
      if (parents.has(unit.id)) return `${EVENTS_PREFIX}${safe(unit.id)}.txt`;
    }
    return `${EVENTS_PREFIX}${safe(unitId)}.txt`;
  };
  return (item) => {
    if (item.layerId) return LAYERS_FILE;
    let file = files.get(item.unitId);
    if (file === undefined) files.set(item.unitId, (file = unitFile(item.unitId)));
    return file;
  };
}

/**
 * Whom an events file belongs to, for messages about it: null for the layers file; otherwise the
 * name of the unit it is named for (the file's top unit) - or the file name, when no unit is.
 */
export function ownerOfFile(name: string, units: Unit[]): string | null {
  if (name === LAYERS_FILE) return null;
  return units.find((unit) => `${EVENTS_PREFIX}${safe(unit.id)}.txt` === name)?.name ?? name;
}

/**
 * The units whose events an events file holds (see fileOf): the unit it is named for first, then
 * the units beneath it that have none beneath them, in tree order. Empty for the layers file, and
 * for a file no unit is named for.
 */
export function unitsOfFile(name: string, units: Unit[]): Unit[] {
  if (name === LAYERS_FILE) return [];
  const top = units.find((unit) => `${EVENTS_PREFIX}${safe(unit.id)}.txt` === name);
  if (!top) return [];
  const rest = unitTree(units).map(({ unit }) => unit).filter((unit) => unit !== top && fileOf({ unitId: unit.id }, units) === name);
  return [top, ...rest];
}

/**
 * Whose events a file holds, for messages about it (see filePhrase in rules.ts): null for the
 * layers file; otherwise the names of unitsOfFile - none when no unit is named for it (one deleted
 * since), which filePhrase says as "מסגרת שנמחקה".
 */
export function namesOfFile(name: string, units: Unit[]): string[] | null {
  if (name === LAYERS_FILE) return null;
  return unitsOfFile(name, units).map((unit) => unit.name);
}

/**
 * The places of the list as a file keeps them: none at all - no field - when the list is empty, so
 * that the files of a site without places stay as they were before places existed.
 */
const placesOf = (locations: Data['locations']) => (locations.length ? { locations } : {});

/** The spaces of "תעסוקה" as the settings file keeps them: no field when there are none (as placesOf). */
const spacesOf = (spaces: Data['spaces']) => (spaces.length ? { spaces } : {});

/**
 * The whole data as one file (a backup): without the places field when there are none (see
 * placesOf), and without the spaces and stays of "תעסוקה" when there are neither - so the backups
 * of a site that does not use them stay as they were. With either, both are there (a restore then
 * knows the copy holds them, see Database.restore).
 */
export function wholeText(data: Data) {
  const { locations, spaces, stays, ...rest } = data;
  return JSON.stringify({
    ...rest, ...(locations.length ? { locations } : {}), ...(spaces.length || stays.length ? { spaces, stays } : {}),
  });
}

/** Whether a file's content is that of SPACES_FILE. */
export const isSpacesContent = (content: Content): content is SpacesContent => 'stays' in content;

/** The whole data, split into the content of each file. */
export function split(data: Data, knownFiles: string[]): Map<string, Content> {
  const files = new Map<string, Content>();
  // The units' files, worked out once for every item (see fileFinder).
  const fileFor = fileFinder(data.units);
  const eventFiles = new Set([...knownFiles, LAYERS_FILE, ...data.units.map((unit) => fileFor({ unitId: unit.id }))]);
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
    item.layerId || unitIds.has(item.unitId) || !top ? fileFor(item) : fileFor({ unitId: top.id });
  for (const event of data.events) partOf(fileFor(event)).events.push(event);
  for (const change of data.changes) partOf(kept(change)).changes.push(change);
  // A request goes with the event it is about, as the event was when asked about.
  for (const request of data.requests) partOf(fileFor(request)).requests.push(request);
  // A deleted event goes with the events of its unit, while the unit is there.
  for (const record of data.deleted) partOf(kept(record.event)).deleted.push(record);
  for (const part of parts.values()) part.changes = part.changes.slice(-KEPT_CHANGES);

  const { users, units, categories, statuses, layers, locations, spaces, settings, backups } = data;
  files.set(SETTINGS_FILE, {
    users, units, categories, statuses, layers, ...placesOf(locations), ...spacesOf(spaces), settings, backups, eventFiles: [...eventFiles].sort(),
  });
  for (const [name, part] of parts) files.set(name, part);
  files.set(SPACES_FILE, { stays: data.stays });
  return files;
}

/**
 * The files put together. The same event can be in two files for a moment - when it moved from
 * one to the other and the save was cut short between the two - and then its later version counts.
 * The next save that touches the older file leaves it out there.
 */
export function assemble(settings: SettingsContent & Bookkeeping, parts: (EventsContent & Bookkeeping)[], spaces?: (SpacesContent & Bookkeeping) | null): Data {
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
    revision: revision + parts.reduce((sum, part) => sum + part.revision, 0) + (spaces?.revision ?? 0),
    writes: [...writes, ...parts.flatMap((part) => part.writes), ...(spaces?.writes ?? [])],
    locations: rest.locations ?? [],
    spaces: rest.spaces ?? [],
    stays: spaces?.stays ?? [],
    events: [...events.values()],
    changes: parts.flatMap((part) => part.changes).sort((a, b) => a.time.localeCompare(b.time)),
    requests: parts.flatMap((part) => part.requests).sort((a, b) => a.time.localeCompare(b.time)),
    deleted: [...deleted.values()].sort((a, b) => a.deletedAt.localeCompare(b.deletedAt)),
  };
}

const isEmpty = (content: EventsContent) =>
  !content.events.length && !content.changes.length && !content.requests.length && !content.deleted.length;

/** Whether a file's part holds nothing: an events file with nothing in it, or SPACES_FILE with no stays (never the settings). */
export const isEmptyPart = (content: Content) =>
  isSpacesContent(content) ? !content.stays.length : 'events' in content && isEmpty(content);

/** Whether a file's part is the same as what was read (a missing events file, or SPACES_FILE, equals an empty one). */
export function sameContent(content: Content, old: (Content & Bookkeeping) | null) {
  if (!old) return isEmptyPart(content);
  const { format, revision, writes, siteVersion, ...rest } = old;
  return JSON.stringify(content) === JSON.stringify(rest);
}

/**
 * A file being written anyway sheds the requests decided more than a week ago, the deleted events
 * past their time in the recycle bin, and the change log entries older than KEPT_CHANGES_MS; the
 * settings file sheds the daily backups recorded by earlier versions. (Only then: a file nobody
 * saves to is not rewritten just to drop old ones.)
 */
export function withoutOld(content: Content): Content {
  if (isSpacesContent(content)) return content;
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
