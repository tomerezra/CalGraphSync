// SharePoint version: the places of the list (see Location in types.ts) - managing them, an
// event's place kept in step with the list, and finding an event that takes the same place at
// the same time (a warning only: whoever saves or approves may go ahead).
//
// Who manages a place: an administrator, any; an editor (of any level), the places whose
// responsible מסגרת is their own or one beneath it. Who may choose a place in an event: see its
// classification (mayChooseLocation) - checked when an event is new or its place or owner changes.
import { type CalendarEvent, type ChangeRequest, type Location, PENDING } from '../types.ts';
import { israelIsoDate } from '../dates.ts';
import {
  byLocationOrder, type Clash, classificationOf, clashText, isClassification, listedLocation, locationChoiceProblem, locationProblem,
  mayManageExisting, mayManageLocation, narrowedCount, narrowedLayerCount, overlaps, stretchOf,
} from '../locationRules.ts';
import type { Data } from './database.ts';
import { ApiError, blockerPlace, nameKey, newId } from './rules.ts';
import { BLOCKED, type Context, DUPLICATE, EVENT, text } from './context.ts';
import { APPROVAL } from './approval.ts';

export { managesLocations, mayManageLocation } from '../locationRules.ts';
export type { Clash } from '../locationRules.ts';

/** Why someone may not manage a place (see mayManageLocation). */
export const LOCATIONS_NOT_ALLOWED = 'עורך יכול לנהל רק מיקומים של המסגרת שלו ושל המסגרות שמתחתיה';

/**
 * Keeps an event's place in step with the list: at a place of the list, its name as it is now; a
 * place deleted since (or none) leaves the name as typed text, without the id.
 */
export function fitLocation<T extends Partial<CalendarEvent>>(event: T, data: Pick<Data, 'locations'>): T {
  const listed = listedLocation(data.locations, event);
  if (listed) event.location = listed.name;
  else delete event.locationId;
  return event;
}

/** Refuses an event without the place it needs (see locationProblem). */
export function assertLocationAllowed(
  data: Pick<Data, 'categories' | 'locations'>, event: Parameters<typeof locationProblem>[2], before?: Parameters<typeof locationProblem>[3],
) {
  const problem = locationProblem(data.categories, data.locations, event, before);
  if (problem) throw new ApiError(400, problem);
}

/**
 * Refuses a place of the list the event's מסגרת (or layer) may not choose (see mayChooseLocation):
 * a new event, or one whose place or owner changed - an existing event keeps its place. Not
 * checked when a request is approved: it was checked when sent, and keeps its place the same way.
 */
export function assertLocationChoosable(
  data: Pick<Data, 'units' | 'locations'>, event: Parameters<typeof locationChoiceProblem>[2], before?: Parameters<typeof locationChoiceProblem>[3],
) {
  const problem = locationChoiceProblem(data.locations, data.units, event, before);
  if (problem) throw new ApiError(400, problem);
}

// ---------- managing the list ----------

const required = (value: string, message: string) => {
  if (!value) throw new ApiError(400, message);
  return value;
};

export function saveLocation(ctx: Context, id: string | null, body: any) {
  // Chosen once: a save whose check missed it is made again, on data that already holds it.
  const newLocationId = newId('L');
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const done = !id && draft.locations.find((location) => location.id === newLocationId);
    if (done) return done;
    const current = id ? draft.locations.find((location) => location.id === id) : null;
    if (id && !current) throw new ApiError(404, 'המיקום לא נמצא');
    // Both the place as it is and as it would be must be the user's to manage.
    if (current && !mayManageExisting(user, draft.units, current)) {
      throw new ApiError(403, LOCATIONS_NOT_ALLOWED);
    }
    const unitId = body.unitId !== undefined ? text(body.unitId) : (current?.unitId ?? '');
    required(unitId, 'יש לבחור את המסגרת האחראית על המיקום');
    if (!draft.units.some((unit) => unit.id === unitId)) throw new ApiError(400, 'המסגרת שנבחרה למיקום אינה קיימת');
    if (!mayManageLocation(user, draft.units, unitId)) throw new ApiError(403, LOCATIONS_NOT_ALLOWED);
    const hasOrder = body.order !== undefined && body.order !== '' && body.order !== null;
    // Who may choose it (see mayChooseLocation): any of the three, by any editor who manages it (the
    // user's decision). Not sent: kept as it is - none at all (a place from before, or one added
    // without it) is "ציבורי". "מקומי" of a top מסגרת is saved as "משותף".
    if (body.classification !== undefined && !isClassification(body.classification)) throw new ApiError(400, 'יש לבחור מי יכול לבחור את המיקום');
    const given = body.classification ?? current?.classification;
    const location: Location = {
      id: current?.id ?? newLocationId,
      name: required(body.name !== undefined ? text(body.name) : (current?.name ?? ''), 'חובה למלא שם'),
      unitId,
      order: hasOrder ? Number(body.order) : (current?.order ?? Math.max(0, ...draft.locations.map((other) => other.order ?? 0)) + 1),
      ...(given !== undefined ? { classification: classificationOf({ unitId, classification: given }, draft.units) } : {}),
    };
    if (!Number.isFinite(location.order)) throw new ApiError(400, 'סדר התצוגה חייב להיות מספר');
    if (draft.locations.some((other) => other.id !== location.id && nameKey(other.name) === nameKey(location.name))) {
      throw new ApiError(400, 'השם כבר קיים');
    }
    if (current) {
      draft.locations[draft.locations.indexOf(current)] = location;
      // Events keep the place's name as text too (Excel, Outlook): a renamed place is renamed in them.
      if (current.name !== location.name) {
        ctx.database.requireIntact(user.role);
        for (const event of draft.events) if (event.locationId === location.id) event.location = location.name;
        for (const { event } of draft.deleted) if (event.locationId === location.id) event.location = location.name;
      }
    } else {
      draft.locations.push(location);
    }
    return location;
  });
}

/** The events booked at a place from `today` on (the count shown before deleting it). */
export async function locationUsage(ctx: Context, id: string) {
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  const location = data.locations.find((candidate) => candidate.id === id);
  if (!location) throw new ApiError(404, 'המיקום לא נמצא');
  if (!mayManageExisting(user, data.units, location)) throw new ApiError(403, LOCATIONS_NOT_ALLOWED);
  const today = israelIsoDate(new Date());
  return { future: data.events.filter((event) => event.locationId === id && event.endDate >= today).length };
}

/**
 * The warning before a place is narrowed (POST /locations/<id>/narrowing, with the responsible
 * מסגרת and classification about to be saved): how many events from today on are at the place
 * and would no longer be allowed to choose it (see narrowedCount), and how many of them are layer
 * events (`layers`). Nothing is changed.
 */
export async function locationNarrowing(ctx: Context, id: string, body: any) {
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  const location = data.locations.find((candidate) => candidate.id === id);
  if (!location) throw new ApiError(404, 'המיקום לא נמצא');
  if (!mayManageExisting(user, data.units, location)) throw new ApiError(403, LOCATIONS_NOT_ALLOWED);
  const next = {
    unitId: body?.unitId !== undefined ? text(body.unitId) : location.unitId,
    classification: isClassification(body?.classification) ? body.classification : location.classification,
  };
  const today = israelIsoDate(new Date());
  return {
    count: narrowedCount(data.events, location, next, data.units, today),
    layers: narrowedLayerCount(data.events, location, next, data.units, today),
  };
}

/**
 * Deletes a place. Its events stay where they are, with its name as typed text (no longer booked;
 * see fitLocation) - in the recycle bin too.
 */
export async function deleteLocation(ctx: Context, id: string) {
  if (!(await ctx.data(true)).locations.some((location) => location.id === id)) throw new ApiError(404, 'המיקום לא נמצא');
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const location = draft.locations.find((candidate) => candidate.id === id);
    // Already deleted - by this very change, in a save that was made again.
    if (!location) return undefined;
    if (!mayManageExisting(user, draft.units, location)) throw new ApiError(403, LOCATIONS_NOT_ALLOWED);
    // Its events are in every file.
    ctx.database.requireIntact(user.role);
    for (const event of draft.events) if (event.locationId === id) delete event.locationId;
    for (const { event } of draft.deleted) if (event.locationId === id) delete event.locationId;
    draft.locations = draft.locations.filter((candidate) => candidate.id !== id);
    return undefined;
  });
}

/** The places in their order, for everyone (the event form offers those its מסגרת may choose, see choosableLocations). */
export async function listLocations(ctx: Context) {
  return byLocationOrder((await ctx.data()).locations);
}

/** Why a מסגרת cannot be deleted: places it is responsible for, in words; or "". */
export function locationsOfUnitText(data: Pick<Data, 'locations'>, unitId: string) {
  const owned = data.locations.filter((location) => location.unitId === unitId).map((location) => `"${location.name}"`);
  if (!owned.length) return '';
  return owned.length === 1
    ? `אי אפשר למחוק את המסגרת, כי היא אחראית על המיקום ${owned[0]}. יש להעביר את המיקום למסגרת אחרת (בהגדרות, בלשונית מיקומים) קודם.`
    : `אי אפשר למחוק את המסגרת, כי היא אחראית על המיקומים ${owned.join(', ')}. יש להעביר את המיקומים למסגרת אחרת (בהגדרות, בלשונית מיקומים) קודם.`;
}

// ---------- the same place at the same time ----------

/** The kinds of request counted as booking a place while pending (see locationClashes). */
export const BOOKING_SUBJECTS: readonly string[] = [APPROVAL, BLOCKED, DUPLICATE, EVENT];

type Timed = Pick<CalendarEvent, 'startDate' | 'endDate' | 'startTime' | 'endTime' | 'unitId' | 'layerId' | 'title'> & { id?: string; locationId?: string };

/**
 * What else takes the event's place of the list at an overlapping time (an event of several days
 * takes it as one continuous stretch, see stretchOf): the events of the calendar - internal ones
 * too, shown in full (the site owner's decision) - and the pending requests that would put an
 * event there ("אישור", the blocked-dates and twin-above requests, and a locked event's change;
 * see BOOKING_SUBJECTS):
 * an addition, a change or a restore, never a deletion. Not the event itself, nor requests about
 * it. None for a place typed in.
 */
export function locationClashes(data: Data, event: Timed, proposedOf: (request: ChangeRequest) => Timed | undefined): Clash[] {
  const place = listedLocation(data.locations, event);
  if (!place) return [];
  const mine = stretchOf(event);
  const clashes: Clash[] = [];
  const consider = (other: Timed | undefined, id: string, pending: boolean) => {
    if (!other || id === event.id || other.locationId !== place.id || !overlaps(mine, stretchOf(other))) return;
    clashes.push({
      eventId: id, title: other.title, owner: blockerPlace(data, other), pending,
      startDate: other.startDate, endDate: other.endDate, startTime: other.startTime, endTime: other.endTime,
    });
  };
  for (const other of data.events) consider(other, other.id, false);
  for (const request of data.requests) {
    if (!BOOKING_SUBJECTS.includes(request.subject) || request.status !== PENDING) continue;
    consider(request.action === 'מחיקה' ? undefined : proposedOf(request), request.targetId, true);
  }
  return clashes.sort((a, b) => stretchOf(a).from.localeCompare(stretchOf(b).from));
}

/** The warning of a pending request whose event would clash, for whoever approves it; or "". */
export function locationClashWarning(data: Data, event: Timed | undefined, proposedOf: (request: ChangeRequest) => Timed | undefined) {
  const clashes = event ? locationClashes(data, event, proposedOf) : [];
  if (!clashes.length) return '';
  const place = listedLocation(data.locations, event)!;
  // Several: one per line (the requests list keeps the line breaks).
  const list = clashes.length === 1 ? ` ${clashText(clashes[0])}` : clashes.map((clash) => `\n• ${clashText(clash)}`).join('');
  return `המיקום ${place.name} תפוס בזמן הזה:${list}`;
}

/**
 * The form's look before saving (POST /locations/clashes): what clashes with the event as filled in.
 * Anyone logged in may ask; nothing is changed.
 */
export async function formClashes(ctx: Context, body: any, proposedOf: (data: Data) => (request: ChangeRequest) => Timed | undefined) {
  const data = await ctx.data();
  ctx.requireUser(data);
  const event: Timed = {
    id: text(body.id) || undefined, title: text(body.title), unitId: text(body.unitId), layerId: text(body.layerId),
    startDate: text(body.startDate), endDate: text(body.endDate) || text(body.startDate),
    startTime: text(body.startTime), endTime: text(body.endTime), locationId: text(body.locationId) || undefined,
  };
  if (!event.startDate || !event.startTime || !event.endTime) return [];
  return locationClashes(data, event, proposedOf(data));
}
