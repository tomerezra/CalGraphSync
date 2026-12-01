// Events and the recycle bin: viewing, adding, changing, deleting and restoring events.
import { type CalendarEvent, type DeletedEvent, HOLIDAYS } from '../types.ts';
import { type Data, KEPT_DELETED_MS, type StoredUser } from './database.ts';
import {
  ADMIN,
  ancestorDuplicateText,
  ApiError,
  assertCanEditEvent,
  assertCategoryAllowed,
  assertNoAncestorDuplicate,
  assertNoDuplicate,
  assertNotBlocked,
  assertNotLocked,
  defaultShowInGraph,
  blockOnSave,
  keyChanged,
  newId,
  pickLinks,
  recordChange,
  shapeForLayer,
  statusesOf,
  TEXT_FIELDS,
  validateEvent,
} from './rules.ts';
import { type Context, RESTORE, text } from './context.ts';
import { namesOf } from './changes.ts';
import { filterEvents } from './filters.ts';
import { assertNoApprovalNeeded } from './approval.ts';
import { assertLocationAllowed, assertLocationChoosable, fitLocation } from './locations.ts';
import { applyAudience, assertAudienceAllowed } from '../audience.ts';

export function pickFields(body: any) {
  const fields: Record<string, string> = {};
  for (const key of TEXT_FIELDS) if (body[key] !== undefined) fields[key] = text(body[key]);
  // SharePoint version: the place of the list ("" - a place typed in; see fitLocation).
  if (body.locationId !== undefined) fields.locationId = text(body.locationId);
  return fields;
}

/**
 * Puts a deleted event in the recycle bin of whoever deleted it, as it was. `now` is chosen outside
 * the change, which may run more than once.
 */
export function toRecycleBin(data: Data, event: CalendarEvent, user: string, now: string) {
  toRecycleBinAll(data, [event], user, now);
}

/**
 * Puts many deleted events in the recycle bin at once, as toRecycleBin one after the other would:
 * an event's earlier record leaves the bin, and the new records go last, in order.
 */
export function toRecycleBinAll(data: Data, events: CalendarEvent[], user: string, now: string) {
  // The last of the same id counts, in its place (as when each one replaces the one before).
  const binned = new Map<string, CalendarEvent>();
  for (const event of events) {
    binned.delete(event.id);
    binned.set(event.id, event);
  }
  data.deleted = [
    ...data.deleted.filter((record) => !binned.has(record.event.id)),
    ...[...binned.values()].map((event) => ({ event, deletedBy: user, deletedAt: now })),
  ];
}

/**
 * Deletes the events that match, each one written to the change log; says how many. With `now`,
 * they are kept in the recycle bin. Without it - events deleted together with their unit or layer,
 * which could never be restored into a unit or layer made again (it gets a new id) - they are
 * gone, and come back only from a backup (the site owner's decision).
 */
export function deleteEventsWhere(data: Data, user: string, matches: (event: CalendarEvent) => boolean, now?: string) {
  const gone = data.events.filter(matches);
  for (const event of gone) recordChange(data, user, 'מחיקה', event, null);
  if (now) toRecycleBinAll(data, gone, user, now);
  data.events = data.events.filter((event) => !matches(event));
  return gone.length;
}

export async function listEvents(ctx: Context, query: URLSearchParams) {
  const data = await ctx.data();
  const nameOf = namesOf(data);
  return filterEvents(data, query, ctx.currentUser(data)).map((event) => ({
    ...event,
    updatedByName: nameOf(event.updatedBy),
    createdByName: nameOf(event.createdBy),
  }));
}

export async function getEvent(ctx: Context, id: string) {
  const data = await ctx.data(true);
  const event = data.events.find((candidate) => candidate.id === id);
  if (!event) throw new ApiError(404, 'המופע לא נמצא');
  const nameOf = namesOf(data);
  return { ...event, updatedByName: nameOf(event.updatedBy), createdByName: nameOf(event.createdBy) };
}

/**
 * Whether the same event in a unit above was confirmed (`confirmDuplicate`), and the save may go
 * ahead: for an administrator only. An editor's goes to an administrator as a request instead.
 */
const mayGoPastAncestorDuplicate = (user: { role: string }, body: any) => user.role === ADMIN && body?.confirmDuplicate === true;

// The event changes are shown at once and saved in the background (see `mutateInBackground`),
// so their id and time are chosen once, outside the change itself.

export async function createEvent(ctx: Context, body: any) {
  const id = newId('E');
  const now = new Date().toISOString();
  const actor = await ctx.actor();
  // Should the save fail, the form can be opened again with what was filled in.
  const about = { draft: { ...body }, userId: actor };
  return ctx.saveEventChange(`שמירת המופע "${text(body.title)}" נכשלה`, (draft) => {
    const user = ctx.actingUser(draft, actor);
    // Made again after a save that was cut short, and already there.
    const done = draft.events.find((existing) => existing.id === id);
    if (done) return done;
    const event = {
      startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(draft)[0].name,
      ...pickFields(body),
      id, createdBy: user.username, createdAt: now, updatedBy: user.username, updatedAt: now, version: 1,
    } as CalendarEvent;
    event.endDate ||= event.startDate;
    event.showInGraph = typeof body.showInGraph === 'boolean' ? body.showInGraph : defaultShowInGraph(event);
    // Only an administrator locks.
    event.locked = user.role === ADMIN && body.locked === true;
    // "הצגה בתעסוקה": an administrator's mark only (absent when not marked, as in older events).
    if (user.role === ADMIN && body.showInOccupancy === true) event.showInOccupancy = true;
    else delete event.showInOccupancy;
    event.internal = body.internal === true;
    // Who it is shown to: internal, the parent level or everyone (see audience.ts).
    applyAudience(event, { audience: body.audience });
    event.links = body.links === undefined ? [] : pickLinks(body.links);
    // A day of a holidays layer blocks nothing; an events layer's block is an administrator's.
    event.blockedUnits = blockOnSave(user, draft, event, body.blockedUnits);
    shapeForLayer(event, draft);
    fitLocation(event, draft);
    validateEvent(event, draft);
    assertCanEditEvent(user, draft, event);
    assertCategoryAllowed(draft, event);
    // A category that needs a place, and a place of the list with its times.
    assertLocationAllowed(draft, event);
    // A place of the list its מסגרת (or layer) may choose (see mayChooseLocation).
    assertLocationChoosable(draft, event);
    // The parent level needs a unit above.
    assertAudienceAllowed(draft.units, event);
    assertNoDuplicate(draft, event);
    // Blocked dates go to whoever set the block - told, too, of the same event in a unit above.
    assertNotBlocked(user, draft, event, ancestorDuplicateText(draft, event));
    assertNoAncestorDuplicate(draft, event, mayGoPastAncestorDuplicate(user, body));
    // A מסגרת that needs approval: sent as a request instead (see approval.ts), checked last.
    assertNoApprovalNeeded(user, draft, null, event);
    draft.events.push(event);
    recordChange(draft, user.username, 'יצירה', null, event);
    return event;
  }, about, { title: text(body.title) });
}

export async function updateEvent(ctx: Context, id: string, body: any) {
  const now = new Date().toISOString();
  const actor = await ctx.actor();
  const current = (await ctx.data()).events.find((event) => event.id === id);
  const title = current?.title ?? '';
  // Should the save fail, the form can be opened again with the change in it, on the version it was based on.
  const about = { draft: { ...current, ...body, id }, userId: actor };
  return ctx.saveEventChange(`שמירת השינוי במופע "${title}" נכשלה`, (draft) => {
    const user = ctx.actingUser(draft, actor);
    const index = draft.events.findIndex((event) => event.id === id);
    if (index === -1) throw new ApiError(404, 'המופע לא נמצא');
    const before = draft.events[index];
    assertCanEditEvent(user, draft, before);
    // Made again after a save that was cut short (between the two files of an event that moved
    // to another unit), and already there.
    if (before.updatedAt === now && before.updatedBy === user.username && before.version === Number(body.version) + 1) {
      return before;
    }
    assertNotLocked(user, before);
    if (Number(body.version) !== before.version) {
      throw new ApiError(409, 'המופע עודכן בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.');
    }
    const event: CalendarEvent = {
      ...before, ...pickFields(body),
      updatedBy: user.username, updatedAt: now, version: before.version + 1,
    };
    if (user.role === ADMIN && typeof body.locked === 'boolean') event.locked = body.locked;
    // "הצגה בתעסוקה": changed by an administrator only; anyone else's save keeps it as it is.
    if (user.role === ADMIN && typeof body.showInOccupancy === 'boolean') {
      if (body.showInOccupancy) event.showInOccupancy = true;
      else delete event.showInOccupancy;
    }
    // Who it is shown to (see audience.ts); not sent - kept as it is.
    applyAudience(event, body);
    // Not sent (a drag to other dates, say): kept as they are.
    if (body.links !== undefined) event.links = pickLinks(body.links);
    if (typeof body.showInGraph === 'boolean') {
      event.showInGraph = body.showInGraph;
    } else if (defaultShowInGraph(event) !== defaultShowInGraph(before)) {
      // Dragged from one day to several (or back) without saying otherwise: follow the default.
      event.showInGraph = defaultShowInGraph(event);
    }
    // The block of an event that is (or was) in an events layer is changed by an administrator only
    // (see blockOnSave).
    event.blockedUnits = blockOnSave(user, draft, event, body.blockedUnits, before);
    shapeForLayer(event, draft);
    fitLocation(event, draft);
    validateEvent(event, draft);
    // Moving an event into a unit (or layer) outside the editor's scope is not allowed either.
    assertCanEditEvent(user, draft, event);
    // Its category, if it or the owner changed, must be one of the new מסגרת's.
    assertCategoryAllowed(draft, event, before);
    // Its place, if it, its category or its owner changed (see locationNeedsCheck).
    assertLocationAllowed(draft, event, before);
    // ...and one it may choose, if its place or owner changed: otherwise (a drag to other dates, a
    // new title) it keeps the place, even one it may no longer choose (see locationChoiceNeedsCheck).
    assertLocationChoosable(draft, event, before);
    // The parent level, if it or the unit changed, needs a unit above.
    assertAudienceAllowed(draft.units, event, before);
    // An event that already has a twin may still be edited, as long as its title, dates and owner stay.
    const rekeyed = keyChanged(before, event);
    if (rekeyed) assertNoDuplicate(draft, event);
    // An event already inside blocked dates may still be edited, as long as it is not moved.
    if (event.startDate !== before.startDate || event.endDate !== before.endDate) {
      assertNotBlocked(user, draft, event, rekeyed ? ancestorDuplicateText(draft, event) : '');
    }
    if (rekeyed) assertNoAncestorDuplicate(draft, event, mayGoPastAncestorDuplicate(user, body));
    // Into, out of or within a מסגרת that needs approval (drag included): a request instead.
    assertNoApprovalNeeded(user, draft, before, event);
    draft.events[index] = event;
    recordChange(draft, user.username, 'עדכון', before, event);
    return event;
  }, about, { title });
}

export async function deleteEvent(ctx: Context, id: string) {
  const title = (await ctx.data()).events.find((event) => event.id === id)?.title ?? '';
  // Deleting an event that is no longer there - deleted meanwhile by someone else, or by this very
  // change in a save that was cut short - leaves things as asked.
  if (!(await ctx.data()).events.some((event) => event.id === id)) throw new ApiError(404, 'המופע לא נמצא');
  const actor = await ctx.actor();
  const now = new Date().toISOString();
  const change = (draft: Data) => {
    const user = ctx.actingUser(draft, actor);
    const index = draft.events.findIndex((event) => event.id === id);
    if (index === -1) return undefined;
    assertCanEditEvent(user, draft, draft.events[index]);
    assertNotLocked(user, draft.events[index]);
    assertNoApprovalNeeded(user, draft, draft.events[index], null);
    const [before] = draft.events.splice(index, 1);
    recordChange(draft, user.username, 'מחיקה', before, null);
    toRecycleBin(draft, before, user.username, now);
    return undefined;
  };
  return ctx.saveEventChange(`מחיקת המופע "${title}" נכשלה`, change, undefined, {
    title,
    // Made again only if the event is still the one deleted: never someone else's later edit.
    again: (confirmedBefore) => {
      const deleted = confirmedBefore.events.find((event) => event.id === id);
      return (draft) => {
        const event = draft.events.find((candidate) => candidate.id === id);
        if (event && deleted && (event.version !== deleted.version || event.updatedAt !== deleted.updatedAt)) {
          throw new ApiError(409, 'המופע עודכן בינתיים על ידי משתמש אחר.');
        }
        return change(draft);
      };
    },
  });
}

/** The recycle bin: the events this user deleted (and only theirs - administrators too), newest first. */
export async function recycleBin(ctx: Context) {
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  const since = new Date(Date.now() - KEPT_DELETED_MS).toISOString();
  return data.deleted.filter((record) => record.deletedBy === user.username && record.deletedAt > since).reverse();
}

/** When a record deleted before it is too old to restore (chosen outside a change). */
export const binSince = () => new Date(Date.now() - KEPT_DELETED_MS).toISOString();

/** The user's own record of `id` in the recycle bin, if it is there and deleted after `since`. */
export function binRecord(data: Data, id: string, username: string, since: string) {
  return data.deleted.find((candidate) => candidate.event.id === id && candidate.deletedBy === username && candidate.deletedAt > since);
}

/**
 * The event of a recycle bin record, as it would come back: refused when its unit, layer or
 * category is gone, or the same event is in its unit or layer; a status no longer in the list
 * becomes the first one. With `user`: refused, too, when it is not theirs to edit. Not checked
 * here: blocked dates, a twin above.
 */
export function restorable(data: Data, record: DeletedEvent, user?: StoredUser): CalendarEvent {
  const event: CalendarEvent = { ...record.event };
  const layer = event.layerId ? data.layers.find((candidate) => candidate.id === event.layerId) : undefined;
  if (event.layerId && !layer) throw new ApiError(400, 'השכבה של המופע נמחקה, ולכן אי אפשר לשחזר אותו.');
  if (!event.layerId && !data.units.some((unit) => unit.id === event.unitId)) {
    throw new ApiError(400, 'המסגרת של המופע נמחקה, ולכן אי אפשר לשחזר אותו.');
  }
  if (layer?.kind !== HOLIDAYS) {
    if (!data.categories.some((category) => category.id === event.categoryId)) {
      throw new ApiError(400, 'הקטגוריה של המופע נמחקה, ולכן אי אפשר לשחזר אותו.');
    }
    const statuses = statusesOf(data);
    if (!statuses.some((status) => status.name === event.status)) event.status = statuses[0].name;
  }
  // Blocked units deleted since are left out.
  event.blockedUnits = event.blockedUnits.split(',').filter((unitId) => data.units.some((unit) => unit.id === unitId)).join(',');
  // A place deleted since stays as typed text; one renamed, under its name now.
  fitLocation(event, data);
  if (user) assertCanEditEvent(user, data, event);
  validateEvent(event, data);
  // Back as it was: only a place of the list needs its times (see locationProblem).
  assertLocationAllowed(data, event, event);
  // Put back by the user (or asked for): as a new event, at a place its מסגרת may choose now. An
  // approved request to restore it was checked when sent, and lets it through.
  if (user) assertLocationChoosable(data, event);
  assertNoDuplicate(data, event);
  return event;
}

/**
 * Puts an event from the user's recycle bin back as it was (see restorable). Checked as a new
 * event would be: blocked dates (asked of whoever set the block), the same event in a unit
 * above (an administrator goes ahead with `confirmDuplicate`, an editor asks an administrator),
 * and a מסגרת that needs approval.
 */
export async function restoreEvent(ctx: Context, id: string, body: any = {}) {
  const actor = await ctx.actor();
  const since = binSince();
  const title = (await ctx.data()).deleted.find((record) => record.event.id === id)?.event.title ?? '';
  return ctx.saveEventChange(`שחזור המופע "${title}" נכשל`, (draft) => {
    const user = ctx.actingUser(draft, actor);
    const record = binRecord(draft, id, user.username, since);
    const existing = draft.events.find((event) => event.id === id);
    if (!record) {
      // Restored by this very change, in a save that was cut short.
      if (existing) return existing;
      throw new ApiError(404, 'המופע לא נמצא בסל המחזור.');
    }
    if (existing) {
      // Restored by this very change, in a save cut short between two files: the bin is tidied.
      if (existing.version === record.event.version && existing.updatedAt === record.event.updatedAt) {
        draft.deleted = draft.deleted.filter((candidate) => candidate !== record);
        return existing;
      }
      throw new ApiError(409, 'המופע כבר קיים בלוח.');
    }
    const event = restorable(draft, record, user);
    // As for a new event (see createEvent).
    assertNotBlocked(user, draft, event, ancestorDuplicateText(draft, event));
    assertNoAncestorDuplicate(draft, event, mayGoPastAncestorDuplicate(user, body));
    assertNoApprovalNeeded(user, draft, null, event);
    draft.events.push(event);
    draft.deleted = draft.deleted.filter((candidate) => candidate !== record);
    recordChange(draft, user.username, RESTORE, null, event);
    return event;
  }, undefined, { title });
}

/**
 * An administrator deletes many events at once: those chosen on the page, by their ids. Events
 * already gone are skipped (so a save cut short and made again deletes nothing twice). Locked
 * events are deleted too. Each one is written to the change log.
 */
export async function deleteEvents(ctx: Context, body: any) {
  const wanted = new Set<string>(Array.isArray(body?.ids) ? body.ids.map(String) : []);
  const now = new Date().toISOString();
  // A copy of all the data is kept first, when anything is to be deleted (see mutateWithCopy).
  const copyLabel = (_before: unknown, count: number) =>
    count > 0 ? `לפני מחיקה מרובה (${count === 1 ? 'מופע אחד' : `${count} מופעים`})` : null;
  const deleted = await ctx.database.mutateWithCopy(copyLabel, (draft) => {
    ctx.requireAdmin(draft);
    ctx.database.requireIntact();
    return deleteEventsWhere(draft, ctx.requireUser(draft).username, (event) => wanted.has(event.id), now);
  });
  return { deleted };
}
