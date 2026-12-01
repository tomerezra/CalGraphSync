// Requests and approvals.
// Waiting for a decision: changing or deleting a locked event, and an editor's changes to the
// units beneath their own (for an administrator); an editor's event in dates blocked for them
// (for the editors of the unit that blocks, or an administrator); an editor's event whose twin is
// in a unit above (for an administrator). Both of the last two also for an event restored from
// the recycle bin (action RESTORE: the event, by its id, comes back from the asker's bin as it
// was). An event of a מסגרת that needs approval ("אישור", see approval.ts): decided step by step -
// the blocked dates first, if any, then the מסגרת above it, then the מסגרת responsible for a place of
// the list the event is (or goes) at. Approving makes the change.
import { type ApprovalStep, APPROVED, type CalendarEvent, type ChangeRequest, PENDING, REJECTED, type Unit } from '../types.ts';
import { israelIsoDate } from '../dates.ts';
import { type Data, type StoredUser } from './database.ts';
import { KEPT_REQUESTS_MS } from './dataModel.ts';
import {
  ADMIN,
  ancestorDuplicate,
  ancestorDuplicateText,
  ApiError,
  assertCanEditEvent,
  assertCategoryAllowed,
  assertNoDuplicate,
  assertNotBlocked,
  assertMayChangeUnit,
  assertMayPlaceUnder,
  blockersOf,
  defaultShowInGraph,
  blockerPlace,
  blockOnSave,
  differs,
  findDuplicate,
  keyChanged,
  newId,
  pickLinks,
  placeOf,
  recordChange,
  shapeForLayer,
  statusesOf,
  TEXT_FIELDS,
  validateEvent,
  recolor,
  validateUnit,
} from './rules.ts';
import { ADD, BLOCKED, type Context, DELETE, DUPLICATE, EVENT, RESTORE, text, UNIT, UPDATE } from './context.ts';
import { namesOf } from './changes.ts';
import { binRecord, binSince, pickFields, restorable, toRecycleBin } from './events.ts';
import { assertUnitDeletable, placeUnit, unitFrom } from './units.ts';
import { deleteUnitOccupancy } from './occupancy.ts';
import { applyColors } from '../palette.ts';
import { addStep, APPROVAL, approvalSteps, currentStep, deciderOf, deciderText, stepNote } from './approval.ts';
import { applyAudience, assertAudienceAllowed, normalizeAudience } from '../audience.ts';
import { assertLocationAllowed, assertLocationChoosable, BOOKING_SUBJECTS, fitLocation, locationClashWarning } from './locations.ts';

/** What a request about an event may change: what an editor may change in the form. */
const EVENT_FIELDS = [...TEXT_FIELDS, 'showInGraph', 'blockedUnits', 'internal', 'audience', 'links', 'locationId'];

/**
 * A field's value as a request keeps it: a place of the list that is not there (`locationId`
 * absent) as "", so that a request moving the event away from it still says so; likewise the
 * parent level (`audience`, see audience.ts).
 */
const requestValue = (event: CalendarEvent, key: string) =>
  key === 'locationId' ? (event.locationId ?? '') : key === 'audience' ? (event.audience ?? '') : (event as any)[key];
/** Another place under the same name (one of the list instead of typed, say): the name goes with it, to show the change by. */
const placeChanged = (key: string, proposed: CalendarEvent, current: CalendarEvent) =>
  key === 'location' && differs('locationId', proposed.locationId, current.locationId);
const UNIT_FIELDS = ['name', 'parentId', 'color', 'order', 'icon'];

/**
 * Whether the user may approve or reject the request. With `data`: not the editors of a blocking
 * unit when the event would have a twin in a unit above - that takes an administrator.
 */
export function mayDecide(user: StoredUser, request: ChangeRequest, data?: Data) {
  if (user.role === ADMIN) return true;
  if (data && twinAbove(request, data)) return false;
  // The editors of the מסגרת of the step waiting now - only theirs (see deciderOf), never the asker.
  if (request.subject === APPROVAL) {
    const step = currentStep(request);
    return !!step?.unitId && user.unitId === step.unitId && user.username !== request.user;
  }
  return request.subject === BLOCKED && !!request.toUnit && user.unitId === request.toUnit && user.username !== request.user;
}

/** Why a "כפילות" request is left for a closer look once the same event above is gone. */
const TWIN_ABOVE_GONE = 'המופע הזהה במסגרת שמעל נמחק או השתנה מאז הבקשה';

/** The event as a request about it would make it (undefined for a deletion, or an event gone since). */
function proposedBy(request: ChangeRequest, event: CalendarEvent | undefined) {
  if (request.action === ADD || request.action === RESTORE) return { ...(request.changes as Partial<CalendarEvent>), id: request.targetId } as CalendarEvent;
  return request.action === DELETE || !event ? undefined : ({ ...event, ...(request.changes as Partial<CalendarEvent>) } as CalendarEvent);
}

/** The same event already in the unit or layer the request would put it in, in words; or "". */
function twinWarning(request: ChangeRequest, data: Data, event: CalendarEvent | undefined) {
  const proposed = proposedBy(request, event);
  if (!proposed || (event && !keyChanged(event, proposed))) return '';
  const twin = findDuplicate(data, proposed);
  return twin ? `מופע זהה כבר קיים ${placeOf(data, twin)}.` : '';
}

/**
 * The same event in a unit above the one the request would put it in, in words; or "". Only for a
 * new event, or a change of its title, dates or unit (as for a change made directly).
 */
function ancestorTwinWarning(request: ChangeRequest, data: Data, event: CalendarEvent | undefined) {
  const proposed = proposedBy(request, event);
  if (!proposed || proposed.layerId || (event && !keyChanged(event, proposed))) return '';
  return ancestorDuplicateText(data, proposed);
}

/** Whether a request about an event would give it a twin in a unit above, as things are now. */
const twinAbove = (request: ChangeRequest, data: Data) =>
  request.subject !== UNIT && !!ancestorTwinWarning(request, data, data.events.find((candidate) => candidate.id === request.targetId));

/** Why a pending request needs a closer look before it is approved, if it does. */
function requestWarning(request: ChangeRequest, data: Data) {
  if (request.subject === APPROVAL) return approvalWarning(request, data);
  if (request.subject === BLOCKED || request.subject === DUPLICATE) {
    const event = data.events.find((candidate) => candidate.id === request.targetId);
    if (request.action === UPDATE && !event) return 'המופע נמחק מאז הבקשה';
    if (request.action === UPDATE && event!.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
    if (request.action === RESTORE && event) return 'המופע כבר שוחזר מאז הבקשה';
    if (request.action === RESTORE && !binRecord(data, request.targetId, request.user, '')) return 'המופע כבר אינו בסל המחזור';
    const twin = twinWarning(request, data, event);
    if (twin) return twin;
    // Where the same event is, above: approved knowingly, by an administrator, never in "approve all".
    const above = ancestorTwinWarning(request, data, event);
    if (above) return above;
    if (request.subject === DUPLICATE) return TWIN_ABOVE_GONE;
    return stillBlocking(request, data) ? '' : 'החסימה הוסרה מאז הבקשה';
  }
  if (request.subject === UNIT) {
    const unit = data.units.find((candidate) => candidate.id === request.targetId);
    if (request.action === ADD) {
      const parentId = String(request.changes.parentId ?? '');
      return parentId && !data.units.some((candidate) => candidate.id === parentId) ? 'מסגרת האב נמחקה מאז הבקשה' : '';
    }
    if (!unit) return 'המסגרת נמחקה מאז הבקשה';
    return Object.keys(request.before).some((key) => (unit as any)[key] !== request.before[key]) ? 'המסגרת השתנתה מאז הבקשה' : '';
  }
  const event = data.events.find((candidate) => candidate.id === request.targetId);
  if (!event) return 'המופע נמחק מאז הבקשה';
  if (event.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
  return twinWarning(request, data, event) || ancestorTwinWarning(request, data, event);
}

/** Whether one of the events that blocked the request's dates still blocks. */
const stillBlocking = (request: ChangeRequest, data: Data) => request.blockers.split(',').filter(Boolean)
  .some((id) => data.events.some((candidate) => candidate.id === id && candidate.blockedUnits));

/** requestWarning for an "אישור" request: as for blocked dates, while its block step waits, and a clash of places. */
function approvalWarning(request: ChangeRequest, data: Data) {
  const event = data.events.find((candidate) => candidate.id === request.targetId);
  const existing = request.action === UPDATE || request.action === DELETE;
  if (existing && !event) return 'המופע נמחק מאז הבקשה';
  if (existing && event!.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
  if (request.action === RESTORE && event) return 'המופע כבר שוחזר מאז הבקשה';
  if (request.action === RESTORE && !binRecord(data, request.targetId, request.user, '')) return 'המופע כבר אינו בסל המחזור';
  const twin = twinWarning(request, data, event) || ancestorTwinWarning(request, data, event);
  if (twin) return twin;
  if (currentStep(request)?.kinds.includes('block') && !stillBlocking(request, data)) return 'החסימה הוסרה מאז הבקשה';
  // Another event (or pending request) at the same place of the list at the same time.
  return locationClashWarning(data, proposedBy(request, event), proposedFrom(data));
}

/** The event each request would make, on things as they are now (see proposedBy). */
export const proposedFrom = (data: Data) => (request: ChangeRequest) =>
  proposedBy(request, data.events.find((candidate) => candidate.id === request.targetId));

/** Who asked for a request, for the change log: username, and full name (as now, or as when asked). */
const askedBy = (data: Data, request: ChangeRequest) => ({
  user: request.user,
  userName: data.users.find((candidate) => candidate.username === request.user)?.fullName ?? request.userName ?? '',
});

/**
 * Refuses a change while a data file it needs is damaged: an events file (Database.requireIntact),
 * or with 'spaces' calendar-spaces.txt (Database.requireSpacesIntact).
 */
type Intact = (what?: 'spaces') => void;
const intact = (ctx: Context, role: string): Intact => (what) =>
  (what === 'spaces' ? ctx.database.requireSpacesIntact() : ctx.database.requireIntact(role));

/** Makes the change a request asks for, on things as they are now: only the fields it changes. */
/**
 * `requireIntact` (Database.requireIntact) refuses a change to the units tree - a unit added, moved
 * or deleted - while an events file is damaged.
 */
function applyRequest(data: Data, request: ChangeRequest, approver: StoredUser, now: string, requireIntact: Intact) {
  if (request.subject === UNIT) {
    const unit = data.units.find((candidate) => candidate.id === request.targetId);
    // Never carried by a request (see unitRequest); dropped all the same - the colour too, in a
    // request from before colours were set on their own (see saveUnitColor).
    const { internalDefault: _, audienceDefault: ____, needsApproval: __, color: ___, ...asked } = request.changes;
    if (request.action === ADD) {
      // Made again after a save that was cut short, and already there.
      if (unit) return;
      requireIntact();
      // Its colour comes from the unit above (see placeUnit).
      placeUnit(data, unitFrom({ icon: '', ...asked }, data, null, request.targetId), null);
    } else if (request.action === DELETE) {
      if (!unit) return;
      requireIntact();
      assertUnitDeletable(data, unit);
      // "תעסוקה": its stays, as when an administrator deletes it (see deleteUnit).
      requireIntact('spaces');
      deleteUnitOccupancy(data, unit, israelIsoDate(now), now, approver.username);
      data.units = data.units.filter((candidate) => candidate.id !== unit.id);
      recolor(data);
    } else {
      if (!unit) throw new ApiError(400, 'המסגרת נמחקה מאז הבקשה. אפשר רק לדחות אותה.');
      if (asked.parentId !== undefined && String(asked.parentId) !== unit.parentId) requireIntact();
      placeUnit(data, unitFrom(asked, data, unit, unit.id), unit);
    }
    return;
  }

  // A request whose event is made anew: from the recycle bin, or added.
  const anew = request.subject === BLOCKED || request.subject === DUPLICATE || request.subject === APPROVAL;
  if (anew && request.action === RESTORE) {
    // Back from the recycle bin of the editor who asked, as it was (see restoreEvent).
    const record = binRecord(data, request.targetId, request.user, '');
    const existing = data.events.find((event) => event.id === request.targetId);
    if (record && existing && existing.version === record.event.version && existing.updatedAt === record.event.updatedAt) {
      // Made again after a save cut short between two files: the bin is tidied.
      data.deleted = data.deleted.filter((candidate) => candidate !== record);
      return;
    }
    if (existing) throw new ApiError(400, 'המופע כבר קיים בלוח. אפשר רק לדחות את הבקשה.');
    if (!record) throw new ApiError(400, 'המופע כבר אינו בסל המחזור. אפשר רק לדחות את הבקשה.');
    const event = restorable(data, record);
    data.events.push(event);
    data.deleted = data.deleted.filter((candidate) => candidate !== record);
    recordChange(data, approver.username, RESTORE, null, event, askedBy(data, request));
    return;
  }

  if (anew && request.action === ADD) {
    // Made again after a save that was cut short, and already there.
    if (data.events.some((event) => event.id === request.targetId)) return;
    const event = {
      ...(request.changes as Partial<CalendarEvent>), id: request.targetId,
      createdBy: request.user, createdAt: now, updatedBy: approver.username, updatedAt: now, version: 1,
    } as CalendarEvent;
    normalizeAudience(event);
    shapeForLayer(event, data);
    // The place may have been renamed or deleted meanwhile.
    fitLocation(event, data);
    validateEvent(event, data);
    // Checked again on approval: the category may have been given to another מסגרת meanwhile.
    assertCategoryAllowed(data, event);
    // Not whether its מסגרת may choose the place (assertLocationChoosable): checked when sent, and a
    // request sent before the place was narrowed goes through, as an existing event keeps its place.
    assertLocationAllowed(data, event);
    // ...and the unit moved to the top, leaving the parent level without a unit above.
    assertAudienceAllowed(data.units, event);
    // The same event may have been added in the same unit meanwhile.
    assertNoDuplicate(data, event);
    data.events.push(event);
    recordChange(data, approver.username, 'יצירה', null, event, askedBy(data, request));
    return;
  }

  const index = data.events.findIndex((event) => event.id === request.targetId);
  if (index === -1) throw new ApiError(400, 'המופע נמחק מאז הבקשה. אפשר רק לדחות אותה.');
  const before = data.events[index];
  const who = approver.username;
  const asked = askedBy(data, request);
  if (request.action === DELETE) {
    data.events.splice(index, 1);
    recordChange(data, who, 'מחיקה', before, null, asked);
    // In the recycle bin of the editor who asked for the deletion (the site owner's decision).
    toRecycleBin(data, before, request.user, now);
    return;
  }
  const event: CalendarEvent = {
    ...before, ...(request.changes as Partial<CalendarEvent>), updatedBy: approver.username, updatedAt: now, version: before.version + 1,
  };
  // The parent level asked for as "" is none (see requestValue).
  normalizeAudience(event);
  shapeForLayer(event, data);
  fitLocation(event, data);
  validateEvent(event, data);
  assertCategoryAllowed(data, event, before);
  // Not assertLocationChoosable: see the addition above.
  assertLocationAllowed(data, event, before);
  assertAudienceAllowed(data.units, event, before);
  if (keyChanged(before, event)) assertNoDuplicate(data, event);
  data.events[index] = event;
  recordChange(data, who, 'עדכון', before, event, asked);
}

/**
 * Whether only an administrator can decide the request now: anything but a block request sent to
 * the editors of the blocking unit - and that one too while its event would have a twin in a unit
 * above (added after it was sent, say; see mayDecide). Worked out on each look, not stored.
 */
const adminOnly = (request: ChangeRequest, data: Data) =>
  request.subject === APPROVAL
    ? !deciderOf(currentStep(request), data) || (request.status === PENDING && twinAbove(request, data))
    : request.subject !== BLOCKED || !request.toUnit || (request.status === PENDING && twinAbove(request, data));

/**
 * Who a pending request waits for, in words ("לוח מיקומים"): "ממתין לאישור מסגרת X", or
 * "ממתין לאישור מנהל מערכת" while only an administrator can decide it (see adminOnly).
 */
export function waitingText(request: ChangeRequest, data: Data) {
  if (adminOnly(request, data)) return 'ממתין לאישור מנהל מערכת';
  if (request.subject === APPROVAL) return `ממתין לאישור ${deciderText(currentStep(request), data)}`;
  const unit = data.units.find((candidate) => candidate.id === request.toUnit);
  return unit ? `ממתין לאישור מסגרת ${unit.name}` : 'ממתין לאישור מנהל מערכת';
}

/**
 * The waiting line of a pending request in the list of requests: where an "אישור" request stands
 * (stepNote); for a "חסימה", "כפילות" or "מופע" request that would book a place of the list, who it
 * waits for (waitingText, as "לוח מיקומים" says it). None otherwise.
 */
function waitingNote(request: ChangeRequest, data: Data, proposed: (request: ChangeRequest) => CalendarEvent | undefined) {
  if (request.status !== PENDING) return '';
  if (request.subject === APPROVAL) return stepNote(request, data);
  if (!BOOKING_SUBJECTS.includes(request.subject) || request.action === DELETE) return '';
  const locationId = proposed(request)?.locationId;
  return locationId && data.locations.some((location) => location.id === locationId) ? waitingText(request, data) : '';
}

const withNote = (stepNote: string) => (stepNote ? { stepNote } : {});

export async function listRequests(ctx: Context) {
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  // Decided requests are listed as long as the files keep them.
  const since = Date.now() - KEPT_REQUESTS_MS;
  // An administrator sees every request; anyone else the ones they sent, and the ones for them to decide.
  // ...and an "אישור" request whose earlier step they approved.
  const seen = (request: ChangeRequest) => user.role === ADMIN || request.user === user.username || mayDecide(user, request)
    || !!request.steps?.some((step) => step.approvedBy === user.username);
  const nameOf = namesOf(data);
  const proposed = proposedFrom(data);
  return data.requests
    .filter((request) => seen(request) && (request.status === PENDING || Date.parse(request.decidedAt) > since))
    .map((request) => ({
      ...request, warning: request.status === PENDING ? requestWarning(request, data) : '', canDecide: mayDecide(user, request, data),
      adminOnly: adminOnly(request, data),
      ...withNote(waitingNote(request, data, proposed)),
      decidedByName: request.decidedBy ? nameOf(request.decidedBy) : '',
    }))
    .reverse();
}

export function createRequest(ctx: Context, body: any) {
  // Chosen once, outside the change, which may run more than once.
  const id = newId('R');
  const newUnitId = newId('U');
  const newEventId = newId('E');
  const time = new Date().toISOString();
  const since = binSince();
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const done = draft.requests.find((request) => request.id === id);
    if (done) return done;
    if (user.role === ADMIN) throw new ApiError(400, 'מנהל מערכת מבצע את השינוי ישירות, בלי בקשה.');
    const asked = [UNIT, BLOCKED, DUPLICATE, APPROVAL].includes(body.subject) ? body.subject : EVENT;
    // Blocked dates in a מסגרת that needs approval become an "אישור" request with a block step
    // (see approvalRequest); an "אישור" request with only blocked dates, a block request.
    const details: Partial<ChangeRequest> & Pick<ChangeRequest, 'targetId' | 'action'> =
      asked === UNIT ? unitRequest(body, draft, user, newUnitId)
        : asked === BLOCKED || asked === APPROVAL ? approvalRequest(body, draft, user, newEventId, since, asked)
          : asked === DUPLICATE ? duplicateRequest(body, draft, user, newEventId, since)
            : eventRequest(body, draft, user);
    const subject = details.subject ?? asked;
    const request = {
      id, subject, toUnit: '', blockers: '', blockedBy: '', ...details, note: text(body.note),
      user: user.username, userName: user.fullName, time, status: PENDING, decidedBy: '', decidedAt: '', reason: '',
    } as ChangeRequest;
    // A new request of the same person about the same thing replaces their pending one.
    if (request.action !== ADD) {
      draft.requests = draft.requests.filter(
        (other) => !(other.status === PENDING && other.subject === subject && other.targetId === request.targetId && other.user === request.user),
      );
    }
    draft.requests.push(request);
    return { ...request, warning: '', canDecide: false };
  });
}

/** What an editor asks to change in a locked event: the changed fields, checked as an edit would be. */
function eventRequest(body: any, draft: Data, user: StoredUser) {
  const event = draft.events.find((candidate) => candidate.id === text(body.targetId));
  if (!event) throw new ApiError(404, 'המופע לא נמצא');
  if (!event.locked) throw new ApiError(400, 'המופע אינו נעול; אפשר לשנות אותו ישירות.');
  assertCanEditEvent(user, draft, event);
  const action = body.action === DELETE ? DELETE : UPDATE;
  const changes: Record<string, unknown> = {};
  const before: Record<string, unknown> = {};
  if (action === UPDATE) {
    const proposed: CalendarEvent = { ...event, ...pickFields(body.changes ?? {}) };
    proposed.endDate ||= proposed.startDate;
    if (typeof body.changes?.showInGraph === 'boolean') proposed.showInGraph = body.changes.showInGraph;
    else if (defaultShowInGraph(proposed) !== defaultShowInGraph(event)) proposed.showInGraph = defaultShowInGraph(proposed);
    // Who it is shown to (see audience.ts).
    applyAudience(proposed, body.changes);
    if (body.changes?.links !== undefined) proposed.links = pickLinks(body.changes.links);
    proposed.blockedUnits = blockOnSave(user, draft, proposed, body.changes?.blockedUnits, event);
    shapeForLayer(proposed, draft);
    fitLocation(proposed, draft);
    validateEvent(proposed, draft);
    // Nor may the request move the event out of the editor's reach.
    assertCanEditEvent(user, draft, proposed);
    assertCategoryAllowed(draft, proposed, event);
    assertLocationAllowed(draft, proposed, event);
    assertLocationChoosable(draft, proposed, event);
    assertAudienceAllowed(draft.units, proposed, event);
    if (keyChanged(event, proposed)) assertNoDuplicate(draft, proposed);
    for (const key of EVENT_FIELDS) {
      if (differs(key, (proposed as any)[key], (event as any)[key]) || placeChanged(key, proposed, event)) {
        changes[key] = requestValue(proposed, key);
        before[key] = requestValue(event, key);
      }
    }
    if (!Object.keys(changes).length) throw new ApiError(400, 'לא שונה דבר במופע.');
  }
  return {
    targetId: event.id, action, changes, before, baseVersion: event.version,
    title: event.title, unitId: event.unitId, layerId: event.layerId, startDate: event.startDate, endDate: event.endDate,
  } as const;
}

/**
 * An editor's new event, or an event of theirs moved, in dates blocked for them: checked as the
 * change itself would be, except for the block. Decided by the editors of the unit that blocks.
 */
function blockedRequest(
  draft: Data, user: StoredUser, { action, current, proposed }: ReturnType<typeof proposeEvent>, blockers: CalendarEvent[],
) {
  const block = blockDetails(draft, current, proposed, blockers);
  return {
    ...eventDetails(action, current, proposed),
    // ...and when nobody edits that unit (an administrator's block, say), an administrator too.
    toUnit: block.unitId && draft.users.some((other) => other.active && other.role !== ADMIN && other.unitId === block.unitId) ? block.unitId : '',
    blockers: block.blockers,
    blockedBy: block.blockedBy,
  } as const;
}

/**
 * Who decides the blocked dates of a request, and what blocks, in words: the one unit that blocks
 * (`unitId`), or '' - an administrator.
 */
function blockDetails(draft: Data, current: CalendarEvent | undefined, proposed: CalendarEvent, blockers: CalendarEvent[]) {
  // The editors of the one unit that blocks decide; with blocks from several units, an administrator.
  const blockingUnits = [...new Set(blockers.map((blocker) => blocker.unitId))];
  // A block from a layer was set by an administrator: an administrator decides.
  const fromLayer = blockers.some((blocker) => blocker.layerId);
  // A twin in a unit above takes an administrator (see mayDecide), whoever set the block.
  const twinUp = (!current || keyChanged(current, proposed)) && !!ancestorDuplicate(draft, proposed);
  return {
    unitId: !twinUp && !fromLayer && blockingUnits.length === 1 ? blockingUnits[0] : '',
    blockers: blockers.map((blocker) => blocker.id).join(','),
    blockedBy: blockers.map((blocker) => `${blocker.title} (${blockerPlace(draft, blocker)})`).join(', '),
  };
}

/**
 * An editor's event in blocked dates, or in a מסגרת that needs approval (asked as `asked`, BLOCKED
 * or APPROVAL; a deletion only as APPROVAL): checked as the change itself would be, except for
 * these. Whatever was asked, the request is made for what the change needs: with a מסגרת to
 * approve, an "אישור" request whose steps are the blocked dates (if any) and then the מסגרת above
 * (see approvalSteps); with blocked dates only, a block request as before; with neither, refused.
 */
function approvalRequest(body: any, draft: Data, user: StoredUser, newEventId: string, since: string, asked: string) {
  if (body.action === DELETE) {
    if (asked !== APPROVAL) throw new ApiError(400, 'הבקשה אינה תקינה');
    const event = draft.events.find((candidate) => candidate.id === text(body.targetId));
    if (!event) throw new ApiError(404, 'המופע לא נמצא');
    if (event.locked) throw new ApiError(400, 'המופע נעול; יש לבקש את השינוי ממנהל מערכת.');
    assertCanEditEvent(user, draft, event);
    const steps = approvalSteps(user, draft.units, event, null, draft.locations);
    if (!steps.length) throw new ApiError(400, NO_APPROVAL_NEEDED);
    return {
      subject: APPROVAL, targetId: event.id, action: DELETE, changes: {}, before: {}, baseVersion: event.version,
      title: event.title, unitId: event.unitId, layerId: event.layerId, startDate: event.startDate, endDate: event.endDate,
      steps, step: 0,
    } as const;
  }
  const proposal = proposeEvent(body, draft, user, newEventId, since);
  const { current, proposed } = proposal;
  // As for a locked event (see eventRequest): a change that changes nothing is not asked for.
  if (proposal.action === UPDATE && !Object.keys(eventDetails(UPDATE, current, proposed).changes).length) {
    throw new ApiError(400, 'לא שונה דבר במופע.');
  }
  // As when saving: an event already inside blocked dates may be changed, as long as it is not moved.
  const moved = !current || current.startDate !== proposed.startDate || current.endDate !== proposed.endDate;
  const blockers = moved || asked === BLOCKED ? blockersOf(user, draft, proposed) : [];
  // The מסגרת above a marked one, and the מסגרת responsible for a place of the list.
  const forUnit = approvalSteps(user, draft.units, current, proposed, draft.locations);
  if (!forUnit.length) {
    if (!blockers.length) {
      throw new ApiError(400, asked === BLOCKED ? 'התאריכים אינם חסומים; אפשר לשמור ישירות.' : NO_APPROVAL_NEEDED);
    }
    return { subject: BLOCKED, ...blockedRequest(draft, user, proposal, blockers) } as const;
  }
  const steps: ApprovalStep[] = [];
  const block = blockers.length ? blockDetails(draft, current, proposed, blockers) : null;
  if (block) addStep(steps, block.unitId, ['block']);
  for (const step of forUnit) addStep(steps, step.unitId, step.kinds);
  return {
    subject: APPROVAL, ...eventDetails(proposal.action, current, proposed),
    blockers: block?.blockers ?? '', blockedBy: block?.blockedBy ?? '', steps, step: 0,
  } as const;
}

const NO_APPROVAL_NEEDED = 'השינוי אינו דורש אישור; אפשר לשמור ישירות.';

/**
 * An editor's new event, or an event of theirs changed, whose twin is in a unit above, confirmed
 * by them: checked as the change itself would be, except for the twin above. Decided by an
 * administrator.
 */
function duplicateRequest(body: any, draft: Data, user: StoredUser, newEventId: string, since: string) {
  const { action, current, proposed } = proposeEvent(body, draft, user, newEventId, since);
  // Blocked dates are asked of whoever set the block (a blocked request), first.
  if (!current || current.startDate !== proposed.startDate || current.endDate !== proposed.endDate) assertNotBlocked(user, draft, proposed);
  if ((current && !keyChanged(current, proposed)) || !ancestorDuplicate(draft, proposed)) {
    throw new ApiError(400, 'אין מופע זהה במסגרות שמעל; אפשר לשמור ישירות.');
  }
  return eventDetails(action, current, proposed);
}

/** What a request about an event keeps: the fields that change (all of them, for a new event). */
function eventDetails(action: typeof ADD | typeof UPDATE | typeof RESTORE, current: CalendarEvent | undefined, proposed: CalendarEvent) {
  const changes: Record<string, unknown> = {};
  const before: Record<string, unknown> = {};
  for (const key of EVENT_FIELDS) {
    if (!current || differs(key, (proposed as any)[key], (current as any)[key]) || placeChanged(key, proposed, current)) {
      changes[key] = requestValue(proposed, key);
      if (current) before[key] = requestValue(current, key);
    }
  }
  return {
    targetId: proposed.id, action, changes, before, baseVersion: current?.version ?? 0,
    // A layer's event too (a place of the list needs approval there as well): kept with the layer's events.
    title: proposed.title, unitId: proposed.unitId, layerId: proposed.layerId ?? '', startDate: proposed.startDate, endDate: proposed.endDate,
  } as const;
}

/**
 * An editor's new event (`action` ADD), a change to an event of theirs, or an event of theirs
 * restored from their recycle bin (`action` RESTORE, `targetId` its id), as a request would make
 * it: checked as the change itself would be, except for blocked dates and a twin in a unit above.
 */
function proposeEvent(body: any, draft: Data, user: StoredUser, newEventId: string, since: string) {
  if (body.action === RESTORE) {
    const id = text(body.targetId);
    const record = binRecord(draft, id, user.username, since);
    if (!record) throw new ApiError(404, 'המופע לא נמצא בסל המחזור.');
    if (draft.events.some((event) => event.id === id)) throw new ApiError(409, 'המופע כבר קיים בלוח.');
    return { action: RESTORE, current: undefined, proposed: restorable(draft, record, user) } as const;
  }
  const action: typeof ADD | typeof UPDATE = body.action === UPDATE ? UPDATE : ADD;
  const current = action === UPDATE ? draft.events.find((candidate) => candidate.id === text(body.targetId)) : undefined;
  if (action === UPDATE && !current) throw new ApiError(404, 'המופע לא נמצא');
  if (current?.locked) throw new ApiError(400, 'המופע נעול; יש לבקש את השינוי ממנהל מערכת.');
  if (current) assertCanEditEvent(user, draft, current);

  const proposed = {
    ...(current ?? {
      startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(draft)[0].name, locked: false, links: [], id: newEventId,
    }),
    ...pickFields(body.changes ?? {}),
  } as CalendarEvent;
  proposed.endDate ||= proposed.startDate;
  if (typeof body.changes?.showInGraph === 'boolean') proposed.showInGraph = body.changes.showInGraph;
  else if (!current || defaultShowInGraph(proposed) !== defaultShowInGraph(current)) proposed.showInGraph = defaultShowInGraph(proposed);
  if (typeof body.changes?.internal === 'boolean') proposed.internal = body.changes.internal;
  else if (!current) proposed.internal = false;
  // Who it is shown to: internal, the parent level or everyone (see audience.ts).
  applyAudience(proposed, { audience: body.changes?.audience });
  if (body.changes?.links !== undefined) proposed.links = pickLinks(body.changes.links);
  proposed.blockedUnits = blockOnSave(user, draft, proposed, body.changes?.blockedUnits, current);
  shapeForLayer(proposed, draft);
  fitLocation(proposed, draft);
  validateEvent(proposed, draft);
  assertCanEditEvent(user, draft, proposed);
  assertCategoryAllowed(draft, proposed, current);
  assertLocationAllowed(draft, proposed, current);
  assertLocationChoosable(draft, proposed, current);
  assertAudienceAllowed(draft.units, proposed, current);
  // The same event twice in one unit is refused, request or not.
  if (!current || keyChanged(current, proposed)) assertNoDuplicate(draft, proposed);
  return { action, current, proposed };
}

/** A unit not yet in the data, with the colour it would get there (see applyColors). */
const colored = (data: Data, unit: Unit) =>
  applyColors([...data.units, unit], data.layers).units.find((candidate) => candidate.id === unit.id)!;

/**
 * What an editor asks to change in the units beneath their own (or in the icon of their own unit),
 * checked as the change itself would be. Never a colour: an editor chooses the colours of the units
 * beneath their own at once, without a request (see saveUnitColor).
 */
function unitRequest(body: any, draft: Data, user: StoredUser, newUnitId: string) {
  const action = [ADD, DELETE].includes(body.action) ? body.action : UPDATE;
  // How new events start (internal, or "משותף") is an administrator's choice, never asked for: a new
  // unit gets the level rule (see unitFrom), a changed one keeps its own.
  // Nor whether it needs approval: set on its own (see setUnitApproval). Nor the colour.
  const { internalDefault: _, audienceDefault: ____, needsApproval: __, color: ___, ...asked } = body.changes ?? {};
  const changes: Record<string, unknown> = {};
  const before: Record<string, unknown> = {};
  let unit: Unit;
  if (action === ADD) {
    unit = unitFrom({ name: '', color: '', icon: '', ...asked }, draft, null, newUnitId);
    assertMayPlaceUnder(user, draft.units, unit.parentId);
    // Never a top unit (see assertMayPlaceUnder): its colour comes from the unit above, not asked for.
    validateUnit(colored(draft, unit), draft);
    for (const key of UNIT_FIELDS) if (key !== 'color') changes[key] = (unit as any)[key];
  } else {
    const current = draft.units.find((candidate) => candidate.id === text(body.targetId));
    if (!current) throw new ApiError(404, 'המסגרת לא נמצאה');
    // An editor's own unit: only its icon can be asked for.
    const own = user.role !== ADMIN && current.id === user.unitId && action === UPDATE;
    if (!own) assertMayChangeUnit(user, draft.units, current.id);
    unit = current;
    if (action === DELETE) {
      assertUnitDeletable(draft, current);
    } else {
      const proposed = unitFrom(asked, draft, current, current.id);
      if (!own) assertMayPlaceUnder(user, draft.units, proposed.parentId);
      validateUnit(proposed, { ...draft, units: draft.units.map((other) => (other.id === current.id ? proposed : other)) });
      for (const key of UNIT_FIELDS) {
        if ((proposed as any)[key] !== (current as any)[key]) {
          changes[key] = (proposed as any)[key];
          before[key] = (current as any)[key];
        }
      }
      if (!Object.keys(changes).length) throw new ApiError(400, 'לא שונה דבר במסגרת.');
      if (own && Object.keys(changes).some((key) => key !== 'icon')) throw new ApiError(403, 'במסגרת שלך אפשר לבקש לשנות רק את הסמל');
    }
  }
  return {
    targetId: unit.id, action, changes, before, baseVersion: 0,
    title: String(changes.name ?? unit.name), unitId: action === ADD ? unit.parentId : unit.id, layerId: '', startDate: '', endDate: '',
  } as const;
}

/**
 * "תעסוקה": a מסגרת deleted by approving a request loses its stays, so a copy of all the data is
 * kept first, as when an administrator deletes it (see deleteUnit, Database.mutateWithCopy).
 * `approved` - the requests approved by this change.
 */
function unitsGoneCopyLabel(before: Data, approved: Set<string>, now: string) {
  const today = israelIsoDate(now);
  const names = before.requests
    .filter((request) => approved.has(request.id) && request.subject === UNIT && request.action === DELETE)
    .map((request) => before.units.find((unit) => unit.id === request.targetId))
    .filter((unit): unit is Unit => !!unit && before.stays.some((stay) => stay.unitId === unit.id && stay.end > today))
    .map((unit) => unit.name);
  if (!names.length) return null;
  return `לפני מחיקת ${names.length === 1 ? 'מסגרת' : 'מסגרות'} ${names.join(', ')}`;
}

export function decideRequest(ctx: Context, id: string, decision: string, body: any) {
  const now = new Date().toISOString();
  const copyLabel = (before: Data, result: ChangeRequest) =>
    (result.status === APPROVED && result.decidedAt === now ? unitsGoneCopyLabel(before, new Set([id]), now) : null);
  return ctx.database.mutateWithCopy(copyLabel, (draft) => {
    const admin = ctx.requireUser(draft);
    const request = draft.requests.find((candidate) => candidate.id === id);
    if (!request) throw new ApiError(404, 'הבקשה לא נמצאה');
    // Decided by this very change, in a save that was cut short (a step of it, too).
    if (request.status !== PENDING && request.decidedAt === now) return { ...request, warning: '' };
    if (request.steps?.some((step) => step.approvedAt === now && step.approvedBy === admin.username)) return { ...request, warning: '' };
    if (!mayDecide(admin, request, draft)) throw new ApiError(403, 'אין לך הרשאה להחליט על הבקשה הזו');
    if (request.status !== PENDING) throw new ApiError(409, 'כבר הוחלט על הבקשה הזו');
    if (decision === 'approve') {
      approve(draft, request, admin, now, intact(ctx, admin.role));
    } else {
      // Rejected at any step: it ends there, with the reason.
      Object.assign(request, { status: REJECTED, decidedBy: admin.username, decidedAt: now, reason: text(body.reason) });
    }
    return { ...request, warning: '' };
  });
}

/**
 * Approves a request: makes the change and marks it approved. An "אישור" request approved by an
 * editor at a step that is not the last moves on to the next step instead (seen by its approvers
 * only from now on); an administrator's approval completes it at once, at any step.
 */
function approve(draft: Data, request: ChangeRequest, user: StoredUser, now: string, requireIntact: Intact) {
  const index = request.step ?? 0;
  const steps = request.steps ?? [];
  if (request.subject === APPROVAL && user.role !== ADMIN && index < steps.length - 1) {
    steps[index] = { ...steps[index], approvedBy: user.username, approvedAt: now };
    request.step = index + 1;
    return;
  }
  applyRequest(draft, request, user, now, requireIntact);
  if (steps[index]) steps[index] = { ...steps[index], approvedBy: user.username, approvedAt: now };
  Object.assign(request, { status: APPROVED, decidedBy: user.username, decidedAt: now, reason: '' });
}

/**
 * Approves every pending request that needs no closer look, oldest first. Several requests on
 * the same event are approved one after another, unless a later one asks to change a field an
 * earlier one in the same go has changed: that one is left, with its warning. A request that
 * fails when made (a unit still in use, say) is left too. An "אישור" request is approved at its
 * step only (see approve), and never with a warning (a clash of places among them).
 */
export function approveAll(ctx: Context, body: any) {
  const now = new Date().toISOString();
  // With `ids`, only those requests (the ones in view).
  const only = Array.isArray(body.ids) ? new Set(body.ids.map(String)) : null;
  /** The requests approved in full by this change, set by each attempt of it. */
  let approvedNow = new Set<string>();
  const copyLabel = (before: Data) => unitsGoneCopyLabel(before, approvedNow, now);
  return ctx.database.mutateWithCopy(copyLabel, (draft) => {
    const admin = ctx.requireUser(draft);
    const touched = new Map<string, { version: number; fields: Set<string> }>();
    let left = 0;
    const queue = draft.requests.filter(
      (candidate) => candidate.status === PENDING && mayDecide(admin, candidate, draft) && (!only || only.has(candidate.id)),
    );
    for (const request of queue) {
      // An event with a twin in a unit above is approved one by one, knowingly (its warning says where).
      if (request.subject === DUPLICATE || twinAbove(request, draft)) {
        left += 1;
        continue;
      }
      let clean: boolean;
      if (request.subject === UNIT || request.subject === BLOCKED || request.subject === APPROVAL) {
        clean = !requestWarning(request, draft);
      } else {
        const event = draft.events.find((candidate) => candidate.id === request.targetId);
        const fields = Object.keys(request.changes);
        const earlier = touched.get(request.targetId);
        clean =
          !!event &&
          (event.version === request.baseVersion ||
            (!!earlier && earlier.version === request.baseVersion && request.action !== DELETE && !fields.some((key) => earlier.fields.has(key))));
        if (clean) {
          if (!earlier) touched.set(request.targetId, { version: event!.version, fields: new Set() });
          for (const key of fields) touched.get(request.targetId)!.fields.add(key);
        }
      }
      if (!clean) {
        left += 1;
        continue;
      }
      try {
        approve(draft, request, admin, now, intact(ctx, admin.role));
      } catch (error) {
        if (!(error instanceof ApiError)) throw error;
        left += 1;
        continue;
      }
    }
    // Counted from the data, not as approved in this run: made again after a save that was cut
    // short, the ones approved the first time are no longer pending, yet were approved by this go.
    // A step of an "אישור" request approved counts too.
    const approved = draft.requests.filter(
      (request) => (!only || only.has(request.id)) && (
        (request.status === APPROVED && request.decidedBy === admin.username && request.decidedAt === now)
        || !!request.steps?.some((step) => step.approvedBy === admin.username && step.approvedAt === now)),
    ).length;
    approvedNow = new Set(draft.requests
      .filter((request) => request.status === APPROVED && request.decidedBy === admin.username && request.decidedAt === now)
      .map((request) => request.id));
    return { approved, left };
  });
}
