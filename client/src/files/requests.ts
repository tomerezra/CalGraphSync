// Requests and approvals.
// Waiting for a decision: changing or deleting a locked event, and an editor's changes to the
// units beneath their own (for an administrator); an editor's event in dates blocked for them
// (for the editors of the unit that blocks, or an administrator). Approving makes the change.
import { APPROVED, type CalendarEvent, type ChangeRequest, PENDING, REJECTED, type Unit } from '../types.ts';
import { DAY_MS } from '../dates.ts';
import { type Data, type StoredUser } from './database.ts';
import {
  ADMIN,
  ApiError,
  assertCanEditEvent,
  assertMayChangeUnit,
  assertMayPlaceUnder,
  blockersOf,
  defaultShowInGraph,
  differs,
  newId,
  recordChange,
  resolveBlockedUnits,
  shapeForLayer,
  statusesOf,
  TEXT_FIELDS,
  validateEvent,
  validateUnit,
} from './rules.ts';
import { ADD, BLOCKED, type Context, DELETE, EVENT, text, UNIT, UPDATE } from './context.ts';
import { namesOf } from './changes.ts';
import { pickFields, toRecycleBin } from './events.ts';
import { assertUnitDeletable, unitFrom } from './units.ts';

/** Decided requests are listed this long. */
const KEEP_REQUESTS_MS = 7 * DAY_MS;
/** What a request about an event may change: what an editor may change in the form. */
const EVENT_FIELDS = [...TEXT_FIELDS, 'showInGraph', 'blockedUnits', 'internal'];
const UNIT_FIELDS = ['name', 'parentId', 'color', 'order', 'icon'];

/** Whether the user may approve or reject the request. */
function mayDecide(user: StoredUser, request: ChangeRequest) {
  if (user.role === ADMIN) return true;
  return request.subject === BLOCKED && !!request.toUnit && user.unitId === request.toUnit && user.username !== request.user;
}

/** Why a pending request needs a closer look before it is approved, if it does. */
function requestWarning(request: ChangeRequest, data: Data) {
  if (request.subject === BLOCKED) {
    const event = data.events.find((candidate) => candidate.id === request.targetId);
    if (request.action === UPDATE && !event) return 'המופע נמחק מאז הבקשה';
    if (request.action === UPDATE && event!.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
    const stillBlocking = request.blockers.split(',').filter(Boolean)
      .some((id) => data.events.some((candidate) => candidate.id === id && candidate.blockedUnits));
    return stillBlocking ? '' : 'החסימה הוסרה מאז הבקשה';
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
  return '';
}

/** Who asked for a request, for the change log: username, and full name (as now, or as when asked). */
const askedBy = (data: Data, request: ChangeRequest) => ({
  user: request.user,
  userName: data.users.find((candidate) => candidate.username === request.user)?.fullName ?? request.userName ?? '',
});

/** Makes the change a request asks for, on things as they are now: only the fields it changes. */
function applyRequest(data: Data, request: ChangeRequest, approver: StoredUser, now: string) {
  if (request.subject === UNIT) {
    const unit = data.units.find((candidate) => candidate.id === request.targetId);
    if (request.action === ADD) {
      // Made again after a save that was cut short, and already there.
      if (unit) return;
      const added = unitFrom({ icon: '', ...request.changes }, data, null, request.targetId);
      validateUnit(added, data);
      data.units.push(added);
    } else if (request.action === DELETE) {
      if (!unit) return;
      assertUnitDeletable(data, unit);
      data.units = data.units.filter((candidate) => candidate.id !== unit.id);
    } else {
      if (!unit) throw new ApiError(400, 'המסגרת נמחקה מאז הבקשה. אפשר רק לדחות אותה.');
      const changed = unitFrom(request.changes, data, unit, unit.id);
      data.units = data.units.map((candidate) => (candidate.id === unit.id ? changed : candidate));
      validateUnit(changed, data);
    }
    return;
  }

  if (request.subject === BLOCKED && request.action === ADD) {
    // Made again after a save that was cut short, and already there.
    if (data.events.some((event) => event.id === request.targetId)) return;
    const event = {
      ...(request.changes as Partial<CalendarEvent>), id: request.targetId,
      createdBy: request.user, createdAt: now, updatedBy: approver.username, updatedAt: now, version: 1,
    } as CalendarEvent;
    shapeForLayer(event, data);
    validateEvent(event, data);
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
  shapeForLayer(event, data);
  validateEvent(event, data);
  data.events[index] = event;
  recordChange(data, who, 'עדכון', before, event, asked);
}

export async function listRequests(ctx: Context) {
  const data = await ctx.data(true);
  const user = ctx.requireUser(data);
  const since = Date.now() - KEEP_REQUESTS_MS;
  // An administrator sees every request; anyone else the ones they sent, and the ones for them to decide.
  const seen = (request: ChangeRequest) => user.role === ADMIN || request.user === user.username || mayDecide(user, request);
  const nameOf = namesOf(data);
  return data.requests
    .filter((request) => seen(request) && (request.status === PENDING || Date.parse(request.decidedAt) > since))
    .map((request) => ({
      ...request, warning: request.status === PENDING ? requestWarning(request, data) : '', canDecide: mayDecide(user, request),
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
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const done = draft.requests.find((request) => request.id === id);
    if (done) return done;
    if (user.role === ADMIN) throw new ApiError(400, 'מנהל מערכת מבצע את השינוי ישירות, בלי בקשה.');
    const subject = body.subject === UNIT || body.subject === BLOCKED ? body.subject : EVENT;
    const details =
      subject === UNIT ? unitRequest(body, draft, user, newUnitId)
        : subject === BLOCKED ? blockedRequest(body, draft, user, newEventId)
          : eventRequest(body, draft, user);
    const request: ChangeRequest = {
      id, subject, toUnit: '', blockers: '', blockedBy: '', ...details, note: text(body.note),
      user: user.username, userName: user.fullName, time, status: PENDING, decidedBy: '', decidedAt: '', reason: '',
    };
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
    if (typeof body.changes?.internal === 'boolean') proposed.internal = body.changes.internal;
    proposed.blockedUnits = proposed.layerId
      ? ''
      : resolveBlockedUnits(user, draft.units, body.changes?.blockedUnits, event.blockedUnits);
    shapeForLayer(proposed, draft);
    validateEvent(proposed, draft);
    // Nor may the request move the event out of the editor's reach.
    assertCanEditEvent(user, draft, proposed);
    for (const key of EVENT_FIELDS) {
      if (differs(key, (proposed as any)[key], (event as any)[key])) {
        changes[key] = (proposed as any)[key];
        before[key] = (event as any)[key];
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
function blockedRequest(body: any, draft: Data, user: StoredUser, newEventId: string) {
  const action = body.action === UPDATE ? UPDATE : ADD;
  const current = action === UPDATE ? draft.events.find((candidate) => candidate.id === text(body.targetId)) : undefined;
  if (action === UPDATE && !current) throw new ApiError(404, 'המופע לא נמצא');
  if (current?.locked) throw new ApiError(400, 'המופע נעול; יש לבקש את השינוי ממנהל מערכת.');
  if (current) assertCanEditEvent(user, draft, current);

  const proposed = {
    ...(current ?? {
      startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(draft)[0].name, locked: false, id: newEventId,
    }),
    ...pickFields(body.changes ?? {}),
  } as CalendarEvent;
  proposed.endDate ||= proposed.startDate;
  if (typeof body.changes?.showInGraph === 'boolean') proposed.showInGraph = body.changes.showInGraph;
  else if (!current || defaultShowInGraph(proposed) !== defaultShowInGraph(current)) proposed.showInGraph = defaultShowInGraph(proposed);
  if (typeof body.changes?.internal === 'boolean') proposed.internal = body.changes.internal;
  else if (!current) proposed.internal = false;
  proposed.blockedUnits = proposed.layerId
    ? ''
    : resolveBlockedUnits(user, draft.units, body.changes?.blockedUnits, current?.blockedUnits ?? '');
  shapeForLayer(proposed, draft);
  validateEvent(proposed, draft);
  assertCanEditEvent(user, draft, proposed);

  const blockers = blockersOf(user, draft, proposed);
  if (!blockers.length) throw new ApiError(400, 'התאריכים אינם חסומים; אפשר לשמור ישירות.');
  // The editors of the one unit that blocks decide; with blocks from several units, an administrator.
  const blockingUnits = [...new Set(blockers.map((blocker) => blocker.unitId))];
  const unitName = (unitId: string) => draft.units.find((unit) => unit.id === unitId)?.name ?? '';

  const changes: Record<string, unknown> = {};
  const before: Record<string, unknown> = {};
  for (const key of EVENT_FIELDS) {
    if (!current || differs(key, (proposed as any)[key], (current as any)[key])) {
      changes[key] = (proposed as any)[key];
      if (current) before[key] = (current as any)[key];
    }
  }
  return {
    targetId: proposed.id, action, changes, before, baseVersion: current?.version ?? 0,
    title: proposed.title, unitId: proposed.unitId, layerId: '', startDate: proposed.startDate, endDate: proposed.endDate,
    // ...and when nobody edits that unit (an administrator's block, say), an administrator too.
    toUnit: blockingUnits.length === 1 && draft.users.some((other) => other.active && other.role !== ADMIN && other.unitId === blockingUnits[0])
      ? blockingUnits[0]
      : '',
    blockers: blockers.map((blocker) => blocker.id).join(','),
    blockedBy: blockers.map((blocker) => `${blocker.title} (${unitName(blocker.unitId)})`).join(', '),
  } as const;
}

/**
 * What an editor asks to change in the units beneath their own (or in the colour and icon of
 * their own unit), checked as the change itself would be.
 */
function unitRequest(body: any, draft: Data, user: StoredUser, newUnitId: string) {
  const action = [ADD, DELETE].includes(body.action) ? body.action : UPDATE;
  const changes: Record<string, unknown> = {};
  const before: Record<string, unknown> = {};
  let unit: Unit;
  if (action === ADD) {
    unit = unitFrom({ name: '', color: '', icon: '', ...body.changes }, draft, null, newUnitId);
    assertMayPlaceUnder(user, draft.units, unit.parentId);
    validateUnit(unit, draft);
    for (const key of UNIT_FIELDS) changes[key] = (unit as any)[key];
  } else {
    const current = draft.units.find((candidate) => candidate.id === text(body.targetId));
    if (!current) throw new ApiError(404, 'המסגרת לא נמצאה');
    // An editor's own unit: only its colour and icon can be asked for.
    const own = user.role !== ADMIN && current.id === user.unitId && action === UPDATE;
    if (!own) assertMayChangeUnit(user, draft.units, current.id);
    unit = current;
    if (action === DELETE) {
      assertUnitDeletable(draft, current);
    } else {
      const proposed = unitFrom(body.changes ?? {}, draft, current, current.id);
      if (!own) assertMayPlaceUnder(user, draft.units, proposed.parentId);
      validateUnit(proposed, { ...draft, units: draft.units.map((other) => (other.id === current.id ? proposed : other)) });
      for (const key of UNIT_FIELDS) {
        if ((proposed as any)[key] !== (current as any)[key]) {
          changes[key] = (proposed as any)[key];
          before[key] = (current as any)[key];
        }
      }
      if (!Object.keys(changes).length) throw new ApiError(400, 'לא שונה דבר במסגרת.');
      if (own && Object.keys(changes).some((key) => !['color', 'icon'].includes(key))) {
        throw new ApiError(403, 'במסגרת שלך אפשר לבקש לשנות רק את הצבע והסמל');
      }
    }
  }
  return {
    targetId: unit.id, action, changes, before, baseVersion: 0,
    title: String(changes.name ?? unit.name), unitId: action === ADD ? unit.parentId : unit.id, layerId: '', startDate: '', endDate: '',
  } as const;
}

export function decideRequest(ctx: Context, id: string, decision: string, body: any) {
  const now = new Date().toISOString();
  return ctx.database.mutate((draft) => {
    const admin = ctx.requireUser(draft);
    const request = draft.requests.find((candidate) => candidate.id === id);
    if (!request) throw new ApiError(404, 'הבקשה לא נמצאה');
    if (!mayDecide(admin, request)) throw new ApiError(403, 'אין לך הרשאה להחליט על הבקשה הזו');
    // Decided by this very change, in a save that was cut short.
    if (request.status !== PENDING && request.decidedAt === now) return { ...request, warning: '' };
    if (request.status !== PENDING) throw new ApiError(409, 'כבר הוחלט על הבקשה הזו');
    if (decision === 'approve') applyRequest(draft, request, admin, now);
    Object.assign(request, {
      status: decision === 'approve' ? APPROVED : REJECTED, decidedBy: admin.username, decidedAt: now,
      reason: decision === 'reject' ? text(body.reason) : '',
    });
    return { ...request, warning: '' };
  });
}

/**
 * Approves every pending request that needs no closer look, oldest first. Several requests on
 * the same event are approved one after another, unless a later one asks to change a field an
 * earlier one in the same go has changed: that one is left, with its warning. A request that
 * fails when made (a unit still in use, say) is left too.
 */
export function approveAll(ctx: Context, body: any) {
  const now = new Date().toISOString();
  // With `ids`, only those requests (the ones in view).
  const only = Array.isArray(body.ids) ? new Set(body.ids.map(String)) : null;
  return ctx.database.mutate((draft) => {
    const admin = ctx.requireUser(draft);
    const touched = new Map<string, { version: number; fields: Set<string> }>();
    let approved = 0;
    let left = 0;
    const queue = draft.requests.filter(
      (candidate) => candidate.status === PENDING && mayDecide(admin, candidate) && (!only || only.has(candidate.id)),
    );
    for (const request of queue) {
      let clean: boolean;
      if (request.subject === UNIT || request.subject === BLOCKED) {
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
        applyRequest(draft, request, admin, now);
      } catch (error) {
        if (!(error instanceof ApiError)) throw error;
        left += 1;
        continue;
      }
      Object.assign(request, { status: APPROVED, decidedBy: admin.username, decidedAt: now, reason: '' });
      approved += 1;
    }
    return { approved, left };
  });
}
