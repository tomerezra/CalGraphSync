import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { assertCanEditEvent, requireLogin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { defaultShowInGraph, statusesOf } from '../store/schema.js';
import { ADMIN } from '../users.js';
import { audit, blockersOf, EDITABLE, resolveBlockedUnits, shapeForLayer, validate } from './events.js';
import { assertMayChangeUnit, assertMayPlaceUnder, assertUnitDeletable, unitFields, validateUnit } from './settings.js';

// Requests waiting for a decision:
//  - about an event: to change or delete a locked event, asked by whoever may edit it;
//  - about a unit: an editor's change to the units beneath their own (adding, changing, deleting);
//  - about blocked dates: an editor's new event (or an event moved) in dates blocked for them.
// The first two are for an administrator. The third is for the editors of the unit that set the
// block - or, when the blocks come from several units, for an administrator - and administrators
// can always decide it too. Approving makes the change; rejecting leaves things as they are.

export const PENDING = 'ממתינה';
export const APPROVED = 'אושרה';
export const REJECTED = 'נדחתה';
export const EVENT = 'מופע';
export const UNIT = 'מסגרת';
export const BLOCKED = 'חסימה';
export const ADD = 'הוספה';
export const UPDATE = 'עדכון';
export const DELETE = 'מחיקה';
/** Decided requests are kept this long, then dropped. */
const KEEP_MS = 7 * 24 * 60 * 60 * 1000;
/** What a request about an event may change: what an editor may change in the form. */
const EVENT_FIELDS = [...EDITABLE, 'showInGraph', 'blockedUnits', 'internal'];
// Events saved before `internal` existed have none: absent and false are the same.
const differs = (key, a, b) => (key === 'internal' ? !!a !== !!b : a !== b);
const UNIT_FIELDS = ['name', 'parentId', 'color', 'order', 'icon'];

const text = (value) => String(value ?? '').trim();
const newId = (prefix) => `${prefix}-${randomUUID().slice(0, 8)}`;
const parse = (json) => {
  try {
    return json ? JSON.parse(json) : {};
  } catch {
    return {};
  }
};

/** Drops the requests decided more than a week ago. */
function prune(tables) {
  const since = Date.now() - KEEP_MS;
  tables.requests = tables.requests.filter((request) => request.status === PENDING || Date.parse(request.decidedAt) > since);
}

/** Whether the user may approve or reject the request. */
function mayDecide(user, request) {
  if (user.role === ADMIN) return true;
  return request.subject === BLOCKED && !!request.toUnit && user.unitId === request.toUnit && user.username !== request.user;
}

/** Why a pending request needs a closer look before it is approved, if it does. */
function warningOf(request, tables) {
  if (request.subject === BLOCKED) {
    const event = tables.events.find((candidate) => candidate.id === request.targetId);
    if (request.action === UPDATE && !event) return 'המופע נמחק מאז הבקשה';
    if (request.action === UPDATE && event.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
    const stillBlocking = String(request.blockers ?? '').split(',').filter(Boolean)
      .some((id) => tables.events.some((candidate) => candidate.id === id && candidate.blockedUnits));
    return stillBlocking ? '' : 'החסימה הוסרה מאז הבקשה';
  }
  if (request.subject === UNIT) {
    const unit = tables.units.find((candidate) => candidate.id === request.targetId);
    if (request.action === ADD) {
      const parentId = parse(request.changes).parentId;
      return parentId && !tables.units.some((candidate) => candidate.id === parentId) ? 'מסגרת האב נמחקה מאז הבקשה' : '';
    }
    if (!unit) return 'המסגרת נמחקה מאז הבקשה';
    const before = parse(request.before);
    return Object.keys(before).some((key) => unit[key] !== before[key]) ? 'המסגרת השתנתה מאז הבקשה' : '';
  }
  const event = tables.events.find((candidate) => candidate.id === request.targetId);
  if (!event) return 'המופע נמחק מאז הבקשה';
  if (event.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
  return '';
}

/** A request as sent to the browser, with its changes as objects, and whether `user` decides it. */
function shown(request, tables, user) {
  return {
    ...request,
    changes: parse(request.changes),
    before: parse(request.before),
    warning: request.status === PENDING ? warningOf(request, tables) : '',
    canDecide: !!user && mayDecide(user, request),
  };
}

/**
 * Makes the change a request asks for, on things as they are now: only the fields it changes.
 * `approver` is the administrator; the change log names both.
 */
function apply(tables, request, approver, now) {
  const changes = parse(request.changes);
  if (request.subject === UNIT) {
    const unit = tables.units.find((candidate) => candidate.id === request.targetId);
    if (request.action === ADD) {
      const added = { id: request.targetId, ...unitFields({ icon: '', ...changes }, tables) };
      validateUnit(added, tables);
      tables.units.push(added);
    } else if (!unit) {
      throw new HttpError(400, 'המסגרת נמחקה מאז הבקשה. אפשר רק לדחות אותה.');
    } else if (request.action === DELETE) {
      assertUnitDeletable(tables, unit);
      tables.units.splice(tables.units.indexOf(unit), 1);
    } else {
      const changed = { ...unit, ...unitFields(changes, tables, unit) };
      validateUnit(changed, tables);
      Object.assign(unit, changed);
    }
    return;
  }

  if (request.subject === BLOCKED && request.action === ADD) {
    // Made again after a save that was cut short, and already there.
    if (tables.events.some((event) => event.id === request.targetId)) return;
    const event = {
      ...changes, id: request.targetId, createdBy: request.user, createdAt: now, updatedBy: approver.username, updatedAt: now, version: 1,
    };
    shapeForLayer(event, tables);
    validate(event, tables);
    tables.events.push(event);
    audit(tables, `${approver.username} (אישור בקשה של ${request.user})`, 'יצירה', null, event);
    return;
  }

  const index = tables.events.findIndex((event) => event.id === request.targetId);
  if (index === -1) throw new HttpError(400, 'המופע נמחק מאז הבקשה. אפשר רק לדחות אותה.');
  const before = tables.events[index];
  const who = `${approver.username} (אישור בקשה של ${request.user})`;
  if (request.action === DELETE) {
    tables.events.splice(index, 1);
    audit(tables, who, 'מחיקה', before, null);
    return;
  }
  const event = { ...before, ...changes, updatedBy: approver.username, updatedAt: now, version: before.version + 1 };
  shapeForLayer(event, tables);
  validate(event, tables);
  tables.events[index] = event;
  audit(tables, who, 'עדכון', before, event);
}

function decide(request, status, approver, now, reason = '') {
  Object.assign(request, { status, decidedBy: approver.username, decidedAt: now, reason });
}

/** What an editor asks to change in a locked event: the changed fields, checked as an edit would be. */
function eventRequest(req, tables) {
  const event = tables.events.find((candidate) => candidate.id === text(req.body?.targetId));
  if (!event) throw new HttpError(404, 'המופע לא נמצא');
  if (!event.locked) throw new HttpError(400, 'המופע אינו נעול; אפשר לשנות אותו ישירות.');
  assertCanEditEvent(req.user, tables, event);
  const action = req.body?.action === DELETE ? DELETE : UPDATE;
  const changes = {};
  const before = {};
  if (action === UPDATE) {
    const proposed = { ...event };
    for (const key of EDITABLE) if (req.body?.changes?.[key] !== undefined) proposed[key] = text(req.body.changes[key]);
    proposed.endDate ||= proposed.startDate;
    if (typeof req.body?.changes?.showInGraph === 'boolean') proposed.showInGraph = req.body.changes.showInGraph;
    else if (defaultShowInGraph(proposed) !== defaultShowInGraph(event)) proposed.showInGraph = defaultShowInGraph(proposed);
    if (typeof req.body?.changes?.internal === 'boolean') proposed.internal = req.body.changes.internal;
    proposed.blockedUnits = proposed.layerId
      ? ''
      : resolveBlockedUnits(req.user, tables.units, req.body?.changes?.blockedUnits, event.blockedUnits);
    shapeForLayer(proposed, tables);
    validate(proposed, tables);
    // Nor may the request move the event out of the editor's reach.
    assertCanEditEvent(req.user, tables, proposed);
    for (const key of EVENT_FIELDS) {
      if (differs(key, proposed[key], event[key])) {
        changes[key] = proposed[key];
        before[key] = event[key];
      }
    }
    if (!Object.keys(changes).length) throw new HttpError(400, 'לא שונה דבר במופע.');
  }
  return {
    targetId: event.id, action, changes, before, baseVersion: event.version,
    title: event.title, unitId: event.unitId, layerId: event.layerId ?? '', startDate: event.startDate, endDate: event.endDate,
  };
}

/**
 * An editor's new event, or an event of theirs moved, in dates blocked for them: checked as the
 * change itself would be, except for the block. Decided by the editors of the unit that blocks.
 */
function blockedRequest(req, tables) {
  const action = req.body?.action === UPDATE ? UPDATE : ADD;
  const current = action === UPDATE ? tables.events.find((candidate) => candidate.id === text(req.body?.targetId)) : null;
  if (action === UPDATE && !current) throw new HttpError(404, 'המופע לא נמצא');
  if (current?.locked) throw new HttpError(400, 'המופע נעול; יש לבקש את השינוי ממנהל מערכת.');
  if (current) assertCanEditEvent(req.user, tables, current);

  const proposed = current
    ? { ...current }
    : { startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(tables)[0].name, locked: false, id: newId('E') };
  for (const key of EDITABLE) if (req.body?.changes?.[key] !== undefined) proposed[key] = text(req.body.changes[key]);
  proposed.endDate ||= proposed.startDate;
  if (typeof req.body?.changes?.showInGraph === 'boolean') proposed.showInGraph = req.body.changes.showInGraph;
  else if (!current || defaultShowInGraph(proposed) !== defaultShowInGraph(current)) proposed.showInGraph = defaultShowInGraph(proposed);
  if (typeof req.body?.changes?.internal === 'boolean') proposed.internal = req.body.changes.internal;
  else if (!current) proposed.internal = false;
  proposed.blockedUnits = proposed.layerId
    ? ''
    : resolveBlockedUnits(req.user, tables.units, req.body?.changes?.blockedUnits, current?.blockedUnits ?? '');
  shapeForLayer(proposed, tables);
  validate(proposed, tables);
  assertCanEditEvent(req.user, tables, proposed);

  const blockers = blockersOf(req.user, tables, proposed);
  if (!blockers.length) throw new HttpError(400, 'התאריכים אינם חסומים; אפשר לשמור ישירות.');
  // The editors of the one unit that blocks decide; with blocks from several units, an administrator.
  const blockingUnits = [...new Set(blockers.map((blocker) => blocker.unitId))];
  const unitName = (id) => tables.units.find((unit) => unit.id === id)?.name ?? '';

  const changes = {};
  const before = {};
  for (const key of EVENT_FIELDS) {
    if (!current || differs(key, proposed[key], current[key])) {
      changes[key] = proposed[key];
      if (current) before[key] = current[key];
    }
  }
  return {
    targetId: proposed.id, action, changes, before, baseVersion: current?.version ?? 0,
    title: proposed.title, unitId: proposed.unitId, layerId: '', startDate: proposed.startDate, endDate: proposed.endDate,
    // ...and when nobody edits that unit (an administrator's block, say), an administrator too.
    toUnit: blockingUnits.length === 1 && tables.users.some((user) => user.active && user.role !== ADMIN && user.unitId === blockingUnits[0])
      ? blockingUnits[0]
      : '',
    blockers: blockers.map((blocker) => blocker.id).join(','),
    blockedBy: blockers.map((blocker) => `${blocker.title} (${unitName(blocker.unitId)})`).join(', '),
  };
}

/** What an editor may ask to change in their own unit. */
const OWN_UNIT_FIELDS = ['color', 'icon'];

/**
 * What an editor asks to change in the units beneath their own (or in the colour and icon of their
 * own unit), checked as the change itself would be.
 */
function unitRequest(req, tables) {
  const action = [ADD, DELETE].includes(req.body?.action) ? req.body.action : UPDATE;
  const changes = {};
  const before = {};
  let unit;
  if (action === ADD) {
    unit = { id: newId('U'), ...unitFields({ name: '', color: '', icon: '', ...req.body?.changes }, tables) };
    assertMayPlaceUnder(req.user, tables, unit.parentId);
    validateUnit(unit, tables);
    for (const key of UNIT_FIELDS) changes[key] = unit[key];
  } else {
    const current = tables.units.find((candidate) => candidate.id === text(req.body?.targetId));
    if (!current) throw new HttpError(404, 'המסגרת לא נמצאה');
    // An editor's own unit: only its colour and icon can be asked for.
    const own = req.user.role !== ADMIN && current.id === req.user.unitId && action === UPDATE;
    if (!own) assertMayChangeUnit(req.user, tables, current);
    unit = current;
    if (action === DELETE) {
      assertUnitDeletable(tables, current);
    } else {
      const proposed = { ...current, ...unitFields(req.body?.changes ?? {}, tables, current) };
      if (!own) assertMayPlaceUnder(req.user, tables, proposed.parentId);
      validateUnit(proposed, tables);
      for (const key of UNIT_FIELDS) {
        if (proposed[key] !== current[key]) {
          changes[key] = proposed[key];
          before[key] = current[key];
        }
      }
      if (!Object.keys(changes).length) throw new HttpError(400, 'לא שונה דבר במסגרת.');
      if (own && Object.keys(changes).some((key) => !OWN_UNIT_FIELDS.includes(key))) {
        throw new HttpError(403, 'במסגרת שלך אפשר לבקש לשנות רק את הצבע והסמל');
      }
    }
  }
  return {
    targetId: unit.id, action, changes, before, baseVersion: 0,
    title: changes.name ?? unit.name, unitId: action === ADD ? unit.parentId : unit.id, layerId: '', startDate: '', endDate: '',
  };
}

export function requestsRouter(store) {
  const router = Router();

  // An administrator sees every request; anyone else the ones they sent, and the ones for them to decide.
  router.get('/', requireLogin, (req, res) => {
    const tables = store.snapshot();
    const since = Date.now() - KEEP_MS;
    const seen = (request) => req.user.role === ADMIN || request.user === req.user.username || mayDecide(req.user, request);
    res.json(
      tables.requests
        .filter((request) => seen(request) && (request.status === PENDING || Date.parse(request.decidedAt) > since))
        .map((request) => shown(request, tables, req.user))
        .reverse(),
    );
  });

  router.post('/', requireLogin, async (req, res) => {
    const created = await store.mutate((tables) => {
      if (req.user.role === ADMIN) throw new HttpError(400, 'מנהל מערכת מבצע את השינוי ישירות, בלי בקשה.');
      const subject = [UNIT, BLOCKED].includes(req.body?.subject) ? req.body.subject : EVENT;
      const build = { [UNIT]: unitRequest, [BLOCKED]: blockedRequest, [EVENT]: eventRequest }[subject];
      const details = { toUnit: '', blockers: '', blockedBy: '', ...build(req, tables) };
      const request = {
        id: newId('R'),
        subject,
        ...details,
        changes: JSON.stringify(details.changes),
        before: JSON.stringify(details.before),
        note: text(req.body?.note),
        user: req.user.username,
        userName: req.user.fullName,
        time: new Date().toISOString(),
        status: PENDING,
        decidedBy: '', decidedAt: '', reason: '',
      };
      prune(tables);
      // A new request of the same person about the same thing replaces their pending one.
      if (request.action !== ADD) {
        tables.requests = tables.requests.filter(
          (other) => !(other.status === PENDING && other.subject === subject && other.targetId === request.targetId && other.user === request.user),
        );
      }
      tables.requests.push(request);
      return shown(request, tables, req.user);
    });
    res.status(201).json(created);
  });

  const pending = (tables, id, user) => {
    const request = tables.requests.find((candidate) => candidate.id === id);
    if (!request) throw new HttpError(404, 'הבקשה לא נמצאה');
    if (!mayDecide(user, request)) throw new HttpError(403, 'אין לך הרשאה להחליט על הבקשה הזו');
    if (request.status !== PENDING) throw new HttpError(409, 'כבר הוחלט על הבקשה הזו');
    return request;
  };

  router.post('/:id/approve', requireLogin, async (req, res) => {
    const decided = await store.mutate((tables) => {
      const request = pending(tables, req.params.id, req.user);
      const now = new Date().toISOString();
      apply(tables, request, req.user, now);
      decide(request, APPROVED, req.user, now);
      prune(tables);
      return shown(request, tables, req.user);
    });
    res.json(decided);
  });

  router.post('/:id/reject', requireLogin, async (req, res) => {
    const decided = await store.mutate((tables) => {
      const request = pending(tables, req.params.id, req.user);
      decide(request, REJECTED, req.user, new Date().toISOString(), text(req.body?.reason));
      prune(tables);
      return shown(request, tables, req.user);
    });
    res.json(decided);
  });

  /**
   * Approves every pending request that needs no closer look, oldest first. Several requests on
   * the same event are approved one after another, unless a later one asks to change a field an
   * earlier one in the same go has changed: that one is left, with its warning. A request that
   * fails when made (a unit still in use, say) is left too. With `ids`, only those requests (the
   * ones in view); only requests the user may decide are approved.
   */
  router.post('/approve-all', requireLogin, async (req, res) => {
    const only = Array.isArray(req.body?.ids) ? new Set(req.body.ids.map(String)) : null;
    const report = await store.mutate((tables) => {
      const now = new Date().toISOString();
      // For each event changed in this go: its version before, and the fields changed.
      const touched = new Map();
      let approved = 0;
      let left = 0;
      const queue = tables.requests
        .filter((request) => request.status === PENDING && mayDecide(req.user, request) && (!only || only.has(request.id)))
        .sort((a, b) => a.time.localeCompare(b.time));
      for (const request of queue) {
        let clean;
        if (request.subject === UNIT || request.subject === BLOCKED) {
          clean = !warningOf(request, tables);
        } else {
          const event = tables.events.find((candidate) => candidate.id === request.targetId);
          const fields = Object.keys(parse(request.changes));
          const earlier = touched.get(request.targetId);
          clean =
            event &&
            (event.version === request.baseVersion ||
              (earlier && earlier.version === request.baseVersion && request.action !== DELETE && !fields.some((key) => earlier.fields.has(key))));
          if (clean) {
            if (!earlier) touched.set(request.targetId, { version: event.version, fields: new Set() });
            for (const key of fields) touched.get(request.targetId).fields.add(key);
          }
        }
        if (!clean) {
          left += 1;
          continue;
        }
        try {
          apply(tables, request, req.user, now);
        } catch (error) {
          if (!(error instanceof HttpError)) throw error;
          left += 1;
          continue;
        }
        decide(request, APPROVED, req.user, now);
        approved += 1;
      }
      prune(tables);
      return { approved, left };
    });
    res.json(report);
  });

  return router;
}
