import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { assertCanEditEvent, requireAdmin, requireLogin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { defaultShowInGraph } from '../store/schema.js';
import { ADMIN } from '../users.js';
import { audit, EDITABLE, resolveBlockedUnits, shapeForLayer, validate } from './events.js';

// Requests to change or delete a locked event. Whoever may edit the event asks; an administrator
// approves (the change is made, the event stays locked), rejects (with a reason), or marks the
// request handled after making the change by hand.

export const PENDING = 'ממתינה';
export const APPROVED = 'אושרה';
export const REJECTED = 'נדחתה';
export const HANDLED = 'טופלה';
export const UPDATE = 'עדכון';
export const DELETE = 'מחיקה';
/** Decided requests are kept this long, then dropped. */
const KEEP_MS = 7 * 24 * 60 * 60 * 1000;
/** What a request may change: what an editor may change in the form. */
const REQUESTABLE = [...EDITABLE, 'showInGraph', 'blockedUnits'];

const text = (value) => String(value ?? '').trim();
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

/** Why a pending request needs a closer look before it is approved, if it does. */
function warningOf(request, events) {
  const event = events.find((candidate) => candidate.id === request.eventId);
  if (!event) return 'המופע נמחק מאז הבקשה';
  if (event.version !== request.baseVersion) return 'המופע השתנה מאז הבקשה';
  return '';
}

/** A request as sent to the browser, with its changes as objects. */
function shown(request, events) {
  return {
    ...request,
    changes: parse(request.changes),
    before: parse(request.before),
    warning: request.status === PENDING ? warningOf(request, events) : '',
  };
}

/**
 * Makes the change a request asks for, on the event as it is now: only the fields the request
 * changes. `approver` is the administrator; the change log names both.
 */
function apply(tables, request, approver, now) {
  const index = tables.events.findIndex((event) => event.id === request.eventId);
  if (index === -1) throw new HttpError(400, 'המופע נמחק מאז הבקשה. אפשר רק לדחות אותה.');
  const before = tables.events[index];
  const who = `${approver.username} (אישור בקשה של ${request.user})`;
  if (request.action === DELETE) {
    tables.events.splice(index, 1);
    audit(tables, who, 'מחיקה', before, null);
    return;
  }
  const event = {
    ...before, ...parse(request.changes), updatedBy: approver.username, updatedAt: now, version: before.version + 1,
  };
  shapeForLayer(event, tables);
  validate(event, tables);
  tables.events[index] = event;
  audit(tables, who, 'עדכון', before, event);
}

function decide(request, status, approver, now, reason = '') {
  Object.assign(request, { status, decidedBy: approver.username, decidedAt: now, reason });
}

export function requestsRouter(store) {
  const router = Router();

  // An administrator sees every request; anyone else their own.
  router.get('/', requireLogin, (req, res) => {
    const events = store.table('events');
    const since = Date.now() - KEEP_MS;
    const mine = (request) => req.user.role === ADMIN || request.user === req.user.username;
    res.json(
      store.table('requests')
        .filter((request) => mine(request) && (request.status === PENDING || Date.parse(request.decidedAt) > since))
        .map((request) => shown(request, events))
        .reverse(),
    );
  });

  router.post('/', requireLogin, async (req, res) => {
    const created = await store.mutate((tables) => {
      const event = tables.events.find((candidate) => candidate.id === text(req.body?.eventId));
      if (!event) throw new HttpError(404, 'המופע לא נמצא');
      if (req.user.role === ADMIN) throw new HttpError(400, 'מנהל מערכת משנה מופע נעול ישירות.');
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
        proposed.blockedUnits = proposed.layerId
          ? ''
          : resolveBlockedUnits(req.user, tables.units, req.body?.changes?.blockedUnits, event.blockedUnits);
        shapeForLayer(proposed, tables);
        validate(proposed, tables);
        // Nor may the request move the event out of the editor's reach.
        assertCanEditEvent(req.user, tables, proposed);
        for (const key of REQUESTABLE) {
          if (proposed[key] !== event[key]) {
            changes[key] = proposed[key];
            before[key] = event[key];
          }
        }
        if (!Object.keys(changes).length) throw new HttpError(400, 'לא שונה דבר במופע.');
      }

      const request = {
        id: `R-${randomUUID().slice(0, 8)}`,
        eventId: event.id,
        action,
        changes: JSON.stringify(changes),
        before: JSON.stringify(before),
        baseVersion: event.version,
        note: text(req.body?.note),
        user: req.user.username,
        userName: req.user.fullName,
        time: new Date().toISOString(),
        status: PENDING,
        decidedBy: '', decidedAt: '', reason: '',
        title: event.title, unitId: event.unitId, layerId: event.layerId ?? '', startDate: event.startDate, endDate: event.endDate,
      };
      prune(tables);
      // A new request of the same person on the same event replaces their pending one.
      tables.requests = tables.requests.filter(
        (other) => !(other.status === PENDING && other.eventId === event.id && other.user === request.user),
      );
      tables.requests.push(request);
      return shown(request, tables.events);
    });
    res.status(201).json(created);
  });

  const pending = (tables, id) => {
    const request = tables.requests.find((candidate) => candidate.id === id);
    if (!request) throw new HttpError(404, 'הבקשה לא נמצאה');
    if (request.status !== PENDING) throw new HttpError(409, 'כבר הוחלט על הבקשה הזו');
    return request;
  };

  router.post('/:id/approve', requireAdmin, async (req, res) => {
    const decided = await store.mutate((tables) => {
      const request = pending(tables, req.params.id);
      const now = new Date().toISOString();
      apply(tables, request, req.user, now);
      decide(request, APPROVED, req.user, now);
      prune(tables);
      return shown(request, tables.events);
    });
    res.json(decided);
  });

  router.post('/:id/reject', requireAdmin, async (req, res) => {
    const decided = await store.mutate((tables) => {
      const request = pending(tables, req.params.id);
      decide(request, REJECTED, req.user, new Date().toISOString(), text(req.body?.reason));
      prune(tables);
      return shown(request, tables.events);
    });
    res.json(decided);
  });

  // The administrator made the change by hand.
  router.post('/:id/handled', requireAdmin, async (req, res) => {
    const decided = await store.mutate((tables) => {
      const request = pending(tables, req.params.id);
      decide(request, HANDLED, req.user, new Date().toISOString());
      prune(tables);
      return shown(request, tables.events);
    });
    res.json(decided);
  });

  /**
   * Approves every pending request that needs no closer look, oldest first. Several requests on
   * the same event are approved one after another, unless a later one asks to change a field an
   * earlier one in the same go has changed: that one is left, with its warning.
   */
  router.post('/approve-all', requireAdmin, async (req, res) => {
    const report = await store.mutate((tables) => {
      const now = new Date().toISOString();
      // For each event changed in this go: its version before, and the fields changed.
      const touched = new Map();
      let approved = 0;
      let left = 0;
      const queue = tables.requests.filter((request) => request.status === PENDING).sort((a, b) => a.time.localeCompare(b.time));
      for (const request of queue) {
        const event = tables.events.find((candidate) => candidate.id === request.eventId);
        const fields = Object.keys(parse(request.changes));
        const earlier = touched.get(request.eventId);
        const clean =
          event &&
          (event.version === request.baseVersion ||
            (earlier && earlier.version === request.baseVersion && request.action !== DELETE && !fields.some((key) => earlier.fields.has(key))));
        if (!clean) {
          left += 1;
          continue;
        }
        if (!earlier) touched.set(request.eventId, { version: event.version, fields: new Set() });
        for (const key of fields) touched.get(request.eventId).fields.add(key);
        apply(tables, request, req.user, now);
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
