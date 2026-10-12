import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { assertCanEditUnit, requireLogin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { defaultShowInGraph, STATUSES } from '../store/schema.js';
import { withDescendants } from '../units.js';

const DATE = /^\d{4}-\d{2}-\d{2}$/;
const TIME = /^([01]\d|2[0-3]):[0-5]\d$/;
export const EDITABLE = [
  'title', 'startDate', 'endDate', 'startTime', 'endTime',
  'unitId', 'categoryId', 'location', 'description', 'status',
];

const list = (value) => (value ? String(value).split(',').filter(Boolean) : []);

function isRealDate(value) {
  if (!DATE.test(value)) return false;
  const [y, m, d] = value.split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  return date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
}

export function validate(event, tables) {
  const fail = (message) => {
    throw new HttpError(400, message);
  };
  if (!event.title) fail('חובה למלא כותרת');
  if (!isRealDate(event.startDate)) fail('תאריך התחלה אינו תקין');
  if (!isRealDate(event.endDate)) fail('תאריך סיום אינו תקין');
  if (event.endDate < event.startDate) fail('תאריך הסיום מוקדם מתאריך ההתחלה');
  for (const key of ['startTime', 'endTime']) {
    if (event[key] && !TIME.test(event[key])) fail('שעה אינה תקינה (נדרש HH:MM)');
  }
  if (event.endTime && !event.startTime) fail('שעת סיום דורשת שעת התחלה');
  if (
    event.startDate === event.endDate &&
    event.startTime && event.endTime && event.endTime < event.startTime
  ) {
    fail('שעת הסיום מוקדמת משעת ההתחלה');
  }
  if (!tables.units.some((unit) => unit.id === event.unitId)) fail('היחידה אינה קיימת');
  if (!tables.categories.some((c) => c.id === event.categoryId)) fail('הקטגוריה אינה קיימת');
  if (!STATUSES.includes(event.status)) fail('הסטטוס אינו תקין');
}

function pickEditable(body) {
  const fields = {};
  for (const key of EDITABLE) {
    if (body?.[key] !== undefined) fields[key] = String(body[key] ?? '').trim();
  }
  return fields;
}

const MAX_AUDIT_ENTRIES = 5000;

export function audit(tables, user, action, before, after) {
  tables.audit.push({
    time: new Date().toISOString(),
    user,
    action,
    eventId: (after ?? before).id,
    before: before ? JSON.stringify(before) : '',
    after: after ? JSON.stringify(after) : '',
  });
  // Every save rewrites the whole workbook, so the log is kept to its most recent entries.
  if (tables.audit.length > MAX_AUDIT_ENTRIES) {
    tables.audit.splice(0, tables.audit.length - MAX_AUDIT_ENTRIES);
  }
}

/** The events that pass the filters of a query string (see the API table in the guidelines). */
export function filterEvents(store, query) {
  const { from, to, q } = query;
  const units = list(query.units);
  const categories = list(query.categories);
  const statuses = list(query.statuses);
  // A unit filter also matches everything beneath the selected units.
  const unitSet = units.length ? withDescendants(store.table('units'), units) : null;
  const needle = q ? String(q).toLowerCase() : null;
  // The yearly graph asks only for the events marked to appear in it.
  const graphOnly = query.graph === '1';

  return store.table('events').filter((event) => {
    if (from && event.endDate < from) return false;
    if (to && event.startDate > to) return false;
    if (unitSet && !unitSet.has(event.unitId)) return false;
    if (categories.length && !categories.includes(event.categoryId)) return false;
    if (statuses.length && !statuses.includes(event.status)) return false;
    if (graphOnly && !event.showInGraph) return false;
    if (needle && !`${event.title}\n${event.description}`.toLowerCase().includes(needle)) return false;
    return true;
  });
}

export function eventsRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(filterEvents(store, req.query)));

  router.get('/:id', (req, res) => {
    const event = store.table('events').find((candidate) => candidate.id === req.params.id);
    if (!event) throw new HttpError(404, 'המופע לא נמצא');
    res.json(event);
  });

  router.post('/', requireLogin, async (req, res) => {
    const user = req.user.username;
    const created = await store.mutate((tables) => {
      const now = new Date().toISOString();
      const event = {
        startTime: '', endTime: '', location: '', description: '', status: STATUSES[0],
        ...pickEditable(req.body),
        id: `E-${randomUUID().slice(0, 8)}`,
        createdBy: user,
        createdAt: now,
        updatedBy: user,
        updatedAt: now,
        version: 1,
      };
      event.endDate ||= event.startDate;
      event.showInGraph =
        typeof req.body?.showInGraph === 'boolean' ? req.body.showInGraph : defaultShowInGraph(event);
      validate(event, tables);
      assertCanEditUnit(req.user, tables.units, event.unitId);
      tables.events.push(event);
      audit(tables, user, 'יצירה', null, event);
      return event;
    });
    res.status(201).json(created);
  });

  router.put('/:id', requireLogin, async (req, res) => {
    const user = req.user.username;
    const updated = await store.mutate((tables) => {
      const index = tables.events.findIndex((event) => event.id === req.params.id);
      if (index === -1) throw new HttpError(404, 'המופע לא נמצא');
      const before = tables.events[index];
      assertCanEditUnit(req.user, tables.units, before.unitId);
      if (Number(req.body?.version) !== before.version) {
        throw new HttpError(409, 'המופע עודכן בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.');
      }
      const event = {
        ...before,
        ...pickEditable(req.body),
        updatedBy: user,
        updatedAt: new Date().toISOString(),
        version: before.version + 1,
      };
      if (typeof req.body?.showInGraph === 'boolean') {
        event.showInGraph = req.body.showInGraph;
      } else if (defaultShowInGraph(event) !== defaultShowInGraph(before)) {
        // Dragged from one day to several (or back) without saying otherwise: follow the default.
        event.showInGraph = defaultShowInGraph(event);
      }
      validate(event, tables);
      // Moving an event into a unit outside the editor's scope is not allowed either.
      assertCanEditUnit(req.user, tables.units, event.unitId);
      tables.events[index] = event;
      audit(tables, user, 'עדכון', before, event);
      return event;
    });
    res.json(updated);
  });

  router.delete('/:id', requireLogin, async (req, res) => {
    const user = req.user.username;
    await store.mutate((tables) => {
      const index = tables.events.findIndex((event) => event.id === req.params.id);
      if (index === -1) throw new HttpError(404, 'המופע לא נמצא');
      assertCanEditUnit(req.user, tables.units, tables.events[index].unitId);
      const [before] = tables.events.splice(index, 1);
      audit(tables, user, 'מחיקה', before, null);
    });
    res.status(204).end();
  });

  return router;
}
