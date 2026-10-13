import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { assertCanEditUnit, requireLogin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { defaultShowInGraph, statusesOf } from '../store/schema.js';
import { ancestorsOf, withDescendants } from '../units.js';
import { EDITOR } from '../users.js';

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
  if (!tables.units.some((unit) => unit.id === event.unitId)) fail('המסגרת אינה קיימת');
  if (!tables.categories.some((c) => c.id === event.categoryId)) fail('הקטגוריה אינה קיימת');
  if (!statusesOf(tables).some((status) => status.name === event.status)) fail('הסטטוס אינו תקין');
}

function pickEditable(body) {
  const fields = {};
  for (const key of EDITABLE) {
    if (body?.[key] !== undefined) fields[key] = String(body[key] ?? '').trim();
  }
  return fields;
}

const ids = (blockedUnits) => String(blockedUnits ?? '').split(',').filter(Boolean);

/**
 * An event can block chosen units: while it lasts, the editors of those units - and of every unit
 * beneath them - cannot add an event in its dates, or move one into them. The blocked units are
 * kept on the event as a comma-separated list of unit ids. An administrator is never blocked.
 */
export function assertNotBlocked(user, tables, event) {
  if (user.role !== EDITOR) return;
  const blocker = tables.events.find(
    (other) =>
      other.blockedUnits &&
      other.id !== event.id &&
      other.startDate <= event.endDate &&
      other.endDate >= event.startDate &&
      withDescendants(tables.units, ids(other.blockedUnits)).has(user.unitId),
  );
  if (blocker) {
    const unit = tables.units.find((candidate) => candidate.id === blocker.unitId)?.name ?? '';
    throw new HttpError(403, `התאריכים חסומים להוספת מופעים בגלל "${blocker.title}" (${unit}).`);
  }
}

/**
 * The units an event is to block, checked and tidied. An administrator may block any unit; an
 * editor only units beneath their own - and may not add or remove a unit outside that scope, so
 * a block set from above stays as it is when an editor edits the event.
 */
export function resolveBlockedUnits(user, units, requested, current = '') {
  if (requested === undefined) return current;
  const wanted = [...new Set(Array.isArray(requested) ? requested.map(String) : ids(requested))];
  for (const id of wanted) {
    if (!units.some((unit) => unit.id === id)) throw new HttpError(400, 'אחת המסגרות שנבחרו לחסימה אינה קיימת');
  }
  if (user.role === EDITOR) {
    const scope = withDescendants(units, [user.unitId]);
    scope.delete(user.unitId);
    const before = ids(current);
    const changed = [...wanted.filter((id) => !before.includes(id)), ...before.filter((id) => !wanted.includes(id))];
    if (changed.some((id) => !scope.has(id))) {
      throw new HttpError(403, 'אפשר לחסום רק מסגרות שמתחת למסגרת שלך');
    }
  }
  // A unit beneath another chosen unit is blocked anyway; keep the list to what was really chosen.
  return wanted.filter((id) => !ancestorsOf(units, id).some((above) => wanted.includes(above))).join(',');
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
  // With exact=1 only the chosen units themselves, without the units beneath them.
  const unitSet = !units.length
    ? null
    : query.exact === '1'
      ? new Set(units)
      : withDescendants(store.table('units'), units);
  const needle = q ? String(q).toLowerCase() : null;
  // The yearly graph asks only for the events marked to appear in it.
  const graphOnly = query.graph === '1';
  // Only the events that block units - asked for regardless of the other filters.
  const blockingOnly = query.blocking === '1';

  return store.table('events').filter((event) => {
    if (from && event.endDate < from) return false;
    if (to && event.startDate > to) return false;
    if (unitSet && !unitSet.has(event.unitId)) return false;
    if (categories.length && !categories.includes(event.categoryId)) return false;
    if (statuses.length && !statuses.includes(event.status)) return false;
    if (graphOnly && !event.showInGraph) return false;
    if (blockingOnly && !event.blockedUnits) return false;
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
        startTime: '', endTime: '', location: '', description: '', status: statusesOf(tables)[0].name,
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
      event.blockedUnits = resolveBlockedUnits(req.user, tables.units, req.body?.blockedUnits);
      validate(event, tables);
      assertCanEditUnit(req.user, tables.units, event.unitId);
      assertNotBlocked(req.user, tables, event);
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
      event.blockedUnits = resolveBlockedUnits(req.user, tables.units, req.body?.blockedUnits, before.blockedUnits);
      validate(event, tables);
      // Moving an event into a unit outside the editor's scope is not allowed either.
      assertCanEditUnit(req.user, tables.units, event.unitId);
      // An event already inside blocked dates may still be edited, as long as it is not moved.
      if (event.startDate !== before.startDate || event.endDate !== before.endDate) {
        assertNotBlocked(req.user, tables, event);
      }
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
