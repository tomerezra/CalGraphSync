import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { assertCanEditEvent, requireAdmin, requireLogin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { defaultShowInGraph, HOLIDAYS, statusesOf } from '../store/schema.js';
import { ancestorsOf, withDescendants } from '../units.js';
import { ADMIN, EDITOR } from '../users.js';

const DATE = /^\d{4}-\d{2}-\d{2}$/;
const TIME = /^([01]\d|2[0-3]):[0-5]\d$/;
export const EDITABLE = [
  'title', 'startDate', 'endDate', 'startTime', 'endTime',
  'unitId', 'layerId', 'categoryId', 'location', 'description', 'status',
];

const layerOf = (tables, event) => (event.layerId ? (tables.layers ?? []).find((layer) => layer.id === event.layerId) : null);

/**
 * Brings an event of a layer into shape: it has no unit and blocks nothing, and a day of a holidays
 * layer is only a name and dates - no category, status or place in the graph's rows.
 */
export function shapeForLayer(event, tables) {
  const layer = layerOf(tables, event);
  if (!layer) return event;
  event.unitId = '';
  event.blockedUnits = '';
  event.internal = false;
  if (layer.kind === HOLIDAYS) {
    Object.assign(event, { categoryId: '', status: '', showInGraph: false, startTime: '', endTime: '' });
  }
  return event;
}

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
  if (event.layerId) {
    const layer = layerOf(tables, event);
    if (!layer) fail('השכבה אינה קיימת');
    if (layer.kind === HOLIDAYS) return;
  } else if (!tables.units.some((unit) => unit.id === event.unitId)) {
    fail('המסגרת אינה קיימת');
  }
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
/** The events that block this user from having `event` in its dates (none for an administrator). */
export function blockersOf(user, tables, event) {
  // Layers stand apart from the organisation's units: their events are never blocked.
  if (user.role !== EDITOR || event.layerId) return [];
  return tables.events.filter(
    (other) =>
      other.blockedUnits &&
      other.id !== event.id &&
      other.startDate <= event.endDate &&
      other.endDate >= event.startDate &&
      withDescendants(tables.units, ids(other.blockedUnits)).has(user.unitId),
  );
}

export function assertNotBlocked(user, tables, event) {
  const [blocker] = blockersOf(user, tables, event);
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

export const LOCKED_MESSAGE = 'המופע נעול על ידי מנהל מערכת. לשינוי נדרש אישור מנהל מערכת.';

/** Only an administrator changes or deletes a locked event; anyone else sends a request instead. */
export function assertNotLocked(user, event) {
  if (event.locked && user.role !== ADMIN) throw new HttpError(403, LOCKED_MESSAGE);
}

const MAX_AUDIT_ENTRIES = 5000;

export function audit(tables, user, action, before, after) {
  tables.audit.push({
    time: new Date().toISOString(),
    user,
    // The full name at the time, so it stays even after the user is deleted.
    userName: tables.users.find((candidate) => candidate.username === user)?.fullName ?? '',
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

/**
 * Whether an internal event is in view: for the users of its unit and the units beneath it, or
 * for anyone who chose to see internal events. Not a secret - only hidden unless asked for.
 */
export function internalShown(event, user, units, showAll) {
  if (!event.internal || showAll) return true;
  return !!user?.unitId && withDescendants(units, [event.unitId]).has(user.unitId);
}

/** The events that pass the filters of a query string (see the API table in the guidelines). */
export function filterEvents(store, query, user = null) {
  const { from, to, q } = query;
  const units = list(query.units);
  const categories = list(query.categories);
  const statuses = list(query.statuses);
  const layers = list(query.layers);
  // What was unticked in the filters: hidden, whatever else is chosen.
  const hideCategories = list(query.hideCategories);
  const hideStatuses = list(query.hideStatuses);
  const hideLayers = list(query.hideLayers);
  const holidayLayers = new Set(store.table('layers').filter((layer) => layer.kind === HOLIDAYS).map((layer) => layer.id));
  // A unit filter also matches everything beneath the selected units.
  // With exact=1 only the chosen units themselves, without the units beneath them.
  const unitSet = !units.length
    ? null
    : query.exact === '1'
      ? new Set(units)
      : withDescendants(store.table('units'), units);
  // A hidden unit hides what is beneath it too, unless the filter is exact.
  const hideUnits = list(query.hideUnits);
  const hiddenUnits = query.exact === '1' ? new Set(hideUnits) : withDescendants(store.table('units'), hideUnits);
  const needle = q ? String(q).toLowerCase() : null;
  // The yearly graph asks only for the events marked to appear in it.
  const graphOnly = query.graph === '1';
  // Only the events that block units - asked for regardless of the other filters.
  const blockingOnly = query.blocking === '1';

  return store.table('events').filter((event) => {
    if (from && event.endDate < from) return false;
    if (to && event.startDate > to) return false;
    // The units filter is about the organisation's events, the layers filter about the layers'.
    if (event.layerId) {
      if (layers.length && !layers.includes(event.layerId)) return false;
      if (hideLayers.includes(event.layerId)) return false;
    } else if ((unitSet && !unitSet.has(event.unitId)) || hiddenUnits.has(event.unitId)) {
      return false;
    }
    // A holiday has no category or status, and is always in the graph (as a shaded day).
    const holiday = holidayLayers.has(event.layerId);
    if (!holiday && categories.length && !categories.includes(event.categoryId)) return false;
    if (!holiday && statuses.length && !statuses.includes(event.status)) return false;
    if (!holiday && (hideCategories.includes(event.categoryId) || hideStatuses.includes(event.status))) return false;
    if (graphOnly && !holiday && !event.showInGraph) return false;
    if (blockingOnly && !event.blockedUnits) return false;
    // A block holds whoever sees it; otherwise an internal event is shown to its own units.
    if (!blockingOnly && !internalShown(event, user, store.table('units'), query.internal === '1')) return false;
    if (needle && !`${event.title}\n${event.description}`.toLowerCase().includes(needle)) return false;
    return true;
  });
}

export function eventsRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(filterEvents(store, req.query, req.user)));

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
        startTime: '', endTime: '', location: '', description: '', layerId: '', status: statusesOf(tables)[0].name,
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
      // Only an administrator locks.
      event.locked = req.user.role === ADMIN && req.body?.locked === true;
      event.internal = req.body?.internal === true;
      // An event of a layer blocks nothing (see shapeForLayer).
      event.blockedUnits = event.layerId ? '' : resolveBlockedUnits(req.user, tables.units, req.body?.blockedUnits);
      shapeForLayer(event, tables);
      validate(event, tables);
      assertCanEditEvent(req.user, tables, event);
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
      assertCanEditEvent(req.user, tables, before);
      assertNotLocked(req.user, before);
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
      if (req.user.role === ADMIN && typeof req.body?.locked === 'boolean') event.locked = req.body.locked;
      if (typeof req.body?.internal === 'boolean') event.internal = req.body.internal;
      if (typeof req.body?.showInGraph === 'boolean') {
        event.showInGraph = req.body.showInGraph;
      } else if (defaultShowInGraph(event) !== defaultShowInGraph(before)) {
        // Dragged from one day to several (or back) without saying otherwise: follow the default.
        event.showInGraph = defaultShowInGraph(event);
      }
      event.blockedUnits = event.layerId
        ? ''
        : resolveBlockedUnits(req.user, tables.units, req.body?.blockedUnits, before.blockedUnits);
      shapeForLayer(event, tables);
      validate(event, tables);
      // Moving an event into a unit (or layer) outside the editor's scope is not allowed either.
      assertCanEditEvent(req.user, tables, event);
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

  /**
   * An administrator deletes many events at once: those chosen on the page, by their ids. Events
   * already gone are skipped. Locked events are deleted too. Each one is written to the change log.
   */
  router.post('/delete-many', requireAdmin, async (req, res) => {
    const wanted = new Set(Array.isArray(req.body?.ids) ? req.body.ids.map(String) : []);
    const deleted = await store.mutate((tables) => {
      const gone = tables.events.filter((event) => wanted.has(event.id));
      for (const event of gone) audit(tables, req.user.username, 'מחיקה', event, null);
      tables.events = tables.events.filter((event) => !wanted.has(event.id));
      return gone.length;
    });
    res.json({ deleted });
  });

  router.delete('/:id', requireLogin, async (req, res) => {
    const user = req.user.username;
    await store.mutate((tables) => {
      const index = tables.events.findIndex((event) => event.id === req.params.id);
      if (index === -1) throw new HttpError(404, 'המופע לא נמצא');
      assertCanEditEvent(req.user, tables, tables.events[index]);
      assertNotLocked(req.user, tables.events[index]);
      const [before] = tables.events.splice(index, 1);
      audit(tables, user, 'מחיקה', before, null);
    });
    res.status(204).end();
  });

  return router;
}
