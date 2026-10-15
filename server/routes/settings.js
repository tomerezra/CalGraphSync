import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { canEditLayer, requireAdmin, requireLogin } from '../auth/middleware.js';
import { DEFAULT_STATUSES, HOLIDAYS, LAYER_KINDS, statusesOf } from '../store/schema.js';
import { audit, validate as validateEvent } from './events.js';
import { ADMIN } from '../users.js';
import { HttpError } from '../httpError.js';
import { withDescendants } from '../units.js';

const COLOR = /^#[0-9a-f]{6}$/i;
const ICON = /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/;
const MAX_ICON_LENGTH = 30000;
const text = (value) => String(value ?? '').trim();
const newId = (prefix) => `${prefix}-${randomUUID().slice(0, 8)}`;

function fail(message) {
  throw new HttpError(400, message);
}

function find(rows, id, missing) {
  const row = rows.find((candidate) => candidate.id === id);
  if (!row) throw new HttpError(404, missing);
  return row;
}

/** Deletes the events that match, each one written to the change log. */
function deleteEventsWhere(tables, user, matches) {
  for (const event of tables.events.filter(matches)) audit(tables, user, 'מחיקה', event, null);
  tables.events = tables.events.filter((event) => !matches(event));
}

function assertNameAndColor(row, siblings) {
  if (!row.name) fail('חובה למלא שם');
  if (!COLOR.test(row.color)) fail('הצבע אינו תקין');
  const duplicate = siblings.some(
    (other) => other.id !== row.id && other.name.toLowerCase() === row.name.toLowerCase(),
  );
  if (duplicate) fail('השם כבר קיים');
}

export function validateUnit(unit, tables) {
  const siblings = tables.units.filter((other) => other.parentId === unit.parentId);
  assertNameAndColor(unit, siblings);
  if (unit.parentId) {
    if (!tables.units.some((other) => other.id === unit.parentId)) fail('מסגרת האב אינה קיימת');
    // A unit cannot sit beneath itself or beneath one of its own sub-units.
    if (withDescendants(tables.units, [unit.id]).has(unit.parentId)) {
      fail('אי אפשר להעביר מסגרת אל מתחת לעצמה או לאחת מתתי-המסגרות שלה');
    }
  }
  if (!Number.isFinite(unit.order)) fail('סדר התצוגה חייב להיות מספר');
  // The picture is kept inside the workbook, where a cell holds about 32,000 characters.
  if (unit.icon && !ICON.test(unit.icon)) fail('הסמל אינו תמונה תקינה');
  if (unit.icon.length > MAX_ICON_LENGTH) fail('הסמל גדול מדי');
}

/** A unit's fields from a request body, on top of `current` when changing an existing unit. */
export function unitFields(body, tables, current) {
  const parentId = body.parentId !== undefined ? text(body.parentId) : (current?.parentId ?? '');
  const lastOrder = Math.max(
    0,
    ...tables.units.filter((unit) => unit.parentId === parentId).map((unit) => unit.order ?? 0),
  );
  return {
    name: body.name !== undefined ? text(body.name) : current.name,
    parentId,
    color: body.color !== undefined ? text(body.color) : current.color,
    icon: body.icon !== undefined ? text(body.icon) : (current?.icon ?? ''),
    order:
      body.order !== undefined && body.order !== '' && body.order !== null
        ? Number(body.order)
        : (current?.order ?? lastOrder + 1),
  };
}

// An administrator manages every unit. An editor may ask (see requests.js) to add a unit under
// their own unit or under one beneath it, and to change or delete those - but not their own
// unit, and nothing in another branch.
export function assertMayPlaceUnder(user, tables, parentId) {
  if (user.role === ADMIN) return;
  if (!withDescendants(tables.units, [user.unitId]).has(parentId)) {
    throw new HttpError(403, 'אפשר להוסיף מסגרות רק מתחת למסגרת שלך');
  }
}
export function assertMayChangeUnit(user, tables, unit) {
  if (user.role === ADMIN) return;
  if (unit.id === user.unitId || !withDescendants(tables.units, [user.unitId]).has(unit.id)) {
    throw new HttpError(403, 'אפשר לשנות רק מסגרות שמתחת למסגרת שלך');
  }
}

/** A unit can be deleted only when nothing belongs to it - or, if so asked, nothing but its events. */
export function assertUnitDeletable(tables, unit, withEvents = false) {
  const count = (rows, key) => rows.filter((row) => row[key] === unit.id).length;
  const inUse = [
    [count(tables.units, 'parentId'), 'תתי-מסגרות'],
    [withEvents ? 0 : count(tables.events, 'unitId'), 'מופעים'],
    [count(tables.users, 'unitId'), 'משתמשים'],
  ].filter(([n]) => n > 0);
  if (inUse.length) {
    const details = inUse.map(([n, what]) => `${n} ${what}`).join(', ');
    fail(`אי אפשר למחוק מסגרת שמשויכים אליה ${details}. יש להעביר או למחוק אותם קודם.`);
  }
  if (tables.units.length === 1) fail('חייבת להישאר לפחות מסגרת אחת');
}

/**
 * Units: everyone reads the tree; an administrator changes it. An editor's changes to the units
 * beneath their own go through a request, which an administrator approves (see requests.js).
 */
export function unitsRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(store.table('units')));

  router.post('/', requireAdminForUnits, async (req, res) => {
    const created = await store.mutate((tables) => {
      const unit = { id: newId('U'), ...unitFields({ name: '', color: '', icon: '', ...req.body }, tables) };
      validateUnit(unit, tables);
      tables.units.push(unit);
      return unit;
    });
    res.status(201).json(created);
  });

  router.put('/:id', requireAdminForUnits, async (req, res) => {
    const updated = await store.mutate((tables) => {
      const unit = find(tables.units, req.params.id, 'המסגרת לא נמצאה');
      Object.assign(unit, unitFields(req.body ?? {}, tables, unit));
      validateUnit(unit, tables);
      return unit;
    });
    res.json(updated);
  });

  router.delete('/:id', requireAdminForUnits, async (req, res) => {
    await store.mutate((tables) => {
      const unit = find(tables.units, req.params.id, 'המסגרת לא נמצאה');
      // An administrator may delete a unit together with its events (each one in the change log).
      const withEvents = req.query.withEvents === '1';
      assertUnitDeletable(tables, unit, withEvents);
      if (withEvents) deleteEventsWhere(tables, req.user.username, (event) => event.unitId === unit.id);
      tables.units.splice(tables.units.indexOf(unit), 1);
    });
    res.status(204).end();
  });

  return router;
}

export const UNITS_NEED_APPROVAL = 'שינוי מסגרות על ידי עורך דורש אישור מנהל מערכת. יש לשלוח בקשה.';

function requireAdminForUnits(req, res, next) {
  if (!req.user) return next(new HttpError(401, 'נדרשת התחברות'));
  next(req.user.role === ADMIN ? undefined : new HttpError(403, UNITS_NEED_APPROVAL));
}

/** Categories: everyone reads them, only an administrator changes them. */
export function categoriesRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(store.table('categories')));

  router.post('/', requireAdmin, async (req, res) => {
    const created = await store.mutate((tables) => {
      const category = {
        id: newId('C'), name: text(req.body?.name), color: text(req.body?.color),
        edgesOnly: req.body?.edgesOnly === true,
        colorsDay: req.body?.colorsDay === true,
      };
      assertNameAndColor(category, tables.categories);
      tables.categories.push(category);
      return category;
    });
    res.status(201).json(created);
  });

  router.put('/:id', requireAdmin, async (req, res) => {
    const updated = await store.mutate((tables) => {
      const category = find(tables.categories, req.params.id, 'הקטגוריה לא נמצאה');
      if (req.body?.name !== undefined) category.name = text(req.body.name);
      if (req.body?.color !== undefined) category.color = text(req.body.color);
      if (typeof req.body?.edgesOnly === 'boolean') category.edgesOnly = req.body.edgesOnly;
      if (typeof req.body?.colorsDay === 'boolean') category.colorsDay = req.body.colorsDay;
      assertNameAndColor(category, tables.categories);
      return category;
    });
    res.json(updated);
  });

  router.delete('/:id', requireAdmin, async (req, res) => {
    await store.mutate((tables) => {
      const category = find(tables.categories, req.params.id, 'הקטגוריה לא נמצאה');
      const events = tables.events.filter((event) => event.categoryId === category.id).length;
      if (events) {
        fail(`אי אפשר למחוק קטגוריה שמשויכים אליה ${events} מופעים. יש לשנות את הקטגוריה שלהם קודם.`);
      }
      if (tables.categories.length === 1) fail('חייבת להישאר לפחות קטגוריה אחת');
      tables.categories.splice(tables.categories.indexOf(category), 1);
    });
    res.status(204).end();
  });

  return router;
}

// Site-wide settings and their defaults. Stored as text, one per row (a yes/no as "כן"/"לא").
const SITE_SETTINGS = {
  // In the yearly graph, keep the rows of the top units (those with no parent) in view while scrolling.
  pinTopUnits: false,
  // The site's name, at the top of the page and in the browser's tab; "" for the usual name.
  siteName: '',
  // A picture shown beside the name, as a data: address; "" for none.
  siteLogo: '',
};
const MAX_SITE_NAME = 60;

/** Site settings: everyone reads them (they shape what is shown), an administrator changes them. */
export function siteSettingsRouter(store) {
  const router = Router();
  const current = (rows) => {
    const settings = { ...SITE_SETTINGS };
    for (const { key, value } of rows) {
      if (!(key in settings)) continue;
      settings[key] = typeof SITE_SETTINGS[key] === 'boolean' ? value === 'כן' : String(value ?? '');
    }
    return settings;
  };

  router.get('/', (req, res) => res.json(current(store.table('settings'))));

  router.put('/', requireAdmin, async (req, res) => {
    const saved = await store.mutate((tables) => {
      for (const [key, usual] of Object.entries(SITE_SETTINGS)) {
        const value = req.body?.[key];
        if (typeof value !== typeof usual) continue;
        let stored;
        if (typeof value === 'boolean') {
          stored = value ? 'כן' : 'לא';
        } else {
          stored = text(value);
          if (key === 'siteName' && stored.length > MAX_SITE_NAME) fail(`שם האתר ארוך מדי (עד ${MAX_SITE_NAME} תווים)`);
          // The picture is kept inside the workbook, where a cell holds about 32,000 characters.
          if (key === 'siteLogo' && stored && (!ICON.test(stored) || stored.length > MAX_ICON_LENGTH)) fail('הסמל אינו תמונה תקינה או שהוא גדול מדי');
        }
        tables.settings = tables.settings.filter((row) => row.key !== key);
        tables.settings.push({ key, value: stored });
      }
      return current(tables.settings);
    });
    res.json(saved);
  });

  return router;
}

/** The statuses an event can have: everyone reads them, an administrator changes them. */
export function statusesRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(statusesOf({ statuses: store.table('statuses') })));

  // A workbook from before statuses could be edited has none stored: start from the defaults.
  const stored = (tables) => {
    if (tables.statuses.length === 0) tables.statuses.push(...structuredClone(DEFAULT_STATUSES));
    return tables.statuses;
  };

  function validate(status, statuses) {
    if (!status.name) fail('חובה למלא שם');
    if (statuses.some((other) => other.id !== status.id && other.name === status.name)) fail('השם כבר קיים');
    if (!Number.isFinite(status.order)) fail('סדר התצוגה חייב להיות מספר');
  }

  router.post('/', requireAdmin, async (req, res) => {
    const created = await store.mutate((tables) => {
      const statuses = stored(tables);
      const order = req.body?.order;
      const status = {
        id: newId('S'),
        name: text(req.body?.name),
        strike: req.body?.strike === true,
        order: order !== undefined && order !== '' && order !== null
          ? Number(order)
          : Math.max(0, ...statuses.map((other) => other.order ?? 0)) + 1,
      };
      validate(status, statuses);
      statuses.push(status);
      return status;
    });
    res.status(201).json(created);
  });

  router.put('/:id', requireAdmin, async (req, res) => {
    const updated = await store.mutate((tables) => {
      const status = find(stored(tables), req.params.id, 'הסטטוס לא נמצא');
      const oldName = status.name;
      if (req.body?.name !== undefined) status.name = text(req.body.name);
      if (typeof req.body?.strike === 'boolean') status.strike = req.body.strike;
      if (req.body?.order !== undefined && req.body.order !== '' && req.body.order !== null) status.order = Number(req.body.order);
      validate(status, tables.statuses);
      // Events keep the status by its name, so a renamed status is renamed in them too.
      if (status.name !== oldName) {
        tables.events = tables.events.map((event) => (event.status === oldName ? { ...event, status: status.name } : event));
      }
      return status;
    });
    res.json(updated);
  });

  router.delete('/:id', requireAdmin, async (req, res) => {
    await store.mutate((tables) => {
      const statuses = stored(tables);
      const status = find(statuses, req.params.id, 'הסטטוס לא נמצא');
      const events = tables.events.filter((event) => event.status === status.name).length;
      if (events) fail(`אי אפשר למחוק סטטוס שמשויכים אליו ${events} מופעים. יש לשנות את הסטטוס שלהם קודם.`);
      if (statuses.length === 1) fail('חייב להישאר לפחות סטטוס אחד');
      statuses.splice(statuses.indexOf(status), 1);
    });
    res.status(204).end();
  });

  return router;
}

const byOrder = (rows) => [...rows].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));

/**
 * Layers: everyone reads them, an administrator changes them. The editors of a holidays layer can
 * also fill it with a year's holidays.
 */
export function layersRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(byOrder(store.table('layers'))));

  // The chosen editors, as a comma-separated list of the ids of existing users.
  function editorsOf(value, tables) {
    const wanted = [...new Set(Array.isArray(value) ? value.map(String) : String(value ?? '').split(','))].filter(Boolean);
    if (wanted.some((id) => !tables.users.some((user) => user.id === id))) fail('אחד העורכים שנבחרו אינו קיים');
    return wanted.join(',');
  }

  function fields(body, tables, current) {
    const has = (key) => body?.[key] !== undefined && body[key] !== null && body[key] !== '';
    return {
      name: body?.name !== undefined ? text(body.name) : current.name,
      color: body?.color !== undefined ? text(body.color) : current.color,
      kind: body?.kind !== undefined ? text(body.kind) : current.kind,
      editors: body?.editors !== undefined ? editorsOf(body.editors, tables) : (current?.editors ?? ''),
      order: has('order')
        ? Number(body.order)
        : (current?.order ?? Math.max(0, ...tables.layers.map((layer) => layer.order ?? 0)) + 1),
    };
  }

  function validate(layer, tables) {
    assertNameAndColor(layer, tables.layers);
    if (!LAYER_KINDS.includes(layer.kind)) fail('סוג השכבה אינו תקין');
    if (!Number.isFinite(layer.order)) fail('סדר התצוגה חייב להיות מספר');
  }

  router.post('/', requireAdmin, async (req, res) => {
    const created = await store.mutate((tables) => {
      const layer = { id: newId('L'), ...fields({ name: '', color: '', kind: '', ...req.body }, tables) };
      validate(layer, tables);
      tables.layers.push(layer);
      return layer;
    });
    res.status(201).json(created);
  });

  router.put('/:id', requireAdmin, async (req, res) => {
    const updated = await store.mutate((tables) => {
      const layer = find(tables.layers, req.params.id, 'השכבה לא נמצאה');
      const changed = { ...layer, ...fields(req.body ?? {}, tables, layer) };
      validate(changed, tables);
      // The kind decides what its events are made of, so it stays while it has events.
      if (changed.kind !== layer.kind && tables.events.some((event) => event.layerId === layer.id)) {
        fail('אי אפשר לשנות את הסוג של שכבה שיש בה מופעים');
      }
      Object.assign(layer, changed);
      return layer;
    });
    res.json(updated);
  });

  router.delete('/:id', requireAdmin, async (req, res) => {
    await store.mutate((tables) => {
      const layer = find(tables.layers, req.params.id, 'השכבה לא נמצאה');
      const events = tables.events.filter((event) => event.layerId === layer.id).length;
      if (req.query.withEvents === '1') deleteEventsWhere(tables, req.user.username, (event) => event.layerId === layer.id);
      else if (events) fail(`אי אפשר למחוק שכבה שיש בה ${events} מופעים. יש למחוק אותם קודם.`);
      tables.layers.splice(tables.layers.indexOf(layer), 1);
    });
    res.status(204).end();
  });

  /**
   * Adds days to a holidays layer - the site works out a year's holidays and sends them here. A
   * day with the same name and start date as one already in the layer is skipped, so adding the
   * same year twice changes nothing.
   */
  router.post('/:id/holidays', requireLogin, async (req, res) => {
    const report = await store.mutate((tables) => {
      const layer = find(tables.layers, req.params.id, 'השכבה לא נמצאה');
      if (!canEditLayer(req.user, layer)) throw new HttpError(403, 'אין לך הרשאה לערוך מופעים של שכבה זו');
      if (layer.kind !== HOLIDAYS) fail('אפשר להוסיף חגים רק לשכבת חגים');
      const days = Array.isArray(req.body?.holidays) ? req.body.holidays : [];
      const existing = new Set(
        tables.events.filter((event) => event.layerId === layer.id).map((event) => `${event.title}|${event.startDate}`),
      );
      const now = new Date().toISOString();
      const user = req.user.username;
      let added = 0;
      for (const day of days) {
        const event = {
          id: newId('E'), title: text(day?.title), startDate: text(day?.startDate), endDate: text(day?.endDate || day?.startDate),
          startTime: '', endTime: '', unitId: '', layerId: layer.id, categoryId: '', location: '', description: '',
          status: '', showInGraph: false, blockedUnits: '', locked: false,
          createdBy: user, createdAt: now, updatedBy: user, updatedAt: now, version: 1,
        };
        validateEvent(event, tables);
        const key = `${event.title}|${event.startDate}`;
        if (existing.has(key)) continue;
        existing.add(key);
        // Not written to the change log: a year's holidays would push everything else out of
        // "recent changes", and mark every holiday as just changed.
        tables.events.push(event);
        added += 1;
      }
      return { added, skipped: days.length - added };
    });
    res.json(report);
  });

  return router;
}
