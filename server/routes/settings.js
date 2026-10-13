import { randomUUID } from 'node:crypto';
import { Router } from 'express';
import { requireAdmin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { withDescendants } from '../units.js';

const COLOR = /^#[0-9a-f]{6}$/i;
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

function assertNameAndColor(row, siblings) {
  if (!row.name) fail('חובה למלא שם');
  if (!COLOR.test(row.color)) fail('הצבע אינו תקין');
  const duplicate = siblings.some(
    (other) => other.id !== row.id && other.name.toLowerCase() === row.name.toLowerCase(),
  );
  if (duplicate) fail('השם כבר קיים');
}

/** Units: everyone reads the tree, only an administrator changes it. */
export function unitsRouter(store) {
  const router = Router();

  router.get('/', (req, res) => res.json(store.table('units')));

  function validate(unit, tables) {
    const siblings = tables.units.filter((other) => other.parentId === unit.parentId);
    assertNameAndColor(unit, siblings);
    if (unit.parentId) {
      if (!tables.units.some((other) => other.id === unit.parentId)) fail('יחידת האב אינה קיימת');
      // A unit cannot sit beneath itself or beneath one of its own sub-units.
      if (withDescendants(tables.units, [unit.id]).has(unit.parentId)) {
        fail('אי אפשר להעביר יחידה אל מתחת לעצמה או לאחת מתתי-היחידות שלה');
      }
    }
    if (!Number.isFinite(unit.order)) fail('סדר התצוגה חייב להיות מספר');
  }

  function fields(body, tables, current) {
    const parentId = body.parentId !== undefined ? text(body.parentId) : (current?.parentId ?? '');
    const lastOrder = Math.max(
      0,
      ...tables.units.filter((unit) => unit.parentId === parentId).map((unit) => unit.order ?? 0),
    );
    return {
      name: body.name !== undefined ? text(body.name) : current.name,
      parentId,
      color: body.color !== undefined ? text(body.color) : current.color,
      order:
        body.order !== undefined && body.order !== '' && body.order !== null
          ? Number(body.order)
          : (current?.order ?? lastOrder + 1),
    };
  }

  router.post('/', requireAdmin, async (req, res) => {
    const created = await store.mutate((tables) => {
      const unit = { id: newId('U'), ...fields({ name: '', color: '', ...req.body }, tables) };
      validate(unit, tables);
      tables.units.push(unit);
      return unit;
    });
    res.status(201).json(created);
  });

  router.put('/:id', requireAdmin, async (req, res) => {
    const updated = await store.mutate((tables) => {
      const unit = find(tables.units, req.params.id, 'היחידה לא נמצאה');
      Object.assign(unit, fields(req.body ?? {}, tables, unit));
      validate(unit, tables);
      return unit;
    });
    res.json(updated);
  });

  router.delete('/:id', requireAdmin, async (req, res) => {
    await store.mutate((tables) => {
      const unit = find(tables.units, req.params.id, 'היחידה לא נמצאה');
      const count = (rows, key) => rows.filter((row) => row[key] === unit.id).length;
      const inUse = [
        [count(tables.units, 'parentId'), 'תתי-יחידות'],
        [count(tables.events, 'unitId'), 'מופעים'],
        [count(tables.users, 'unitId'), 'משתמשים'],
      ].filter(([n]) => n > 0);
      if (inUse.length) {
        const details = inUse.map(([n, what]) => `${n} ${what}`).join(', ');
        fail(`אי אפשר למחוק יחידה שמשויכים אליה ${details}. יש להעביר או למחוק אותם קודם.`);
      }
      if (tables.units.length === 1) fail('חייבת להישאר לפחות יחידה אחת');
      tables.units.splice(tables.units.indexOf(unit), 1);
    });
    res.status(204).end();
  });

  return router;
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

// Site-wide settings and their defaults. Stored as text, one per row.
const SITE_SETTINGS = {
  // In the yearly graph, keep the rows of the top units (those with no parent) in view while scrolling.
  pinTopUnits: false,
};

/** Site settings: everyone reads them (they shape what is shown), an administrator changes them. */
export function siteSettingsRouter(store) {
  const router = Router();
  const current = (rows) => {
    const settings = { ...SITE_SETTINGS };
    for (const { key, value } of rows) if (key in settings) settings[key] = value === 'כן';
    return settings;
  };

  router.get('/', (req, res) => res.json(current(store.table('settings'))));

  router.put('/', requireAdmin, async (req, res) => {
    const saved = await store.mutate((tables) => {
      for (const key of Object.keys(SITE_SETTINGS)) {
        if (typeof req.body?.[key] !== 'boolean') continue;
        tables.settings = tables.settings.filter((row) => row.key !== key);
        tables.settings.push({ key, value: req.body[key] ? 'כן' : 'לא' });
      }
      return current(tables.settings);
    });
    res.json(saved);
  });

  return router;
}
