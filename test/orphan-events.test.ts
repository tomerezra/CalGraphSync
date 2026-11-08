// Events whose מסגרת or layer was deleted ("orphans"): an administrator may edit or delete them from
// the details card, and the form makes them choose an existing מסגרת, category and status first.
// SharePoint version only.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { SETTINGS_FILE } from '../client/src/files/database.ts';
import { canEditInDetails, DELETED_LAYER, DELETED_UNIT, deletedOwner, ownerMissing, withoutMissing } from '../client/src/orphans.ts';
import { cardContent } from '../client/src/legend.ts';
import { editableUnitIds } from '../client/src/units.ts';
import { ADMIN, type CalendarEvent, type EventFields, HOLIDAYS, LAYER_EVENTS, type Layer, type Unit, type User } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD, refused } from './sites.ts';

const unit = (id: string, parentId = '') => ({ id, parentId, name: id }) as Unit;
// ROOT > OPS > TEAM, and OTHER in another branch under ROOT.
const UNITS = [unit('ROOT'), unit('OPS', 'ROOT'), unit('TEAM', 'OPS'), unit('OTHER', 'ROOT')];
const LAYERS = [{ id: 'L-V', kind: LAYER_EVENTS, editors: 'LIAISON' }, { id: 'L-H', kind: HOLIDAYS, editors: '' }] as Layer[];
const person = (id: string, role: string, unitId = '') => ({ id, role, unitId, username: id, fullName: id }) as User;
const ev = (fields: Partial<CalendarEvent>) => ({ id: 'E', unitId: 'OPS', layerId: '', categoryId: 'C-1', status: 'מתוכנן', ...fields }) as CalendarEvent;

/** canEditInDetails for the user, with canEditEvent built as App.tsx builds it. */
function inDetails(user: User | null, event: CalendarEvent) {
  const units = editableUnitIds(user, UNITS);
  // As editableLayerIds (layers.ts) does: all of them for an administrator, else the layer's editors.
  const layers = new Set(user ? LAYERS.filter((l) => user.role === ADMIN || l.editors.split(',').includes(user.id)).map((l) => l.id) : []);
  const canEditEvent = (one: CalendarEvent) => (one.layerId ? layers.has(one.layerId) : units.has(one.unitId));
  return {
    card: canEditInDetails(user, event, canEditEvent, new Set(UNITS.map((u) => u.id)), new Set(LAYERS.map((l) => l.id))),
    drag: canEditEvent(event),
  };
}

describe('orphan events: who gets "עריכה" and "מחיקה" in the details card (SharePoint version)', () => {
  const admin = person('A', ADMIN);
  const people: [string, User | null][] = [
    ['editor of the unit above (ROOT)', person('R', EDITOR, 'ROOT')],
    ['editor of the unit (OPS)', person('O', EDITOR, 'OPS')],
    ['editor of a unit beneath (TEAM)', person('T', EDITOR, 'TEAM')],
    ['editor in another branch (OTHER)', person('X', EDITOR, 'OTHER')],
    ['layer editor', person('LIAISON', EDITOR, 'TEAM')],
    ['visitor not logged in', null],
  ];

  test('an administrator may edit an event whose מסגרת or layer is gone from the card, but not drag it', () => {
    for (const event of [ev({ unitId: 'GONE' }), ev({ unitId: '' }), ev({ unitId: '', layerId: 'L-GONE' })]) {
      assert.deepEqual(inDetails(admin, event), { card: true, drag: false }, JSON.stringify(event));
    }
  });

  test('nobody else gets them for an orphan', () => {
    for (const event of [ev({ unitId: 'GONE' }), ev({ unitId: '', layerId: 'L-GONE' })]) {
      for (const [who, user] of people) assert.deepEqual(inDetails(user, event), { card: false, drag: false }, who);
    }
  });

  test('events whose מסגרת or layer exists keep the usual rule, in the card and when dragging', () => {
    assert.deepEqual(inDetails(admin, ev({})), { card: true, drag: true });
    const ops = ev({ unitId: 'OPS' });
    const expected: Record<string, boolean> = {
      'editor of the unit above (ROOT)': true, 'editor of the unit (OPS)': true, 'editor of a unit beneath (TEAM)': false,
      'editor in another branch (OTHER)': false, 'layer editor': false, 'visitor not logged in': false,
    };
    for (const [who, user] of people) assert.deepEqual(inDetails(user, ops), { card: expected[who], drag: expected[who] }, who);
    const layerEvent = ev({ unitId: '', layerId: 'L-V' });
    for (const [who, user] of people) {
      const may = who === 'layer editor';
      assert.deepEqual(inDetails(user, layerEvent), { card: may, drag: may }, who);
    }
  });

  test('ownerMissing: a unit event by its unit, a layer event by its layer', () => {
    const units = new Set(['OPS']);
    const layers = new Set(['L-V']);
    assert.equal(ownerMissing({ unitId: 'OPS', layerId: '' }, units, layers), false);
    assert.equal(ownerMissing({ unitId: 'GONE', layerId: '' }, units, layers), true);
    assert.equal(ownerMissing({ unitId: '', layerId: 'L-V' }, units, layers), false);
    assert.equal(ownerMissing({ unitId: '', layerId: 'L-GONE' }, units, layers), true);
  });
});

describe('orphan events: the form makes them choose (SharePoint version)', () => {
  const units = new Set(['OPS', 'TRAINING']);
  const layers = new Set(['L-V', 'L-H']);
  const categories = [{ id: 'C-1' }, { id: 'C-2' }];
  const statuses = [{ name: 'מתוכנן' }, { name: 'בוטל' }];
  const open = (fields: Partial<EventFields>) => withoutMissing(ev(fields) as EventFields, units, layers, categories, statuses);

  test('a deleted מסגרת, layer, category or status starts empty; the rest is kept', () => {
    assert.deepEqual(
      open({ title: 'כנס', unitId: 'GONE', categoryId: 'C-GONE', status: 'נדחה' }),
      { ...ev({ title: 'כנס' }), unitId: '', layerId: '', categoryId: '', status: '' },
    );
    assert.deepEqual(open({ unitId: '', layerId: 'L-GONE' }), { ...ev({}), unitId: '', layerId: '' });
  });

  test('existing values stay as they are, and empty ones (a holidays day) stay empty', () => {
    assert.deepEqual(open({ unitId: 'TRAINING', categoryId: 'C-2', status: 'בוטל' }), ev({ unitId: 'TRAINING', categoryId: 'C-2', status: 'בוטל' }));
    assert.deepEqual(open({ unitId: '', layerId: 'L-H', categoryId: '', status: '' }), ev({ unitId: '', layerId: 'L-H', categoryId: '', status: '' }));
  });
});

describe('orphan events: the owner shown (SharePoint version)', () => {
  const units = new Map(UNITS.map((one) => [one.id, one]));
  const layers = new Map(LAYERS.map((one) => [one.id, one]));
  const notRecent = { recent: false, recentDays: 7 };

  test('a deleted מסגרת or layer is named as such; an existing one is not', () => {
    assert.equal(DELETED_UNIT, 'מסגרת שנמחקה');
    assert.equal(DELETED_LAYER, 'שכבה שנמחקה');
    assert.equal(deletedOwner(ev({ unitId: 'GONE' }), units, layers), DELETED_UNIT);
    assert.equal(deletedOwner(ev({ unitId: '', layerId: 'L-GONE' }), units, layers), DELETED_LAYER);
    assert.equal(deletedOwner(ev({ unitId: 'OPS' }), units, layers), null);
    assert.equal(deletedOwner(ev({ unitId: '', layerId: 'L-V' }), units, layers), null);
  });

  test('the hover card shows it in place of the owner', () => {
    const lookups = { units, layers, categories: new Map() };
    assert.deepEqual(cardContent(ev({ unitId: 'GONE', title: 'כנס', startDate: '2027-03-03', endDate: '2027-03-03' }), lookups, notRecent).owner.parts, [DELETED_UNIT]);
    assert.deepEqual(cardContent(ev({ unitId: '', layerId: 'L-GONE', title: 'ביקור', startDate: '2027-03-03', endDate: '2027-03-03' }), lookups, notRecent).owner.parts, [DELETED_LAYER]);
    assert.deepEqual(cardContent(ev({ unitId: 'TEAM', title: 'כנס', startDate: '2027-03-03', endDate: '2027-03-03' }), lookups, notRecent).owner.parts, ['ROOT', 'OPS', 'TEAM']);
  });
});

describe('orphan events through the site (SharePoint version)', () => {
  test('an administrator moves an event of a deleted מסגרת to an existing one, and may delete one; an editor may not', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const gone = await admin('POST', '/api/units', { name: 'נמחקת', parentId: 'U-ROOT', color: '#cf222e' });
      const training = await admin('POST', '/api/units', { name: 'הדרכה', parentId: 'U-ROOT', color: '#1a7f37' });
      await admin('POST', '/api/users', { username: 'editor1', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const day = { startDate: '2027-03-03', endDate: '2027-03-03', categoryId: 'C-EVENT' };
      const kenes = await admin('POST', '/api/events', { title: 'כנס', unitId: gone.id, ...day });
      const other = await admin('POST', '/api/events', { title: 'ישיבה', unitId: gone.id, ...day });
      // The מסגרת is gone from the settings file, its events file stays (as after a cut-short change).
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = settings.units.filter((one: any) => one.id !== gone.id);
      await fs.writeFile(file, JSON.stringify(settings));

      const page = site.visitor();
      await page.login('admin');
      const orphan = await page('GET', `/api/events/${kenes.id}`);
      // What the form sends while the box is still empty is refused; a missing status too.
      await assert.rejects(page('PUT', `/api/events/${kenes.id}`, { ...orphan, unitId: '' }), refused(400));
      await assert.rejects(page('PUT', `/api/events/${kenes.id}`, { ...orphan, unitId: training.id, status: '' }), refused(400));
      // An editor (even of the top מסגרת) may not touch it.
      const editor = site.visitor();
      await editor.login('editor1');
      await assert.rejects(editor('PUT', `/api/events/${kenes.id}`, { ...orphan, unitId: training.id }), refused(403));
      await assert.rejects(editor('DELETE', `/api/events/${other.id}`), refused(403));

      const moved = await page('PUT', `/api/events/${kenes.id}`, { ...orphan, unitId: training.id });
      assert.equal(moved.unitId, training.id);
      await page('DELETE', `/api/events/${other.id}`);

      const fresh = site.visitor();
      await fresh.login('admin');
      const events = await fresh('GET', '/api/events?from=2027-03-01&to=2027-03-31&internal=1');
      assert.deepEqual(events.map((one: any) => [one.title, one.unitId]), [['כנס', training.id]]);
      assert.deepEqual((await fresh('GET', '/api/diagnostics/health')).findings, []);
    } finally {
      await site.close();
    }
  });
});
