// The one-time move from the earlier fixed colours to the colour table (SharePoint version only,
// user, 18.11): layers and top units take the nearest free colour of the table; the earlier
// automatic shades of the second level become the choices of their top unit's editors; categories
// take the nearest colour of the table; `shade` leaves the units; the settings get colorModel 2,
// and data with it is never moved again.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { COLOR_MODEL, legacyColors, migrateColors, needsColorMigration } from '../client/src/colorMigration.ts';
import { decode, emptyData, LEGACY_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import { applyColors, COLOR_TABLE, isTableColor, nearestTableColor } from '../client/src/palette.ts';
import { DEFAULT_SETTINGS, type Layer, type Unit } from '../client/src/types.ts';
import { folderSite } from './sites.ts';

const byName = (name: string) => COLOR_TABLE.find((entry) => entry.name === name)!.color;

const OLD_LAYERS = [
  // Both nearest to amber: the first in display order keeps it.
  { id: 'L-HOL', name: 'חגים', color: '#f2c230', kind: 'חגים', editors: '', order: 1, icon: '' },
  { id: 'L-OTHER', name: 'עוד צהוב', color: '#f0c040', kind: 'מופעים', editors: '', order: 2, icon: '' },
  { id: 'L-NAVY', name: 'הנהלה', color: '#1f3f8f', kind: 'מופעים', editors: '', order: 3, icon: '' },
];
const OLD_UNITS = [
  { id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#d01d21', order: 1, icon: '' },
  // The second level, with their earlier shades of red (shade 0 and 1).
  { id: 'U-OPS', name: 'מבצעים', parentId: 'U-ROOT', color: '#feaaad', order: 1, icon: '', shade: 0 },
  { id: 'U-HR', name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#5c0300', order: 2, icon: '', shade: 1 },
  // Without a shade (saved before shades were kept): the next free shade, in display order.
  { id: 'U-LOG', name: 'לוגיסטיקה', parentId: 'U-ROOT', color: '#123456', order: 3, icon: '' },
  // The third level: no choice of its own.
  { id: 'U-TEAM', name: 'צוות', parentId: 'U-HR', color: '#5c0300', order: 1, icon: '' },
  // A second top unit, near the first one's red: the next nearest free colour.
  { id: 'U-OTHER', name: 'ארגון שני', parentId: '', color: '#d0202a', order: 2, icon: '' },
  { id: 'U-OTHER-A', name: 'שני א', parentId: 'U-OTHER', color: '#fad5eb', order: 1, icon: '', shade: 0 },
];
const OLD_CATEGORIES = [
  { id: 'C-EVENT', name: 'אירוע', color: '#1f6feb', edgesOnly: false, colorsDay: false },
  // Two that land on the same colour of the table: both keep it.
  { id: 'C-A', name: 'א', color: '#0969da', edgesOnly: false, colorsDay: false },
  { id: 'C-B', name: 'ב', color: '#0a68d8', edgesOnly: false, colorsDay: false },
];

const RED_DARK = byName('אדום עמוק');
const PINK_DARK = byName("ורוד-מג'נטה עמוק");

/** What the old data reads as (the same for a settings file and a backup). */
function assertMoved(data: { units: Unit[]; layers: Layer[]; categories: { id: string; color: string }[]; settings: any }) {
  const color = (items: { id: string; color: string }[], id: string) => items.find((item) => item.id === id)!.color;
  assert.equal(data.settings.colorModel, COLOR_MODEL);
  // Layers, then top units, in display order: the nearest free colour of the table.
  assert.equal(color(data.layers, 'L-HOL'), byName('ענבר'));
  assert.ok(isTableColor(color(data.layers, 'L-OTHER')) && color(data.layers, 'L-OTHER') !== byName('ענבר'));
  assert.equal(color(data.layers, 'L-NAVY'), byName('כחול כהה'));
  assert.equal(color(data.units, 'U-ROOT'), RED_DARK);
  assert.equal(color(data.units, 'U-OTHER'), PINK_DARK);
  const held = [...data.layers.map((layer) => layer.color), color(data.units, 'U-ROOT'), color(data.units, 'U-OTHER')];
  assert.equal(new Set(held).size, 5, 'nobody twice');
  // Every unit beneath is stored with its top unit's colour, and has no shade any more.
  for (const id of ['U-OPS', 'U-HR', 'U-LOG', 'U-TEAM']) assert.equal(color(data.units, id), RED_DARK, id);
  assert.equal(color(data.units, 'U-OTHER-A'), PINK_DARK);
  for (const unit of data.units) assert.ok(!('shade' in unit), unit.id);
  // The earlier shades of the second level: the choices of the top unit's editors.
  const old = legacyColors(OLD_UNITS, OLD_LAYERS as Layer[]);
  const choices = data.settings.unitColorChoices;
  assert.deepEqual(Object.keys(choices).sort(), ['U-OTHER', 'U-ROOT']);
  assert.deepEqual(Object.keys(choices['U-ROOT']), ['U-OPS', 'U-HR', 'U-LOG'], 'the second level only, in display order');
  assert.equal(choices['U-ROOT']['U-OPS'], nearestTableColor(old.get('U-OPS')!)!.color);
  assert.equal(choices['U-ROOT']['U-OPS'], byName('אדום בהיר'));
  assert.deepEqual(Object.keys(choices['U-OTHER']), ['U-OTHER-A']);
  for (const [, chosen] of Object.entries<Record<string, string>>(choices)) {
    for (const value of Object.values(chosen)) {
      assert.ok(isTableColor(value));
      assert.ok(!held.includes(value), 'never a layer or top unit colour');
    }
  }
  const siblings = Object.values(choices['U-ROOT']);
  assert.equal(new Set(siblings).size, siblings.length, 'never a sibling colour');
  // Categories: the nearest colour of the table, shared or not.
  assert.equal(color(data.categories, 'C-EVENT'), nearestTableColor('#1f6feb')!.color);
  assert.equal(color(data.categories, 'C-A'), color(data.categories, 'C-B'));
  assert.ok(data.categories.every((category) => isTableColor(category.color)));
}

const oldSettings = () => ({ units: OLD_UNITS, layers: OLD_LAYERS, categories: OLD_CATEGORIES, settings: { siteName: 'לוח', siteLogo: '' } });

describe('moving to the colour table', () => {
  test('a blank site and the default settings carry no marker (or old data would read as moved)', () => {
    assert.equal('colorModel' in emptyData().settings, false);
    assert.equal('colorModel' in DEFAULT_SETTINGS, false);
    assert.ok(needsColorMigration(emptyData().settings));
    assert.ok(needsColorMigration(undefined));
    assert.ok(!needsColorMigration({ siteName: '', siteLogo: '', colorModel: 2 }));
  });

  test('the earlier shades become the top unit editors\' choices; levels, siblings, layers and the top unit itself respected', () => {
    // As fillSettings reads it: moved, then made to follow the table.
    const moved = migrateColors({ ...emptyData(), ...oldSettings() } as any);
    assertMoved({ ...moved, ...applyColors(moved.units, moved.layers) });
    // The data given is left as it is.
    assert.equal((OLD_UNITS[1] as any).shade, 0);
  });

  test('more units on the second level than free colours: the rest get no choice', () => {
    // 50 layers and the top unit leave one or two colours (the layers' earlier colours are worked
    // out first, so some may land on the same one) for its units.
    const layers = COLOR_TABLE.slice(2).map((entry, i) => ({ id: `L-${i}`, name: `${i}`, color: entry.color, kind: 'מופעים', editors: '', order: i, icon: '' }));
    const units = [
      { id: 'T', name: 'T', parentId: '', color: COLOR_TABLE[0].color, order: 1, icon: '' },
      { id: 'A', name: 'A', parentId: 'T', color: '', order: 1, icon: '' },
      { id: 'B', name: 'B', parentId: 'T', color: '', order: 2, icon: '' },
    ];
    const data = migrateColors({ units, layers, categories: [], settings: { siteName: '', siteLogo: '' } } as any);
    const held = new Set([...data.layers, ...data.units.filter((u: Unit) => u.id === 'T')].map((item: { color: string }) => item.color));
    const left = COLOR_TABLE.filter((entry) => !held.has(entry.color)).map((entry) => entry.color);
    assert.equal(left.length, 1);
    assert.deepEqual(data.settings.unitColorChoices, { T: { A: left[0] } });
  });

  test('an old settings file reads moved for everyone, is written only by the next save, and never moves again', async () => {
    const site = await folderSite();
    try {
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      Object.assign(settings, oldSettings());
      const oldText = JSON.stringify(settings);
      await fs.writeFile(file, oldText);

      const visitor = site.visitor();
      const units = await visitor('GET', '/api/units');
      const layers = await visitor('GET', '/api/layers');
      const categories = await visitor('GET', '/api/categories');
      // The marker is the files' own: the site settings as the page gets them do not show it.
      assert.equal('colorModel' in (await visitor('GET', '/api/settings')), false);
      assertMoved({ units, layers, categories, settings: { colorModel: 2, unitColorChoices: migrateColors({ ...oldSettings() } as any).settings.unitColorChoices } });
      assert.deepEqual(await site.admin.reopen()('GET', '/api/units'), units);
      // Reading writes nothing.
      assert.equal(await fs.readFile(file, 'utf8'), oldText);

      // The next save of the settings file carries the moved colours and the marker.
      await site.admin.reopen()('PUT', '/api/settings', { siteName: 'לוח המטה' });
      const saved = JSON.parse(await fs.readFile(file, 'utf8'));
      assertMoved(saved);
      // Read again: the same, nothing moved twice.
      const again = site.admin.reopen();
      assert.deepEqual(await again('GET', '/api/units'), units);
      await again('PUT', '/api/settings', { siteName: 'לוח' });
      const savedAgain = JSON.parse(await fs.readFile(file, 'utf8'));
      assert.deepEqual(savedAgain.units, saved.units);
      assert.deepEqual(savedAgain.settings.unitColorChoices, saved.settings.unitColorChoices);
    } finally {
      await site.close();
    }
  });

  test('with the marker: a choice cleared never comes back, and nothing else is moved', async () => {
    const site = await folderSite();
    try {
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      Object.assign(settings, oldSettings());
      // As saved after the move, with the choices cleared - and a category colour outside the table.
      settings.settings = { siteName: 'לוח', siteLogo: '', colorModel: 2 };
      settings.units = OLD_UNITS.map(({ shade: _shade, ...unit }) => unit);
      await fs.writeFile(file, JSON.stringify(settings));
      const admin = site.admin.reopen();
      await admin('PUT', '/api/settings', { siteName: 'לוח המטה' });
      const saved = JSON.parse(await fs.readFile(file, 'utf8'));
      assert.equal(saved.settings.colorModel, 2);
      assert.equal('unitColorChoices' in saved.settings, false);
      // Categories are not moved again.
      assert.equal(saved.categories.find((c: any) => c.id === 'C-EVENT').color, '#1f6feb');
      // Layers and units still follow the table.
      assert.ok([...saved.layers, ...saved.units].every((item: any) => isTableColor(item.color)));
    } finally {
      await site.close();
    }
  });

  test('an old backup is moved the same way, and on restore', async () => {
    const backup = { ...emptyData(), ...oldSettings() };
    assertMoved(decode(JSON.stringify(backup)));
    // A backup taken after the move is read as it is.
    const moved = decode(JSON.stringify(backup));
    assert.deepEqual(decode(JSON.stringify(moved)).settings, moved.settings);
    assert.deepEqual(decode(JSON.stringify(moved)).units, moved.units);

    const site = await folderSite();
    try {
      const name = 'calendar-backup-2026-01-01.txt';
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(backup));
      await site.admin('POST', `/api/backups/${encodeURIComponent(name)}/restore`);
      const saved = JSON.parse(await fs.readFile(path.join(site.dataDir!, SETTINGS_FILE), 'utf8'));
      assertMoved(saved);
    } finally {
      await site.close();
    }
  });

  test('the single data file of earlier versions is moved the same way, and split with the marker', async () => {
    const site = await folderSite();
    try {
      const dir = site.dataDir!;
      const settings = JSON.parse(await fs.readFile(path.join(dir, SETTINGS_FILE), 'utf8'));
      for (const name of await fs.readdir(dir)) await fs.rm(path.join(dir, name));
      await fs.writeFile(path.join(dir, LEGACY_FILE), JSON.stringify({
        format: 1, revision: 3, writes: [], users: settings.users, ...oldSettings(), events: [], changes: [], backups: [],
      }));
      const visitor = site.visitor();
      const units = await visitor('GET', '/api/units');
      const layers = await visitor('GET', '/api/layers');
      const categories = await visitor('GET', '/api/categories');
      assertMoved({ units, layers, categories, settings: { colorModel: 2, unitColorChoices: migrateColors({ ...oldSettings() } as any).settings.unitColorChoices } });

      await site.admin.reopen()('POST', '/api/split');
      assertMoved(JSON.parse(await fs.readFile(path.join(dir, SETTINGS_FILE), 'utf8')));
    } finally {
      await site.close();
    }
  });

  test('a new site: its first settings file already has the marker and colours of the table', async () => {
    const site = await folderSite();
    try {
      const saved = JSON.parse(await fs.readFile(path.join(site.dataDir!, SETTINGS_FILE), 'utf8'));
      assert.equal(saved.settings.colorModel, 2);
      assert.ok(saved.units.every((unit: any) => isTableColor(unit.color)));
      assert.ok(saved.categories.every((category: any) => isTableColor(category.color)));
    } finally {
      await site.close();
    }
  });
});
