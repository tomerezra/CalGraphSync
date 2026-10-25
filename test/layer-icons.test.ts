// A layer carries a small icon like a unit (SharePoint version only): checked and saved with the
// layer, kept when a save does not send it, and "" for files and backups written before it existed.
// Events show the icon of their own unit (not of the units above it) or of their layer.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { decode, emptyData, SETTINGS_FILE } from '../client/src/files/database.ts';
import { cardContent, eventIcon } from '../client/src/legend.ts';
import type { CalendarEvent, Category, Layer, Unit } from '../client/src/types.ts';
import { folderSite, refused } from './sites.ts';

const ICON = `data:image/png;base64,${Buffer.from('shaped like a picture').toString('base64')}`;
const OTHER_ICON = `data:image/png;base64,${Buffer.from('another picture').toString('base64')}`;

describe('layer icons (no server)', () => {
  test('a layer of either kind carries an icon, checked like a unit icon and kept when not sent', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const outside = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים', icon: ICON });
      assert.equal(outside.icon, ICON);
      const holidays = await admin('POST', '/api/layers', { name: 'חגים ומועדים', color: '#d4a72c', kind: 'חגים', icon: OTHER_ICON });
      assert.equal(holidays.icon, OTHER_ICON);
      // Without an icon: "".
      assert.equal((await admin('POST', '/api/layers', { name: 'בלי סמל', color: '#123456', kind: 'מופעים' })).icon, '');

      // A save without the field keeps the icon.
      const renamed = await admin('PUT', `/api/layers/${outside.id}`, { name: 'גורם אחר' });
      assert.equal(renamed.icon, ICON);
      assert.equal((await site.visitor()('GET', '/api/layers')).find((layer: any) => layer.id === outside.id).icon, ICON);

      // Not a picture, or too big: refused, and the icon stays.
      await assert.rejects(admin('PUT', `/api/layers/${outside.id}`, { icon: 'http://example.com/a.png' }), refused(400));
      await assert.rejects(admin('PUT', `/api/layers/${outside.id}`, { icon: `data:image/png;base64,${'A'.repeat(40000)}` }), refused(400));
      await assert.rejects(admin('POST', '/api/layers', { name: 'שגוי', color: '#123456', kind: 'חגים', icon: 'data:text/html;base64,AAAA' }), refused(400));
      assert.equal((await site.visitor()('GET', '/api/layers')).find((layer: any) => layer.id === outside.id).icon, ICON);

      // "" takes it away.
      assert.equal((await admin('PUT', `/api/layers/${outside.id}`, { icon: '' })).icon, '');
    } finally {
      await site.close();
    }
  });

  test('layers in a settings file written before icons existed read as without an icon, and still save', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים', icon: ICON });
      // The settings file as an earlier version wrote it: the layer has no icon field.
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.layers = settings.layers.map(({ icon, ...rest }: any) => rest);
      await fs.writeFile(file, JSON.stringify(settings));

      const fresh = admin.reopen();
      const [read] = await fresh('GET', '/api/layers');
      assert.equal(read.id, layer.id);
      assert.equal(read.icon, '');
      // It can still be changed, and gets the field from then on.
      assert.equal((await fresh('PUT', `/api/layers/${layer.id}`, { name: 'שם חדש' })).icon, '');
      assert.equal((await fresh('PUT', `/api/layers/${layer.id}`, { icon: OTHER_ICON })).icon, OTHER_ICON);
    } finally {
      await site.close();
    }
  });

  test('a backup written before icons existed restores its layers without an icon', async () => {
    const backup = { ...emptyData(), layers: [{ id: 'L-OLD', name: 'שכבה ישנה', color: '#8250df', kind: 'מופעים', editors: '', order: 1 }] };
    assert.equal(decode(JSON.stringify(backup)).layers[0].icon, '');

    const site = await folderSite();
    try {
      const name = 'calendar-backup-2026-01-01.txt';
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(backup));
      await site.admin('POST', `/api/backups/${encodeURIComponent(name)}/restore`);
      const layers = await site.admin.reopen()('GET', '/api/layers');
      assert.deepEqual(layers.map((layer: any) => [layer.id, layer.icon]), [['L-OLD', '']]);
    } finally {
      await site.close();
    }
  });
});

describe('the icon drawn on an event', () => {
  const unit = (id: string, parentId: string, icon: string): Unit => ({ id, name: id, parentId, color: '#1f6feb', order: 1, icon });
  const layer = (id: string, kind: 'חגים' | 'מופעים', icon?: string): Layer =>
    ({ id, name: id, color: '#8250df', kind, editors: '', order: 1, ...(icon === undefined ? {} : { icon }) }) as Layer;
  const units = new Map([unit('U-TOP', '', ICON), unit('U-OPS', 'U-TOP', ''), unit('U-TEAM', 'U-OPS', OTHER_ICON)].map((u) => [u.id, u]));
  // L-SERVER is a layer as the server version answers it: without the field.
  const layers = new Map([layer('L-OUT', 'מופעים', ICON), layer('L-HOL', 'חגים', OTHER_ICON), layer('L-SERVER', 'מופעים')].map((l) => [l.id, l]));
  const categories = new Map<string, Category>();
  const event = (fields: Partial<CalendarEvent>) =>
    ({ id: 'E1', title: 'מופע', startDate: '2026-11-03', endDate: '2026-11-03', startTime: '', endTime: '', unitId: '', layerId: '', categoryId: '', status: '', locked: false, blockedUnits: '', ...fields }) as CalendarEvent;

  test("its own unit's icon only - none inherited from the units above", () => {
    assert.equal(eventIcon(event({ unitId: 'U-TEAM' }), { units, layers }), OTHER_ICON);
    assert.equal(eventIcon(event({ unitId: 'U-TOP' }), { units, layers }), ICON);
    // U-OPS has none, though the unit above it has one.
    assert.equal(eventIcon(event({ unitId: 'U-OPS' }), { units, layers }), '');
    assert.equal(eventIcon(event({ unitId: 'U-GONE' }), { units, layers }), '');
  });

  test("an event of a layer, and a holiday: the layer's icon", () => {
    assert.equal(eventIcon(event({ layerId: 'L-OUT' }), { units, layers }), ICON);
    assert.equal(eventIcon(event({ layerId: 'L-HOL' }), { units, layers }), OTHER_ICON);
    assert.equal(eventIcon(event({ layerId: 'L-SERVER' }), { units, layers }), '');
    assert.equal(eventIcon(event({ layerId: 'L-GONE', unitId: 'U-TOP' }), { units, layers }), '');
  });

  test('the hover card shows the same icon beside the unit path or the layer', () => {
    const lookups = { units, categories, layers };
    const notRecent = { recent: false, recentDays: 7 };
    assert.equal(cardContent(event({ unitId: 'U-TEAM' }), lookups, notRecent).owner.icon, OTHER_ICON);
    assert.equal(cardContent(event({ unitId: 'U-OPS' }), lookups, notRecent).owner.icon, '');
    assert.equal(cardContent(event({ layerId: 'L-OUT' }), lookups, notRecent).owner.icon, ICON);
    assert.equal(cardContent(event({ layerId: 'L-HOL' }), lookups, notRecent).owner.icon, OTHER_ICON);
  });
});
