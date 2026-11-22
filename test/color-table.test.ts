// The colour table (SharePoint version only, user, 18.11): 52 colours - 12 columns of pale, light,
// base and dark, plus a row of 4 dark colours. Layers and top units take colours of the table,
// nobody's twice; every unit beneath a top unit is stored with its top unit's colour.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { SETTINGS_FILE } from '../client/src/files/database.ts';
import {
  applyColors, COLOR_TABLE, COLOR_TAKEN, contrastRatio, DARK_COLORS_ROW, DARK_TEXT, firstFreeColor, freeColors,
  isTableColor, NO_FREE_COLOR, nearestTableColor, noFreeColorShown, TABLE_COLUMNS, WHITE_TEXT,
} from '../client/src/palette.ts';
import type { Layer, Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD } from './sites.ts';

const byName = (name: string) => COLOR_TABLE.find((entry) => entry.name === name)!;
const RED = byName('אדום');
const ORANGE = byName('כתום');
const TURQUOISE = byName('טורקיז');
const PINK = byName("ורוד-מג'נטה");
const AMBER = byName('ענבר');
const BLUE = byName('כחול');
/** The colours handed out first: the base row, in column order. */
const BASE = COLOR_TABLE.filter((entry) => entry.row === 'base');

/** Refused with this status and exactly this message. */
const refusedWith = (status: number, message: string) => (error: any) => {
  assert.equal(error.status, status);
  assert.equal(error.message, message);
  return true;
};

const unit = (id: string, parentId: string, color: string, extra: Partial<Unit> = {}): Unit =>
  ({ id, name: id, parentId, color, order: 1, icon: '', ...extra });
const layer = (id: string, color: string, order = 1): Layer =>
  ({ id, name: id, color, kind: 'מופעים', editors: '', order, icon: '' });

describe('the colour table', () => {
  test('52 colours: 12 named columns of pale, light, base and dark, and a row of 4 dark colours; all different', () => {
    assert.equal(COLOR_TABLE.length, 52);
    assert.deepEqual(TABLE_COLUMNS.map((column) => column.name), [
      'אדום', 'כתום', 'ענבר', 'ליים', 'ירוק', 'טורקיז', 'תכלת', 'כחול', 'אינדיגו', 'סגול', "ורוד-מג'נטה", 'אפור-כחלחל',
    ]);
    for (const row of ['pale', 'light', 'base', 'dark']) assert.equal(COLOR_TABLE.filter((entry) => entry.row === row).length, 12, row);
    assert.deepEqual(
      COLOR_TABLE.filter((entry) => entry.column === DARK_COLORS_ROW).map((entry) => [entry.name, entry.color]),
      [['כחול כהה', '#1f3f8f'], ['חום', '#6d4024'], ['ירוק חאקי', '#7b8a3e'], ['שחור', '#23272c']],
    );
    assert.equal(DARK_COLORS_ROW, 'צבעים כהים');
    for (const entry of COLOR_TABLE) assert.match(entry.color, /^#[0-9a-f]{6}$/);
    assert.equal(new Set(COLOR_TABLE.map((entry) => entry.color)).size, 52);
    assert.equal(new Set(COLOR_TABLE.map((entry) => entry.name)).size, 52);
    // A few cells as chosen (18.11), and the base shade carries the column's own name.
    assert.deepEqual(TABLE_COLUMNS[0].colors, ['#ffcdc8', '#ff9b93', '#ff4a4b', '#bc001d']);
    assert.deepEqual(TABLE_COLUMNS[11].colors, ['#d7dfe8', '#afbcca', '#8897a7', '#546577']);
    assert.equal(RED.color, '#ff4a4b');
    assert.equal(byName('אינדיגו').color, '#8782ff');
    // Each column goes from pale to dark.
    for (const { name, colors } of TABLE_COLUMNS) {
      const ratios = colors.map((color) => contrastRatio(color, '#000000'));
      assert.ok(ratios.every((ratio, index) => index === 0 || ratio < ratios[index - 1]), name);
    }
  });

  test('the text on each colour: dark on the pale and light rows, white on the dark ones, and readable on every one', () => {
    for (const entry of COLOR_TABLE) {
      const better = contrastRatio(entry.color, WHITE_TEXT) >= contrastRatio(entry.color, DARK_TEXT) ? WHITE_TEXT : DARK_TEXT;
      assert.equal(entry.text, better, entry.name);
      if (entry.row === 'pale' || entry.row === 'light') assert.equal(entry.text, DARK_TEXT, entry.name);
      // White on the dark rows - except where it would read worse than dark.
      if ((entry.row === 'dark' || !entry.row) && !['ענבר עמוק', 'ירוק חאקי'].includes(entry.name)) {
        assert.equal(entry.text, WHITE_TEXT, entry.name);
      }
      assert.ok(contrastRatio(entry.color, entry.text) >= (entry.name === 'ירוק חאקי' ? 4.1 : 4.5), `${entry.name} ${entry.color}`);
    }
    assert.equal(byName('ענבר עמוק').text, DARK_TEXT);
  });

  test('a colour of the table, in any case; and the nearest colour of the table to any colour', () => {
    assert.ok(isTableColor(RED.color));
    assert.ok(isTableColor(RED.color.toUpperCase()));
    assert.ok(!isTableColor('#123456'));
    assert.ok(!isTableColor(''));
    assert.ok(!isTableColor(undefined));
    assert.equal(nearestTableColor(RED.color)!.color, RED.color);
    // The earlier fixed colours land as decided (18.11): the 4 dark ones exactly, the rest nearby.
    assert.equal(nearestTableColor('#1f3f8f')!.color, '#1f3f8f');
    assert.equal(nearestTableColor('#23272c')!.color, '#23272c');
    assert.equal(nearestTableColor('#f2c230')!.name, 'ענבר');
    assert.equal(nearestTableColor('#009a9a')!.name, 'טורקיז');
    assert.equal(nearestTableColor('#82878c')!.name, 'אפור-כחלחל');
    // Among given colours only; none - nothing.
    assert.equal(nearestTableColor(RED.color, [ORANGE, BLUE])!.color, ORANGE.color);
    assert.equal(nearestTableColor(RED.color, []), undefined);
  });

  test('free colours: the whole table but what a layer or top unit holds; the base row is handed out first', () => {
    const units = [unit('U-TOP', '', RED.color), unit('U-SUB', 'U-TOP', RED.color)];
    const layers = [layer('L-1', AMBER.color), layer('L-2', byName('סגול חיוור').color)];
    for (const owner of ['layer', 'top'] as const) {
      const free = freeColors(units, layers, owner).map((entry) => entry.color);
      assert.equal(free.length, 49, owner);
      for (const taken of [RED.color, AMBER.color, byName('סגול חיוור').color]) assert.ok(!free.includes(taken), `${owner} ${taken}`);
    }
    // One's own colour is free to oneself.
    assert.ok(freeColors(units, layers, 'layer', 'L-1').some((entry) => entry.color === AMBER.color));
    assert.ok(freeColors(units, layers, 'top', 'U-TOP').some((entry) => entry.color === RED.color));
    // A unit beneath takes nothing.
    assert.equal(freeColors([unit('U-TOP', '', RED.color)], layers, 'layer').length, 49);
    // The first free colour: the base row first, in column order.
    assert.equal(firstFreeColor([], [], 'top'), BASE[0].color);
    assert.equal(firstFreeColor(units, [], 'layer'), BASE[1].color);
    assert.equal(firstFreeColor([], BASE.map((entry, index) => layer(`L-${index}`, entry.color)), 'top'), byName('אדום עמוק').color);
  });

  test('the "no free colour" message is shown by the field only when nothing is free', () => {
    const everyLayer = COLOR_TABLE.map((entry, index) => layer(`L-${index}`, entry.color));
    assert.equal(noFreeColorShown([], everyLayer, 'layer'), NO_FREE_COLOR);
    assert.equal(noFreeColorShown([], everyLayer, 'top'), NO_FREE_COLOR);
    assert.equal(noFreeColorShown([], everyLayer, 'layer', 'L-0'), undefined, "one's own colour is free to it");
    assert.equal(noFreeColorShown([], everyLayer.slice(1), 'top'), undefined);
  });

  test('applyColors: layers, then top units, unique in display order; every unit beneath takes its top unit colour', () => {
    const units = [
      unit('U-A', '', RED.color, { order: 1 }),
      // The same colour as the top unit before it: the nearest free colour.
      unit('U-B', '', RED.color, { order: 2 }),
      // A colour outside the table: the nearest free one.
      unit('U-C', '', '#009a9a', { order: 3 }),
      // A layer's colour: layers come first.
      unit('U-D', '', ORANGE.color, { order: 4 }),
      unit('U-A1', 'U-A', '#123456'),
      unit('U-A11', 'U-A1', PINK.color),
      unit('U-B1', 'U-B', RED.color),
      // In a loop of parents: left as it is.
      unit('U-X', 'U-Y', '#abcdef'),
      unit('U-Y', 'U-X', '#abcdef'),
    ];
    const layers = [layer('L-2', ORANGE.color, 2), layer('L-1', ORANGE.color, 1), layer('L-3', '#654321', 3)];
    const once = applyColors(units, layers);
    const color = (items: { id: string; color: string }[], id: string) => items.find((item) => item.id === id)!.color;
    // Layers in display order: the first keeps orange, the second takes the nearest free.
    assert.equal(color(once.layers, 'L-1'), ORANGE.color);
    assert.equal(color(once.layers, 'L-2'), nearestTableColor(ORANGE.color, COLOR_TABLE.filter((entry) => entry !== ORANGE))!.color);
    assert.ok(isTableColor(color(once.layers, 'L-3')));
    assert.equal(color(once.units, 'U-A'), RED.color);
    assert.notEqual(color(once.units, 'U-B'), RED.color);
    assert.equal(color(once.units, 'U-C'), TURQUOISE.color);
    assert.notEqual(color(once.units, 'U-D'), ORANGE.color);
    const held = [...once.layers.map((item) => item.color), ...['U-A', 'U-B', 'U-C', 'U-D'].map((id) => color(once.units, id))];
    assert.equal(new Set(held).size, held.length, 'nobody twice');
    assert.ok(held.every(isTableColor));
    // Beneath: the top unit's colour, at every level.
    assert.equal(color(once.units, 'U-A1'), RED.color);
    assert.equal(color(once.units, 'U-A11'), RED.color);
    assert.equal(color(once.units, 'U-B1'), color(once.units, 'U-B'));
    assert.equal(once.units.find((u) => u.id === 'U-X'), units.find((u) => u.id === 'U-X'));
    // Whatever already follows the rules is left as the same object, and a second run changes nothing.
    assert.equal(once.units[0], units[0]);
    assert.equal(once.layers[1], layers[1]);
    assert.deepEqual(applyColors(once.units, once.layers), once);
  });
});

describe('colours when saving (no server)', () => {
  test('a taken colour is refused; a colour outside the table becomes the nearest free one; a new one takes the first free', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const root = (await admin('GET', '/api/units'))[0];
      assert.ok(isTableColor(root.color), 'the first unit has a colour of the table');
      await assert.rejects(admin('POST', '/api/layers', { name: 'תפוס', color: root.color, kind: 'מופעים' }), refusedWith(400, COLOR_TAKEN));
      // Without a colour: the first free colour.
      const plain = await admin('POST', '/api/layers', { name: 'בלי צבע', kind: 'מופעים' });
      assert.equal(plain.color, firstFreeColor([root], [], 'layer'));
      await admin('DELETE', `/api/layers/${plain.id}`);
      const amber = await admin('POST', '/api/layers', { name: 'חגים', color: AMBER.color, kind: 'חגים' });
      assert.equal(amber.color, AMBER.color);
      await assert.rejects(admin('POST', '/api/layers', { name: 'שוב ענבר', color: AMBER.color, kind: 'מופעים' }), refusedWith(400, COLOR_TAKEN));
      await assert.rejects(admin('POST', '/api/units', { name: 'עליונה', parentId: '', color: AMBER.color }), refusedWith(400, COLOR_TAKEN));
      // Any shade of the table may go to a top unit; one outside the table becomes the nearest free.
      const pale = await admin('POST', '/api/units', { name: 'חיוורת', parentId: '', color: byName('ירוק חיוור').color });
      assert.equal(pale.color, byName('ירוק חיוור').color);
      const near = await admin('POST', '/api/units', { name: 'קרובה', parentId: '', color: '#009a9a' });
      assert.equal(near.color, TURQUOISE.color);
      // Saving again with one's own colour is fine.
      assert.equal((await admin('PUT', `/api/layers/${amber.id}`, { name: 'חגי ישראל', color: AMBER.color })).color, AMBER.color);
    } finally {
      await site.close();
    }
  });

  test('units beneath: stored with the top unit colour, at every level, also after a move or a change of the top unit', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const north = await admin('POST', '/api/units', { name: 'צפון', parentId: '', color: RED.color });
      const add = (name: string, parentId: string) => admin('POST', '/api/units', { name, parentId, color: '#000000' });
      const a = await add('א', north.id);
      const team = await add('צוות', a.id);
      assert.deepEqual([a.color, team.color], [RED.color, RED.color]);
      assert.ok(!('shade' in a), 'no shade any more');
      // A colour sent for a unit beneath is not taken.
      assert.equal((await admin('PUT', `/api/units/${a.id}`, { color: AMBER.color })).color, RED.color);
      const colorOf = async (id: string) => (await admin('GET', '/api/units')).find((u: any) => u.id === id).color;

      // The top unit changes colour: everything beneath follows.
      await admin('PUT', `/api/units/${north.id}`, { color: TURQUOISE.color });
      assert.equal(await colorOf(a.id), TURQUOISE.color);
      assert.equal(await colorOf(team.id), TURQUOISE.color);

      // Moved under another top unit: its colour there.
      const south = await admin('POST', '/api/units', { name: 'דרום', parentId: '', color: ORANGE.color });
      assert.equal((await admin('PUT', `/api/units/${a.id}`, { parentId: south.id })).color, ORANGE.color);
      assert.equal(await colorOf(team.id), ORANGE.color);

      // Made a top unit with the colour it had beneath (its top unit's): the first free colour, not refused.
      const expected = firstFreeColor(await admin('GET', '/api/units'), [], 'top');
      const top = await admin('PUT', `/api/units/${a.id}`, { parentId: '' });
      assert.equal(top.color, expected);
      assert.notEqual(top.color, ORANGE.color);
      assert.equal(await colorOf(team.id), top.color);

      // Everyone reads the same colours.
      assert.deepEqual(await site.visitor()('GET', '/api/units'), await admin.reopen()('GET', '/api/units'));
    } finally {
      await site.close();
    }
  });

  test("an editor's request never carries a colour; an old pending request with one is approved without it", async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const top = await admin('POST', '/api/units', { name: 'צפון', parentId: '', color: RED.color });
      const sub = await admin('POST', '/api/units', { name: 'צפון א', parentId: top.id });
      await admin('POST', '/api/users', { username: 'chief', fullName: 'ראש', password: PASSWORD, role: EDITOR, unitId: top.id });
      const chief = site.visitor();
      await chief.login('chief');
      const ask = (body: object) => chief('POST', '/api/requests', { subject: 'מסגרת', note: '', action: 'עדכון', ...body });
      const icon = `data:image/png;base64,${Buffer.from('picture').toString('base64')}`;

      // Their own unit: the icon only.
      await assert.rejects(ask({ targetId: top.id, changes: { color: TURQUOISE.color } }), refusedWith(400, 'לא שונה דבר במסגרת.'));
      const own = await ask({ targetId: top.id, changes: { color: TURQUOISE.color, icon } });
      assert.deepEqual(own.changes, { icon });
      // A unit beneath: its name, never its colour; a new unit beneath, no colour either.
      const renamed = await ask({ targetId: sub.id, changes: { name: 'צפון ב', color: TURQUOISE.color } });
      assert.deepEqual(renamed.changes, { name: 'צפון ב' });
      const adding = await ask({ action: 'הוספה', changes: { name: 'צפון ג', parentId: top.id, color: TURQUOISE.color } });
      assert.ok(!('color' in adding.changes));

      // A request saved by an earlier version with a colour in it: approved, the colour left out.
      for (const file of await fs.readdir(site.dataDir!)) {
        if (!file.startsWith('calendar-events-')) continue;
        const full = path.join(site.dataDir!, file);
        const content = JSON.parse(await fs.readFile(full, 'utf8'));
        const old = content.requests?.find((request: any) => request.id === own.id);
        if (!old) continue;
        old.changes.color = TURQUOISE.color;
        await fs.writeFile(full, JSON.stringify(content));
      }
      await admin.reopen()('POST', `/api/requests/${own.id}/approve`);
      const units = await admin.reopen()('GET', '/api/units');
      assert.equal(units.find((u: any) => u.id === top.id).color, RED.color);
      assert.equal(units.find((u: any) => u.id === top.id).icon, icon);
      await admin.reopen()('POST', `/api/requests/${adding.id}/approve`);
      assert.equal((await admin.reopen()('GET', '/api/units')).find((u: any) => u.name === 'צפון ג').color, RED.color);
    } finally {
      await site.close();
    }
  });

  test('every colour taken: a new layer or top unit is refused; each keeps its own colour when saved without choosing another', async () => {
    const site = await folderSite();
    try {
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      // More top units than colours: 50 with a colour each, and three red ones (one whose unit above is missing).
      settings.units = [
        ...COLOR_TABLE.slice(0, 50).map((entry, i) => ({ id: `U-T${i}`, name: `עליונה ${i}`, parentId: '', color: entry.color, order: i, icon: '' })),
        { id: 'U-R1', name: 'אדומה 1', parentId: '', color: RED.color, order: 60, icon: '' },
        { id: 'U-R2', name: 'אדומה 2', parentId: '', color: RED.color, order: 61, icon: '' },
        { id: 'U-LOST', name: 'אבודה', parentId: 'U-GONE', color: RED.color, order: 62, icon: '' },
      ];
      settings.layers = COLOR_TABLE.slice(50).map((entry, i) => ({ id: `L-${i}`, name: `שכבה ${i}`, color: entry.color, kind: 'מופעים', editors: '', order: i, icon: '' }));
      await fs.writeFile(file, JSON.stringify(settings));
      const admin = site.admin.reopen();
      const before = await admin('GET', '/api/units');
      const colorOf = (units: any[], id: string) => units.find((u: any) => u.id === id).color;

      await assert.rejects(admin('POST', '/api/layers', { name: 'עוד אחת', color: RED.color, kind: 'מופעים' }), refusedWith(400, NO_FREE_COLOR));
      await assert.rejects(admin('POST', '/api/units', { name: 'עליונה נוספת', parentId: '', color: RED.color }), refusedWith(400, NO_FREE_COLOR));
      // Renamed, reordered: kept, though nothing is free and some share a colour.
      assert.equal((await admin('PUT', '/api/units/U-R2', { name: 'שנייה' })).color, colorOf(before, 'U-R2'));
      assert.equal((await admin('PUT', '/api/units/U-R1', { name: 'ראשונה', order: 70 })).color, colorOf(before, 'U-R1'));
      // A unit whose unit above is missing is a top unit: a colour of the table too.
      assert.ok(isTableColor(colorOf(before, 'U-LOST')));
      assert.equal((await admin('PUT', '/api/layers/L-0', { name: 'שם אחר' })).color, COLOR_TABLE[50].color);
      // Choosing another colour is still blocked.
      await assert.rejects(admin('PUT', '/api/units/U-R2', { color: COLOR_TABLE[3].color }), refusedWith(400, NO_FREE_COLOR));
    } finally {
      await site.close();
    }
  });
});
