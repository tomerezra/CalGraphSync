// The fixed colours of layers and units (SharePoint version only, stage 3 of the legend): one list
// shared by layers and top units, nobody's colour twice; the units on the second level get shades
// of their top unit's colour automatically and keep them; units further down take the colour of
// the second-level unit above them. Old data and old backups are corrected when read.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { textColorOn } from '../client/src/colors.ts';
import { decode, emptyData, SETTINGS_FILE } from '../client/src/files/database.ts';
import {
  applyPalette, colorDistance, COLOR_NOT_OFFERED, COLOR_TAKEN, FAMILIES, firstFreeColor, freeColors, NO_FREE_COLOR, noFreeColorShown, PALETTE,
  SHADES,
} from '../client/src/palette.ts';
import type { Layer, Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD } from './sites.ts';

/** The WCAG contrast ratio between two "#rrggbb" colours. */
function contrastRatio(a: string, b: string) {
  const channel = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const luminance = (color: string) => {
    const [r, g, b] = [1, 3, 5].map((i) => channel(parseInt(color.slice(i, i + 2), 16) / 255));
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  };
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
}

const byName = (name: string) => PALETTE.find((entry) => entry.name === name)!;
const RED = byName('אדום');
const PURPLE = byName('סגול');
const PINK = byName('ורוד-בורדו');
const ORANGE = byName('כתום');
const TURQUOISE = byName('טורקיז');
const YELLOW = byName('צהוב');
const GREY = byName('אפור');
const LIGHT_BLUE = byName('תכלת');
const DARK_BLUE = byName('כחול כהה');
const KHAKI = byName('ירוק חאקי');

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

describe('the colour list', () => {
  test('13 named colours, all different, with the four layer colours; families have 10 shades apart from everything', () => {
    assert.equal(PALETTE.length, 13);
    assert.equal(new Set(PALETTE.map((entry) => entry.color)).size, 13);
    assert.equal(new Set(PALETTE.map((entry) => entry.name)).size, 13);
    for (const name of ['צהוב', 'תכלת', 'כחול כהה', 'ירוק חאקי']) assert.ok(byName(name), name);
    // The layer colours are for layers only; so are grey and brown.
    for (const name of ['צהוב', 'תכלת', 'כחול כהה', 'ירוק חאקי', 'אפור', 'חום']) assert.equal(byName(name).shades.length, 0, name);
    for (const name of ['אדום', 'סגול', 'כתום', 'ורוד-בורדו']) assert.ok(FAMILIES.includes(byName(name)), name);
    for (const entry of PALETTE) assert.match(entry.color, /^#[0-9a-f]{6}$/);

    const everyColor = PALETTE.flatMap((entry) => [entry.color, ...entry.shades]);
    assert.equal(new Set(everyColor).size, everyColor.length, 'no colour twice, shades included');
    for (const family of FAMILIES) {
      assert.equal(family.shades.length, SHADES);
      // The base tone is never one of the shades, and each shade is far enough from every other
      // colour of the list - and from every shade of another family.
      assert.ok(!family.shades.includes(family.color));
      for (const shade of family.shades) {
        for (const other of PALETTE) {
          if (other === family) continue;
          assert.ok(colorDistance(shade, other.color) > 0.06, `${family.name} ${shade} - ${other.name}`);
          for (const otherShade of other.shades) assert.ok(colorDistance(shade, otherShade) > 0.06, `${shade} - ${otherShade}`);
        }
      }
    }
  });

  test('shades: the first 7 well apart, the last 3 apart enough, and text on each readable', () => {
    for (const family of FAMILIES) {
      family.shades.forEach((shade, index) => {
        // Shades 1-7: at least 0.08 from the base colour and from each other.
        // Shades 8-10: at least 0.06 from the base colour and from every other shade of the family.
        const [limit, others] = index < 7 ? [0.08, family.shades.slice(0, 7)] : [0.06, family.shades];
        for (const other of [family.color, ...others]) {
          if (other === shade) continue;
          assert.ok(colorDistance(shade, other) >= limit, `${family.name} shade ${index + 1} ${shade} - ${other}`);
        }
        // The text drawn on the shade has a WCAG contrast of at least 4.5.
        const text = textColorOn(shade);
        assert.ok(contrastRatio(shade, text) >= 4.5, `${family.name} shade ${index + 1} ${shade} - text ${text}`);
      });
    }
  });

  test('free colours: a layer is offered every colour nobody has, a top unit only the free family colours', () => {
    const units = [unit('U-TOP', '', RED.color), unit('U-SUB', 'U-TOP', RED.shades[0])];
    const layers = [layer('L-1', YELLOW.color), layer('L-2', PURPLE.color)];
    const forLayer = freeColors(units, layers, 'layer').map((entry) => entry.color);
    assert.equal(forLayer.length, 10);
    for (const taken of [RED, YELLOW, PURPLE]) assert.ok(!forLayer.includes(taken.color));
    assert.ok(forLayer.includes(GREY.color) && forLayer.includes(ORANGE.color));
    const forTop = freeColors(units, layers, 'top').map((entry) => entry.color);
    assert.deepEqual(forTop, FAMILIES.filter((entry) => ![RED, PURPLE].includes(entry)).map((entry) => entry.color));
    // One's own colour is free to oneself.
    assert.ok(freeColors(units, layers, 'layer', 'L-1').some((entry) => entry.color === YELLOW.color));
    assert.ok(freeColors(units, layers, 'top', 'U-TOP').some((entry) => entry.color === RED.color));
    // A second-level unit's shade takes nothing.
    assert.equal(freeColors([unit('U-TOP', '', RED.color)], layers, 'layer').length, 10);
  });
  test('a layer is offered the layer-only colours first, then the family colours; a new layer starts with the first of them', () => {
    const layerOnly = PALETTE.filter((entry) => !entry.shades.length);
    const units = [unit('U-TOP', '', RED.color)];
    assert.deepEqual(
      freeColors(units, [], 'layer').map((entry) => entry.color),
      [...layerOnly, ...FAMILIES.filter((entry) => entry !== RED)].map((entry) => entry.color),
    );
    assert.equal(firstFreeColor(units, [], 'layer'), YELLOW.color);
    // Yellow taken: the next layer-only colour; every layer-only colour taken: the first free family colour.
    assert.equal(firstFreeColor(units, [layer('L-1', YELLOW.color)], 'layer'), layerOnly[1].color);
    const allLayerOnly = layerOnly.map((entry, index) => layer(`L-${index}`, entry.color));
    assert.equal(firstFreeColor(units, allLayerOnly, 'layer'), FAMILIES.find((entry) => entry !== RED)!.color);
    // A top unit is offered the free family colours only.
    assert.equal(firstFreeColor(units, [], 'top'), FAMILIES.find((entry) => entry !== RED)!.color);
  });

  test('the "no free colour" message is shown by the field only when nothing is free (and then not repeated on save)', () => {
    const everyLayer = PALETTE.map((entry, index) => layer(`L-${index}`, entry.color));
    assert.equal(noFreeColorShown([], everyLayer, 'layer'), NO_FREE_COLOR);
    assert.equal(noFreeColorShown([], everyLayer, 'layer', 'L-0'), undefined, "one's own colour is free to it");
    assert.equal(noFreeColorShown([], everyLayer.slice(1), 'layer'), undefined);
    assert.equal(noFreeColorShown([], FAMILIES.map((entry, index) => layer(`L-${index}`, entry.color)), 'top'), NO_FREE_COLOR);
  });
});

describe('colours when saving (no server)', () => {
  test('a taken colour is refused; when no colour is free, saving is blocked', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const root = (await admin('GET', '/api/units'))[0];
      assert.ok(FAMILIES.some((entry) => entry.color === root.color), 'the first unit has a family colour');
      await assert.rejects(admin('POST', '/api/layers', { name: 'תפוס', color: root.color, kind: 'מופעים' }), refusedWith(400, COLOR_TAKEN));
      // Without a colour: the first free layer-only colour, not a family colour.
      const plain = await admin('POST', '/api/layers', { name: 'בלי צבע', kind: 'מופעים' });
      assert.equal(plain.color, YELLOW.color);
      await admin('DELETE', `/api/layers/${plain.id}`);
      const yellow = await admin('POST', '/api/layers', { name: 'חגים', color: YELLOW.color, kind: 'חגים' });
      assert.equal(yellow.color, YELLOW.color);
      await assert.rejects(admin('POST', '/api/layers', { name: 'שוב צהוב', color: YELLOW.color, kind: 'מופעים' }), refusedWith(400, COLOR_TAKEN));
      // A top unit cannot take a layer-only colour: one from outside its kind becomes the nearest free family colour.
      const top = await admin('POST', '/api/units', { name: 'עליונה', parentId: '', color: GREY.color });
      assert.ok(FAMILIES.some((entry) => entry.color === top.color));
      // Saving again with one's own colour is fine.
      assert.equal((await admin('PUT', `/api/layers/${yellow.id}`, { name: 'חגי ישראל', color: YELLOW.color })).color, YELLOW.color);

      // Every colour taken: a new layer is blocked; an existing one still saves.
      const used = new Set([root.color, YELLOW.color, top.color]);
      for (const entry of PALETTE.filter((candidate) => !used.has(candidate.color))) {
        await admin('POST', '/api/layers', { name: `שכבה ${entry.name}`, color: entry.color, kind: 'מופעים' });
      }
      await assert.rejects(admin('POST', '/api/layers', { name: 'עוד אחת', color: GREY.color, kind: 'מופעים' }), refusedWith(400, NO_FREE_COLOR));
      await assert.rejects(admin('POST', '/api/units', { name: 'עליונה נוספת', parentId: '', color: RED.color }), refusedWith(400, NO_FREE_COLOR));
      assert.equal((await admin('PUT', `/api/layers/${yellow.id}`, { name: 'חגים' })).color, YELLOW.color);
      // A unit under a top unit needs no colour of the list.
      const sub = await admin('POST', '/api/units', { name: 'תת', parentId: top.id, color: '#123456' });
      assert.equal(sub.color, FAMILIES.find((entry) => entry.color === top.color)!.shades[0]);
      // Made a top unit, it needs a free family colour: none is.
      await assert.rejects(admin('PUT', `/api/units/${sub.id}`, { parentId: '' }), refusedWith(400, NO_FREE_COLOR));

      // A deleted layer frees its colour.
      const greyLayer = (await admin('GET', '/api/layers')).find((candidate: any) => candidate.color === GREY.color);
      await admin('DELETE', `/api/layers/${greyLayer.id}`);
      assert.equal((await admin('POST', '/api/layers', { name: 'אפורה', color: GREY.color, kind: 'מופעים' })).color, GREY.color);
    } finally {
      await site.close();
    }
  });

  test('second-level shades: automatic, kept on adding and deleting, a new one in the first free place, the 11th starts over', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const top = await admin('POST', '/api/units', { name: 'צפון', parentId: '', color: RED.color });
      assert.equal(top.color, RED.color);
      const add = (name: string, parentId = top.id) => admin('POST', '/api/units', { name, parentId, color: '#000000' });
      const a = await add('א');
      const b = await add('ב');
      const c = await add('ג');
      assert.deepEqual([a, b, c].map((u) => [u.color, u.shade]), [[RED.shades[0], 0], [RED.shades[1], 1], [RED.shades[2], 2]]);
      // A colour sent for a unit beneath the top level is not taken.
      assert.equal((await admin('PUT', `/api/units/${a.id}`, { color: YELLOW.color })).color, RED.shades[0]);

      await admin('DELETE', `/api/units/${b.id}`);
      const colorOf = async (id: string) => (await admin('GET', '/api/units')).find((u: any) => u.id === id).color;
      assert.equal(await colorOf(a.id), RED.shades[0]);
      assert.equal(await colorOf(c.id), RED.shades[2]);
      // A new one takes the first free shade - the one the deleted unit had.
      const d = await add('ד');
      assert.equal(d.color, RED.shades[1]);
      // Renaming and reordering keep the shade.
      await admin('PUT', `/api/units/${c.id}`, { name: 'ג חדש', order: 0 });
      assert.equal(await colorOf(c.id), RED.shades[2]);

      // Up to ten each have their own; the 11th starts over from the first shade.
      const more = [];
      for (const name of ['ה', 'ו', 'ז', 'ח', 'ט', 'י', 'כ']) more.push(await add(name));
      const all = (await admin('GET', '/api/units')).filter((u: any) => u.parentId === top.id);
      assert.equal(new Set(all.map((u: any) => u.color)).size, 10);
      assert.ok(!all.some((u: any) => u.color === RED.color), 'never the base tone');
      const eleventh = await add('יא');
      assert.equal(eleventh.color, RED.shades[0]);
      assert.equal(eleventh.shade, 10);

      // Levels three and deeper: the colour of the second-level unit above.
      const team = await add('צוות', c.id);
      const squad = await add('חוליה', team.id);
      assert.equal(team.color, RED.shades[2]);
      assert.equal(squad.color, RED.shades[2]);
      assert.equal(team.shade, undefined);

      // The top unit changes colour: its units keep their places among the shades.
      await admin('PUT', `/api/units/${top.id}`, { color: TURQUOISE.color });
      assert.equal(await colorOf(c.id), TURQUOISE.shades[2]);
      assert.equal(await colorOf(d.id), TURQUOISE.shades[1]);
      assert.equal(await colorOf(squad.id), TURQUOISE.shades[2]);

      // Moved under another top unit: the first free shade there; its old place is free again.
      const south = await admin('POST', '/api/units', { name: 'דרום', parentId: '', color: ORANGE.color });
      assert.equal(south.color, ORANGE.color, 'a top unit with nothing beneath it shows the base tone');
      const first = await add('דרום א', south.id);
      const moved = await admin('PUT', `/api/units/${c.id}`, { parentId: south.id });
      assert.deepEqual([first.color, moved.color, moved.shade], [ORANGE.shades[0], ORANGE.shades[1], 1]);
      assert.equal(await colorOf(squad.id), ORANGE.shades[1]);
      assert.equal((await add('חדשה בצפון')).color, TURQUOISE.shades[2]);

      // Everyone reads the same colours.
      const visitor = site.visitor();
      assert.deepEqual(await visitor('GET', '/api/units'), await admin.reopen()('GET', '/api/units'));
    } finally {
      await site.close();
    }
  });

  test("an editor's requests: no colour beneath the top level; a top unit's colour only free, and checked again on approval", async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const top = await admin('POST', '/api/units', { name: 'צפון', parentId: '', color: RED.color });
      const sub = await admin('POST', '/api/units', { name: 'צפון א', parentId: top.id });
      await admin('POST', '/api/users', { username: 'chief', fullName: 'ראש', password: PASSWORD, role: EDITOR, unitId: top.id });
      await admin('POST', '/api/users', { username: 'sub', fullName: 'משנה', password: PASSWORD, role: EDITOR, unitId: sub.id });
      const chief = site.visitor();
      await chief.login('chief');
      const subEditor = site.visitor();
      await subEditor.login('sub');
      const ask = (who: typeof chief, body: object) => who('POST', '/api/requests', { subject: 'מסגרת', note: '', ...body });

      // A new unit beneath: no colour in the request; it gets its shade on approval.
      const adding = await ask(chief, { action: 'הוספה', changes: { name: 'צפון ב', parentId: top.id, color: YELLOW.color } });
      assert.ok(!('color' in adding.changes));
      await admin('POST', `/api/requests/${adding.id}/approve`);
      const added = (await admin('GET', '/api/units')).find((u: any) => u.id === adding.targetId);
      assert.equal(added.color, RED.shades[1]);

      // An editor of a second-level unit: the icon only.
      await assert.rejects(ask(subEditor, { action: 'עדכון', targetId: sub.id, changes: { color: TURQUOISE.color } }), refusedWith(400, 'לא שונה דבר במסגרת.'));
      const icon = `data:image/png;base64,${Buffer.from('picture').toString('base64')}`;
      const iconOnly = await ask(subEditor, { action: 'עדכון', targetId: sub.id, changes: { color: TURQUOISE.color, icon } });
      assert.deepEqual(iconOnly.changes, { icon });

      // An editor of a top unit: a free family colour only.
      const layerTaken = await admin('POST', '/api/layers', { name: 'שכבה', color: PINK.color, kind: 'מופעים' });
      await assert.rejects(ask(chief, { action: 'עדכון', targetId: top.id, changes: { color: PINK.color } }), refusedWith(400, COLOR_TAKEN));
      await assert.rejects(ask(chief, { action: 'עדכון', targetId: top.id, changes: { color: '#123456' } }), refusedWith(400, COLOR_NOT_OFFERED));
      await assert.rejects(ask(chief, { action: 'עדכון', targetId: top.id, changes: { color: GREY.color } }), refusedWith(400, COLOR_NOT_OFFERED));
      const recolor = await ask(chief, { action: 'עדכון', targetId: top.id, changes: { color: TURQUOISE.color } });
      assert.deepEqual(recolor.changes, { color: TURQUOISE.color });
      // Taken by the time it is approved: the approval fails, and "approve all" leaves it.
      await admin('POST', '/api/layers', { name: 'טורקיז', color: TURQUOISE.color, kind: 'מופעים' });
      await assert.rejects(admin('POST', `/api/requests/${recolor.id}/approve`), refusedWith(400, COLOR_TAKEN));
      assert.equal((await admin('POST', '/api/requests/approve-all', { ids: [recolor.id] })).left, 1);
      // Freed again: approved, and the units beneath follow.
      await admin('DELETE', `/api/layers/${layerTaken.id}`);
      const again = await ask(chief, { action: 'עדכון', targetId: top.id, changes: { color: PINK.color } });
      await admin('POST', `/api/requests/${again.id}/approve`);
      const units = await admin('GET', '/api/units');
      assert.equal(units.find((u: any) => u.id === top.id).color, PINK.color);
      assert.equal(units.find((u: any) => u.id === sub.id).color, PINK.shades[0]);
    } finally {
      await site.close();
    }
  });
});

describe('colours of data from before the list (no server)', () => {
  const OLD_LAYERS = [
    // Both nearest to the yellow: the first in display order keeps it.
    { id: 'L-HOL', name: 'חגים', color: '#f5c518', kind: 'חגים', editors: '', order: 1 },
    { id: 'L-OTHER', name: 'עוד צהוב', color: '#f0c040', kind: 'מופעים', editors: '', order: 2 },
    { id: 'L-SKY', name: 'מוסדות', color: '#3fb0e8', kind: 'מופעים', editors: '', order: 3 },
    { id: 'L-NAVY', name: 'הנהלה', color: '#203a90', kind: 'מופעים', editors: '', order: 4 },
    { id: 'L-FIELD', name: 'שטח', color: '#7d8b40', kind: 'מופעים', editors: '', order: 5 },
  ];
  const OLD_UNITS = [
    { id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#cf222e', order: 1, icon: '' },
    { id: 'U-OPS', name: 'מבצעים', parentId: 'U-ROOT', color: '#123456', order: 1, icon: '' },
    { id: 'U-HR', name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#654321', order: 2, icon: '' },
    { id: 'U-TEAM', name: 'צוות', parentId: 'U-HR', color: '#abcdef', order: 1, icon: '' },
    // A second top unit whose nearest family colour (red) is the first one's: the next nearest free.
    { id: 'U-OTHER', name: 'ארגון שני', parentId: '', color: '#d0202a', order: 2, icon: '' },
  ];

  /** What the old data reads as (the same for a settings file and a backup). */
  function assertCorrected(units: Unit[], layers: Layer[]) {
    const color = (items: { id: string; color: string }[], id: string) => items.find((item) => item.id === id)!.color;
    assert.equal(color(layers, 'L-HOL'), YELLOW.color);
    assert.notEqual(color(layers, 'L-OTHER'), YELLOW.color);
    assert.ok(PALETTE.some((entry) => entry.color === color(layers, 'L-OTHER')));
    assert.equal(color(layers, 'L-SKY'), LIGHT_BLUE.color);
    assert.equal(color(layers, 'L-NAVY'), DARK_BLUE.color);
    assert.equal(color(layers, 'L-FIELD'), KHAKI.color);
    assert.equal(color(units, 'U-ROOT'), RED.color);
    const other = color(units, 'U-OTHER');
    assert.ok(FAMILIES.some((entry) => entry.color === other) && other !== RED.color);
    assert.equal(new Set([...layers, ...units.filter((u) => !u.parentId)].map((item) => item.color)).size, 7, 'nobody twice');
    // Units beneath: the automatic colours, in display order.
    assert.deepEqual(
      ['U-OPS', 'U-HR', 'U-TEAM'].map((id) => [color(units, id), units.find((u) => u.id === id)!.shade]),
      [[RED.shades[0], 0], [RED.shades[1], 1], [RED.shades[1], undefined]],
    );
  }

  test('an old settings file reads corrected for everyone, and is written only by the next save', async () => {
    const site = await folderSite();
    try {
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = OLD_UNITS;
      settings.layers = OLD_LAYERS;
      const oldText = JSON.stringify(settings);
      await fs.writeFile(file, oldText);

      const visitor = site.visitor();
      const units = await visitor('GET', '/api/units');
      const layers = await visitor('GET', '/api/layers');
      assertCorrected(units, layers);
      // Every page works out the same.
      assert.deepEqual(await site.admin.reopen()('GET', '/api/units'), units);
      // Reading writes nothing.
      assert.equal(await fs.readFile(file, 'utf8'), oldText);

      // The next save of the settings file carries the corrected colours.
      await site.admin.reopen()('PUT', '/api/settings', { siteName: 'לוח' });
      const saved = JSON.parse(await fs.readFile(file, 'utf8'));
      assertCorrected(saved.units, saved.layers);
    } finally {
      await site.close();
    }
  });

  test('an old backup is corrected the same way, and on restore', async () => {
    const backup = { ...emptyData(), units: OLD_UNITS, layers: OLD_LAYERS };
    const decoded = decode(JSON.stringify(backup));
    assertCorrected(decoded.units, decoded.layers);

    const site = await folderSite();
    try {
      const name = 'calendar-backup-2026-01-01.txt';
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(backup));
      await site.admin('POST', `/api/backups/${encodeURIComponent(name)}/restore`);
      const fresh = site.admin.reopen();
      assertCorrected(await fresh('GET', '/api/units'), await fresh('GET', '/api/layers'));
      const saved = JSON.parse(await fs.readFile(path.join(site.dataDir!, SETTINGS_FILE), 'utf8'));
      assertCorrected(saved.units, saved.layers);
    } finally {
      await site.close();
    }
  });

  test('more top units than colours: each keeps its colour when saved without choosing another, also by an approved request', async () => {
    const site = await folderSite();
    try {
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      // Nine top units, all red, and one whose unit above is missing (a top unit too).
      settings.units = [
        ...Array.from({ length: 9 }, (_, i) => ({ id: `U-T${i}`, name: `עליונה ${i}`, parentId: '', color: '#cf222e', order: i, icon: '' })),
        { id: 'U-LOST', name: 'אבודה', parentId: 'U-GONE', color: '#cf222e', order: 9, icon: '' },
      ];
      await fs.writeFile(file, JSON.stringify(settings));
      const admin = site.admin.reopen();
      const before = await admin('GET', '/api/units');
      const colorOf = (units: any[], id: string) => units.find((u: any) => u.id === id).color;
      assert.ok(FAMILIES.every((entry) => before.some((u: any) => u.color === entry.color)), 'every family colour is in use');
      assert.ok(FAMILIES.some((entry) => entry.color === colorOf(before, 'U-LOST')), 'a unit whose unit above is missing is a top unit');

      // Renamed, reordered: kept, though nothing is free and some share a colour.
      assert.equal((await admin('PUT', '/api/units/U-T0', { name: 'ראשונה' })).color, colorOf(before, 'U-T0'));
      assert.equal((await admin('PUT', '/api/units/U-T8', { name: 'אחרונה', order: 20 })).color, colorOf(before, 'U-T8'));
      // Choosing another colour is still blocked.
      const another = FAMILIES.find((entry) => entry.color !== colorOf(before, 'U-T8'))!.color;
      await assert.rejects(admin('PUT', '/api/units/U-T8', { color: another }), refusedWith(400, NO_FREE_COLOR));

      // An editor of a top unit asks for an icon only: approved, the colour stays.
      await admin('POST', '/api/users', { username: 'chief', fullName: 'ראש', password: PASSWORD, role: EDITOR, unitId: 'U-T8' });
      const chief = site.visitor();
      await chief.login('chief');
      const icon = `data:image/png;base64,${Buffer.from('picture').toString('base64')}`;
      const request = await chief('POST', '/api/requests', { subject: 'מסגרת', note: '', action: 'עדכון', targetId: 'U-T8', changes: { icon } });
      await admin('POST', `/api/requests/${request.id}/approve`);
      const after = await admin('GET', '/api/units');
      assert.equal(after.find((u: any) => u.id === 'U-T8').icon, icon);
      assert.equal(colorOf(after, 'U-T8'), colorOf(before, 'U-T8'));

      // Layers too: every colour taken by top units and layers, a layer still saves with its own.
      const layers = [];
      for (const entry of PALETTE.filter((candidate) => !candidate.shades.length)) {
        layers.push(await admin('POST', '/api/layers', { name: entry.name, color: entry.color, kind: 'מופעים' }));
      }
      assert.equal((await admin('PUT', `/api/layers/${layers[0].id}`, { name: 'שם אחר' })).color, layers[0].color);
    } finally {
      await site.close();
    }
  });

  test('the correction keeps whatever already follows the rules, and gives the same result again', () => {
    const units = [
      unit('U-TOP', '', PURPLE.color),
      unit('U-A', 'U-TOP', PURPLE.shades[4], { shade: 4 }),
      // Two with the same shade (two saves at once): the first in display order keeps it.
      unit('U-B', 'U-TOP', PURPLE.shades[2], { shade: 2, order: 1 }),
      unit('U-C', 'U-TOP', PURPLE.shades[2], { shade: 2, order: 2 }),
      // Without a shade, but already one of a family's shades (of another family, after a change): its place is kept.
      unit('U-D', 'U-TOP', RED.shades[7], { order: 3 }),
    ];
    const layers = [layer('L-1', GREY.color)];
    const once = applyPalette(units, layers);
    assert.equal(once.units[0], units[0], 'unchanged objects are left as they are');
    assert.equal(once.layers[0], layers[0]);
    assert.deepEqual(once.units.map((u) => u.shade), [undefined, 4, 2, 0, 7]);
    assert.deepEqual(once.units.slice(1).map((u) => u.color), [PURPLE.shades[4], PURPLE.shades[2], PURPLE.shades[0], PURPLE.shades[7]]);
    assert.deepEqual(applyPalette(once.units, once.layers), once);
  });
});
