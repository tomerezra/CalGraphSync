// SharePoint version only, "תעסוקה": (A) the "פו״ש" view of the occupancy graph - each stay lit green
// (the placed מסגרת is the space's responsible one or beneath it), orange (the same group) or red (the
// rest) - and its "רגיל | פו״ש" switch; (B) the order of the spaces, set by an administrator in the
// "מרחבים" tab and kept in the settings file (old spaces without it keep the file's order); (C) the
// new-stay bubble stays where it opened while a date or a length is chosen in it.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import { decodeSettings } from '../client/src/files/dataDecode.ts';
import { SETTINGS_FILE } from '../client/src/files/database.ts';
import { newStayAnchor, plusSpots } from '../client/src/occupancyGraph.ts';
import { holidaysKey, poshKey, readPosh, readShowHolidays } from '../client/src/occupancyPrefs.ts';
import {
  movedIds, orderedSpaces, POSH_COLORS, POSH_LABEL, POSH_TEXT, poshLight, poshLightsOf, reorderSpaces,
} from '../client/src/occupancyRules.ts';
import { contrastRatio } from '../client/src/palette.ts';
import type { Space, Stay, Unit } from '../client/src/types.ts';
import { library, withMissedCheck } from './retry-helpers.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { readComponent } from './source.ts';

const flat = (text: string) => text.replace(/\s+/g, ' ');
/** A file of client/src (a screen split over several files: all of them, see PARTS), on one line. */
const read = async (file: string) => flat(readComponent(file));

const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true });
/** T1 > A > A1 > A1x, T1 > S (A's sibling); T2 > B; a loop L1 <-> L2 with L3 under L2. */
const UNITS: Unit[] = [
  unit('T1'), unit('A', 'T1'), unit('A1', 'A'), unit('A1x', 'A1'), unit('S', 'T1'), unit('T2'), unit('B', 'T2'),
  unit('L1', 'L2'), unit('L2', 'L1'), unit('L3', 'L2'),
];
const space = (id: string, extra: Partial<Space> = {}): Space => ({ id, name: id, unitId: 'A', classification: 'ציבורי', active: true, ...extra });

describe('"פו״ש": the light of a stay (pure, SharePoint version)', () => {
  test('green: the responsible מסגרת itself, a child, a grandchild', () => {
    assert.deepEqual(['A', 'A1', 'A1x'].map((id) => poshLight(UNITS, 'A', id)), ['green', 'green', 'green']);
  });

  test('orange: the same group but not beneath the responsible one - a sibling, the one above, the top', () => {
    assert.deepEqual(['S', 'T1'].map((id) => poshLight(UNITS, 'A', id)), ['orange', 'orange']);
    // A responsible מסגרת low in the tree: its parent and its parent's sibling are the group too.
    assert.deepEqual(['A', 'S'].map((id) => poshLight(UNITS, 'A1', id)), ['orange', 'orange']);
  });

  test('red: another group, whatever the classification; a מסגרת that is gone; a space whose responsible one is gone', () => {
    assert.equal(poshLight(UNITS, 'A', 'B'), 'red');
    assert.equal(poshLight(UNITS, 'T2', 'A1'), 'red');
    assert.equal(poshLight(UNITS, 'A', 'gone'), 'red');
    assert.equal(poshLight(UNITS, 'gone', 'A'), 'red');
    assert.equal(poshLight(UNITS, '', 'A'), 'red');
    assert.equal(poshLight(UNITS, 'gone', 'gone'), 'red');
  });

  test('a top מסגרת responsible for a space: everything under it is green, the other tree red', () => {
    assert.deepEqual(['T1', 'A', 'A1x', 'S', 'B'].map((id) => poshLight(UNITS, 'T1', id)), ['green', 'green', 'green', 'green', 'red']);
  });

  test('a loop of parents ends: its members are one group, and a child of the loop is beneath them', () => {
    assert.equal(poshLight(UNITS, 'L3', 'L1'), 'orange');
    assert.equal(poshLight(UNITS, 'L1', 'L3'), 'green');
    assert.equal(poshLight(UNITS, 'L1', 'A'), 'red');
  });

  test('poshLightsOf answers as poshLight, from one list of מסגרות', () => {
    const lightOf = poshLightsOf(UNITS);
    for (const owner of ['T1', 'A', 'A1', 'T2', 'L3', 'gone']) {
      for (const placed of ['T1', 'A', 'A1', 'A1x', 'S', 'B', 'L1', 'gone']) assert.equal(lightOf(owner, placed), poshLight(UNITS, owner, placed));
    }
  });

  test('the colours and words of the approved canvas, and dark text readable on each', () => {
    assert.deepEqual(POSH_COLORS, { green: '#4ac26b', orange: '#f0b43a', red: '#f47067' });
    assert.deepEqual(POSH_LABEL, { green: 'ירוק – במרחב שלה', orange: 'כתום – במרחב של הקבוצה', red: 'אדום – מחוץ לקבוצה' });
    for (const color of Object.values(POSH_COLORS)) assert.ok(contrastRatio(POSH_TEXT, color) >= 4.5, color);
  });

  test('the switch and "הצגת חגים" are read per user from this browser ("רגיל" and holidays shown unless chosen otherwise)', () => {
    const stored = new Map<string, string>();
    let blocked = false;
    const storage = {
      getItem: (key: string) => {
        if (blocked) throw new Error('SecurityError');
        return stored.get(key) ?? null;
      },
    };
    const saved = Object.getOwnPropertyDescriptor(globalThis, 'localStorage');
    Object.defineProperty(globalThis, 'localStorage', { value: storage, configurable: true });
    try {
      assert.equal(readPosh('U1'), false);
      assert.equal(readShowHolidays('U1'), true);
      stored.set(poshKey('U1'), '1');
      stored.set(holidaysKey('U1'), '0');
      assert.equal(readPosh('U1'), true);
      assert.equal(readShowHolidays('U1'), false);
      // Another user, and a guest, keep their own choice.
      assert.equal(readPosh('U2'), false);
      assert.equal(readShowHolidays(undefined), true);
      assert.equal(poshKey(undefined), 'occupancy-posh:guest');
      assert.equal(poshKey('U1'), 'occupancy-posh:U1');
      assert.equal(holidaysKey('U1'), 'occupancy-holidays:U1');
      stored.set(poshKey(undefined), '1');
      assert.equal(readPosh(undefined), true);
      // Storage that cannot be read: the defaults.
      blocked = true;
      assert.equal(readPosh('U1'), false);
      assert.equal(readShowHolidays('U1'), true);
    } finally {
      if (saved) Object.defineProperty(globalThis, 'localStorage', saved);
      else delete (globalThis as { localStorage?: unknown }).localStorage;
    }
  });

  test('the graph: the switch next to "הצגת חגים", kept in the browser, the legend and the hover line in "פו״ש" only', async () => {
    const source = await read('OccupancyGraph.tsx');
    assert.match(source, /aria-label="צבעי הגרף"> <button type="button" aria-pressed=\{!posh\} onClick=\{\(\) => choosePosh\(false\)\}>רגיל<\/button>/);
    assert.ok(source.indexOf('className="segmented posh-seg"') < source.indexOf('className="segmented hol-toggle"'));
    assert.ok(source.indexOf('className="yt-tools"') < source.indexOf('className="segmented posh-seg"'));
    // Kept in the browser, per user: see "the switch and "הצגת חגים" are read per user from this browser" below.
    assert.match(source, /\{posh && \( <div className="posh-legend"> <b>פו״ש:<\/b>/);
    assert.match(source, /\{POSH_LABEL\[spaceLight\(stay\)\]\} · אחראית: /);
    // A deleted responsible מסגרת shows the shared placeholder, not an empty name.
    assert.match(source, /· אחראית: \{units\.find\(\(unit\) => unit\.id === spaceById\.get\(stay\.spaceId\)\?\.unitId\)\?\.name \?\? DELETED_UNIT\}/);
    assert.match(source, /import \{ DELETED_UNIT \} from '\.\/orphans';/);
    assert.match(source, /const color = posh \? POSH_COLORS\[spaceLight\(stay\)\] : colorOf\(stay\.unitId\);/);
    assert.match(source, /color: posh \? POSH_TEXT : textColorOn\(color\)/);
    // The switch is not behind a login: guests use it too.
    const tools = source.slice(source.indexOf('className="yt-tools"'), source.indexOf('className="segmented hol-toggle"'));
    assert.doesNotMatch(tools, /user &&|admin &&|editable &&/);
    const css = flat(await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8'));
    assert.match(css, /\.occ-view\.is-posh \.occ-row\.tint-c \.yt-track \{ background-color: transparent; \}/);
    // The neutral label comes before the red "no-room" label, which wins over it.
    assert.ok(css.indexOf('.occ-view.is-posh:not(.is-draft) .occ-row .yt-label') < css.indexOf('.yt.occ-view .yt-scroll .occ-row.no-room .yt-label'));
  });
});

describe('the order of the spaces (pure, SharePoint version)', () => {
  test('without an order (old data) the file\'s order is kept; ordered ones first, then the rest in the file\'s order', () => {
    const old = [space('c'), space('a'), space('b')];
    assert.deepEqual(orderedSpaces(old).map((one) => one.id), ['c', 'a', 'b']);
    const mixed = [space('new1'), space('x', { order: 2 }), space('y', { order: 1 }), space('new2')];
    assert.deepEqual(orderedSpaces(mixed).map((one) => one.id), ['y', 'x', 'new1', 'new2']);
  });

  test('reordering: the ids given first (unknown and repeated ones skipped), the rest after; numbered 1..n; the same again changes nothing', () => {
    const spaces = [space('a'), space('b'), space('c'), space('d')];
    const once = reorderSpaces(spaces, ['c', 'zz', 'a', 'c']);
    assert.deepEqual(once.map((one) => [one.id, one.order]), [['c', 1], ['a', 2], ['b', 3], ['d', 4]]);
    assert.deepEqual(reorderSpaces(once, ['c', 'zz', 'a', 'c']), once);
    // Nothing else of a space changes.
    assert.deepEqual(once.find((one) => one.id === 'a'), { ...spaces[0], order: 2 });
  });

  test('a drag: before or after the row dropped on; on itself nothing moves', () => {
    const ids = ['a', 'b', 'c', 'd'];
    assert.deepEqual(movedIds(ids, 'd', 'b', false), ['a', 'd', 'b', 'c']);
    assert.deepEqual(movedIds(ids, 'a', 'c', true), ['b', 'c', 'a', 'd']);
    assert.deepEqual(movedIds(ids, 'b', 'b', true), ids);
    assert.deepEqual(movedIds(ids, 'gone', 'b', true), ids);
  });

  test('read from the file: a number is kept, anything else dropped (and old spaces have none)', () => {
    const file = { users: [], eventFiles: [], spaces: [{ id: 'a', name: 'a', unitId: 'U', order: 3 }, { id: 'b', name: 'b', unitId: 'U', order: '1' }, { id: 'c', name: 'c', unitId: 'U' }] };
    const spaces = decodeSettings(JSON.stringify(file)).spaces!;
    assert.deepEqual(spaces.map((one) => one.order), [3, undefined, undefined]);
    assert.ok(!('order' in spaces[2]));
  });

  test('the "מרחבים" tab: a handle ⋮⋮ on each row (drag, or the arrow keys) and the hint', async () => {
    const source = await read('SpacesTab.tsx');
    // The hint shows the handle's own six dots (the same SVG), not the text glyphs ⋮⋮ that render with a gap.
    assert.match(source, /גוררים שורה בידית\{' '\}\s*<span className="hint-grip" aria-hidden="true">\{GRIP\}<\/span> כדי לקבוע את סדר השורות בגרף\./);
    assert.doesNotMatch(source, /בידית ⋮/);
    // The help text shows the same six dots, imported from the tab.
    const help = await read('HelpDialog.tsx');
    assert.match(help, /import \{ GRIP \} from '\.\/SpacesTab';/);
    assert.match(help, /גוררים שורה בידית\{' '\}\s*<span className="hint-grip" aria-hidden="true">\{GRIP\}<\/span> שבתחילתה/);
    assert.doesNotMatch(help, /בידית ⋮/);
    assert.match(source, /title="גרירה לשינוי הסדר"/);
    assert.match(source, /e\.key === 'ArrowUp' \? -1 : e\.key === 'ArrowDown' \? 1 : 0/);
    assert.match(source, /draggable=\{grabbed === space\.id\}/);
    assert.match(source, /await orderSpaces\(ids\)/);
  });
});

describe('the order of the spaces on the site (SharePoint version)', () => {
  let site: Site;
  let adminApi: Api;
  let editor: Api;
  before(async () => {
    site = await folderSite();
    adminApi = site.admin;
    const top = await adminApi('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
    await adminApi('POST', '/api/users', { username: 'editor1', fullName: 'editor1', password: PASSWORD, role: EDITOR, unitId: top.id });
    editor = site.visitor();
    await editor.login('editor1');
    for (const name of ['צפון', 'דרום', 'מרכז']) await adminApi('POST', '/api/spaces', { name, unitId: top.id });
  });
  after(() => site.close());
  const names = async (api: Api) => (await api('GET', '/api/spaces')).map((one: Space) => one.name);

  test('spaces from before the order (no field) come in the file\'s order', async () => {
    const file = JSON.parse(await fs.readFile(path.join(site.dataDir!, SETTINGS_FILE), 'utf8'));
    assert.ok(file.spaces.every((one: Space) => !('order' in one)));
    assert.deepEqual(await names(site.visitor()), ['צפון', 'דרום', 'מרכז']);
  });

  test('an administrator reorders; everyone (a guest too) gets the new order; an editor and a guest may not reorder', async () => {
    const ids = (await adminApi.reopen()('GET', '/api/spaces')).map((one: Space) => one.id);
    await assert.rejects(editor.reopen()('PUT', '/api/spaces/order', { ids: [...ids].reverse() }), refused(403));
    await assert.rejects(site.visitor()('PUT', '/api/spaces/order', { ids: [...ids].reverse() }), refused(401));
    await assert.rejects(adminApi.reopen()('PUT', '/api/spaces/order', { ids: 'x' }), refused(400));
    const saved = await adminApi.reopen()('PUT', '/api/spaces/order', { ids: [ids[2], ids[0], ids[1]] });
    assert.deepEqual(saved.map((one: Space) => [one.name, one.order]), [['מרכז', 1], ['צפון', 2], ['דרום', 3]]);
    assert.deepEqual(await names(site.visitor()), ['מרכז', 'צפון', 'דרום']);
    assert.deepEqual(await names(editor.reopen()), ['מרכז', 'צפון', 'דרום']);
  });

  test('editing a space keeps its place; a new space goes last', async () => {
    const [first] = await adminApi.reopen()('GET', '/api/spaces');
    await adminApi.reopen()('PUT', `/api/spaces/${first.id}`, { name: 'מרכז חדש', active: false });
    const added = await adminApi.reopen()('POST', '/api/spaces', { name: 'מערב', unitId: first.unitId });
    assert.equal(added.order, undefined);
    assert.deepEqual(await names(site.visitor()), ['מרכז חדש', 'צפון', 'דרום', 'מערב']);
    // Reordering again numbers every space, the new one too.
    const ids = (await adminApi.reopen()('GET', '/api/spaces')).map((one: Space) => one.id);
    const saved = await adminApi.reopen()('PUT', '/api/spaces/order', { ids: [ids[3], ids[0]] });
    assert.deepEqual(saved.map((one: Space) => [one.name, one.order]), [['מערב', 1], ['מרכז חדש', 2], ['צפון', 3], ['דרום', 4]]);
  });
});

describe('the order of the spaces: a save made again after a missed read-back (SharePoint version)', () => {
  test('the order is saved once, as given - no space doubled or lost', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      for (const name of ['א', 'ב', 'ג']) await adminApi('POST', '/api/spaces', { name, unitId: 'U-ROOT' });
      const ids = (await adminApi('GET', '/api/spaces')).map((one: Space) => one.id);
      await withMissedCheck(adminApi, () => adminApi('PUT', '/api/spaces/order', { ids: [ids[1], ids[2], ids[0]] }));
      const after = await adminApi('GET', '/api/spaces');
      assert.deepEqual(after.map((one: Space) => [one.name, one.order]), [['ב', 1], ['ג', 2], ['א', 3]]);
    } finally {
      await lib.close();
    }
  });
});

describe('the new-stay bubble stays where it opened (SharePoint version)', () => {
  const stay = (id: string, start: string, end: string): Stay =>
    ({ id, plan: 'A', spaceId: 'n', unitId: 'A', start, end, version: 1, updatedAt: '', updatedBy: '' });
  const FROM = '2031-01-01';
  const TO = '2031-12-31';

  test('the day it stands at: the year\'s first day for "+ שיבוץ ראשון", the day after the previous stay for "+"', () => {
    assert.equal(newStayAnchor(plusSpots([])[0], FROM, TO), FROM);
    const row = [stay('a', '2031-02-01', '2031-03-31'), stay('b', '2031-06-01', '2031-07-31')];
    // In a gap, and at the end of the row.
    assert.deepEqual(plusSpots(row).map((spot) => newStayAnchor(spot, FROM, TO)), ['2031-04-01', '2031-08-01']);
    // Kept inside the year on screen.
    assert.equal(newStayAnchor({ prev: stay('c', '2030-11-01', '2030-11-30'), next: null }, FROM, TO), FROM);
    assert.equal(newStayAnchor({ prev: stay('d', '2031-12-01', '2031-12-31'), next: null }, FROM, TO), TO);
  });

  test('the graph places a new-stay bubble by that day only (not by the date or the end chosen), and keeps its side', async () => {
    const source = await read('OccupancyGraph.tsx');
    assert.match(source, /if \(bubble\.kind === 'new'\) return \{ spaceId: bubble\.spaceId, start: bubble\.anchor, end: bubble\.anchor \};/);
    assert.match(source, /anchor: newStayAnchor\(spot, from, to\), opened: openedCount\.current/);
    assert.match(source, /const kept = newSide\.current\?\.opened === bubble\.opened \? newSide\.current\.above : null;/);
    // Choosing in it keeps the anchor (the update spreads the bubble as it was).
    assert.match(source, /const update = \(changes: Partial<typeof b>\) => setBubble\(\{ \.\.\.b, \.\.\.changes \}\);/);
  });
});
