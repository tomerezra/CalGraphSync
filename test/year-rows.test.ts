// The yearly graph's rows (SharePoint version only): the rows each user freezes at the top (kept in
// the browser), the week row in every view and its marked week, and the retired site setting
// "קיבוע המסגרות העליונות". The logic is in client/src/timelineRows.ts.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { SETTINGS_FILE } from '../client/src/files/database.ts';
import { chartUnits } from '../client/src/timelineLabels.ts';
import {
  cellBoundaries, monthCells, periodWeeks, readPins, rowOfUnits, splitPinned, togglePin, toggleWeekMark, weekLabel,
} from '../client/src/timelineRows.ts';
import type { Unit } from '../client/src/types.ts';
import { folderSite } from './sites.ts';

const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#1f6feb', order: 1, icon: '' });
const noFilter = { units: [], hideUnits: [], unitsExact: false };

/** A stand-in for localStorage; `broken` makes every call throw (storage blocked). */
function memoryStorage(broken = false) {
  const memory = new Map<string, string>();
  const storage = {
    memory,
    getItem: (key: string) => {
      if (broken) throw new Error('blocked');
      return memory.get(key) ?? null;
    },
    setItem: (key: string, value: string) => {
      if (broken) throw new Error('blocked');
      memory.set(key, value);
    },
  };
  return storage;
}

describe('yearly graph: frozen rows kept in the browser', () => {
  test('nothing is frozen until the user chooses; a choice is kept per user, visitors share one', () => {
    const storage = memoryStorage();
    const get = () => storage;
    assert.deepEqual([...readPins('USR-1', get)], []);
    const pins = togglePin('USR-1', new Set(), 'U-OPS', get);
    assert.deepEqual([...pins], ['U-OPS']);
    assert.deepEqual([...readPins('USR-1', get)], ['U-OPS']);
    // Another user, and a visitor who is not logged in, have their own choice.
    assert.deepEqual([...readPins('USR-2', get)], []);
    assert.deepEqual([...readPins(null, get)], []);
    const visitor = togglePin(undefined, new Set(), 'L-HOLIDAYS', get);
    assert.deepEqual([...readPins(null, get)], ['L-HOLIDAYS']);
    // The same row again lets it scroll.
    assert.deepEqual([...togglePin(null, visitor, 'L-HOLIDAYS', get)], []);
    assert.deepEqual([...readPins(null, get)], []);
  });

  test('the stored choice is read again before writing, so another tab is not overwritten', () => {
    const storage = memoryStorage();
    const get = () => storage;
    const stale = togglePin('USR-1', new Set(), 'U-A', get);
    // Another tab freezes U-B meanwhile.
    togglePin('USR-1', readPins('USR-1', get), 'U-B', get);
    const next = togglePin('USR-1', stale, 'U-C', get);
    assert.deepEqual([...next].sort(), ['U-A', 'U-B', 'U-C']);
  });

  test('unreadable or blocked storage freezes nothing, and a choice still holds on the page', () => {
    for (const text of ['not json', '{"a":1}', '"U-A"', '[1, null, "", "U-A"]']) {
      const storage = memoryStorage();
      storage.memory.set('calgraphsync-year-pins-USR-1', text);
      assert.deepEqual([...readPins('USR-1', () => storage)], text.startsWith('[') ? ['U-A'] : []);
    }
    const blocked = memoryStorage(true);
    assert.deepEqual([...readPins('USR-1', () => blocked)], []);
    assert.deepEqual([...togglePin('USR-1', new Set(['U-A']), 'U-B', () => blocked)].sort(), ['U-A', 'U-B']);
    // No storage at all.
    assert.deepEqual([...readPins('USR-1', () => { throw new Error('no localStorage'); })], []);
  });
});

describe('yearly graph: frozen rows and the rest', () => {
  const units = [unit('TOP'), unit('OPS', 'TOP'), unit('TEAM', 'OPS'), unit('HR', 'TOP'), unit('PAY', 'HR')];

  /** The unit rows drawn, in tree order, with some units collapsed (as YearTimeline draws them). */
  const drawnRows = (collapsed: string[]) => {
    const { tree, shown } = chartUnits(units, noFilter);
    const rowOf = rowOfUnits(tree, shown, new Set(collapsed));
    return tree.filter(({ unit: u }) => shown.has(u.id) && rowOf.get(u.id) === u.id).map(({ unit: u, depth }) => ({ id: u.id, depth }));
  };

  test('frozen rows keep the tree order and their indentation; ids with no row are ignored', () => {
    const { pinned, rest } = splitPinned(drawnRows([]), new Set(['PAY', 'OPS', 'GONE', 'L-OLD']), (r) => r.id);
    // Tree order (siblings by name): TOP, HR, PAY, OPS, TEAM.
    assert.deepEqual(pinned, [{ id: 'PAY', depth: 2 }, { id: 'OPS', depth: 1 }]);
    assert.deepEqual(rest.map((r) => r.id), ['TOP', 'HR', 'TEAM']);
    // Nothing chosen: nothing frozen.
    assert.deepEqual(splitPinned(drawnRows([]), new Set(), (r) => r.id).pinned, []);
  });

  test('a frozen unit beneath a collapsed one has no row until it is expanded', () => {
    const pins = new Set(['TEAM', 'HR']);
    const collapsed = splitPinned(drawnRows(['OPS']), pins, (r) => r.id);
    assert.deepEqual(collapsed.pinned.map((r) => r.id), ['HR']);
    assert.deepEqual(collapsed.rest.map((r) => r.id), ['TOP', 'PAY', 'OPS']);
    // A collapsed unit high up hides everything beneath it.
    assert.deepEqual(splitPinned(drawnRows(['TOP']), pins, (r) => r.id).pinned, []);
    const expanded = splitPinned(drawnRows([]), pins, (r) => r.id);
    assert.deepEqual(expanded.pinned.map((r) => r.id), ['HR', 'TEAM']);
  });

  test('layers are split the same way, and stay above the units', () => {
    const layers = [{ id: 'L-HOLIDAYS' }, { id: 'L-EXTERNAL' }];
    const pins = new Set(['L-EXTERNAL', 'OPS']);
    const pinnedRows = [...splitPinned(layers, pins, (l) => l.id).pinned, ...splitPinned(drawnRows([]), pins, (r) => r.id).pinned];
    assert.deepEqual(pinnedRows.map((r) => r.id), ['L-EXTERNAL', 'OPS']);
  });
});

describe('yearly graph: the week row', () => {
  test('in the year view every week has a cell; only odd weeks show their number, cut weeks none', () => {
    const weeks = periodWeeks('2027-01-01', '2027-12-31');
    assert.equal(weeks.reduce((sum, week) => sum + week.days, 0), 365);
    // 1.1.2027 is a Friday: the first week is cut to two days, and keyed by its Sunday.
    assert.deepEqual(weeks[0], { sunday: '2026-12-27', start: '2027-01-01', days: 2, number: 1 });
    assert.deepEqual(weeks[1], { sunday: '2027-01-03', start: '2027-01-03', days: 7, number: 2 });
    assert.equal(weeks.length, 53);
    assert.deepEqual(weeks.slice(0, 4).map((week) => weekLabel(week, 'year')), ['', '', '3', '']);
    assert.deepEqual(weeks.slice(0, 4).map((week) => weekLabel(week, 'quarter')), ['', '2', '3', '4']);
    assert.deepEqual(weeks.slice(0, 2).map((week) => weekLabel(week, 'month')), ['1', '2']);
  });

  test('a click marks a week; the same week again unmarks it; another week moves the mark', () => {
    assert.equal(toggleWeekMark(null, '2027-01-03'), '2027-01-03');
    assert.equal(toggleWeekMark('2027-01-03', '2027-01-03'), null);
    assert.equal(toggleWeekMark('2027-01-03', '2027-01-10'), '2027-01-10');
  });
});

describe('the retired site setting "קיבוע המסגרות העליונות"', () => {
  test('a settings file that still has it loads, drops it quietly, and saves without it', async () => {
    const site = await folderSite();
    try {
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const content = JSON.parse(await fs.readFile(file, 'utf8'));
      content.settings = { pinTopUnits: true, siteName: 'לוח המטה', siteLogo: '' };
      await fs.writeFile(file, JSON.stringify(content));

      const admin = site.admin.reopen();
      assert.deepEqual(await site.visitor()('GET', '/api/settings'), { siteName: 'לוח המטה', siteLogo: '' });
      // Asking to set it changes nothing; the next save of the settings leaves it out of the file.
      assert.deepEqual(await admin('PUT', '/api/settings', { pinTopUnits: false }), { siteName: 'לוח המטה', siteLogo: '' });
      assert.deepEqual(await admin('PUT', '/api/settings', { siteName: 'לוח האגף' }), { siteName: 'לוח האגף', siteLogo: '' });
      const saved = JSON.parse(await fs.readFile(file, 'utf8'));
      // (Written without the colour-model marker, the file is moved to the colour table on that save too.)
      assert.deepEqual(saved.settings, { siteName: 'לוח האגף', siteLogo: '', colorModel: 2 });
      // The rest of the site works as before.
      assert.ok((await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' })).id);
    } finally {
      await site.close();
    }
  });
});

// SharePoint version only (code scan finding 14, 2.12): the month header and its lines, shared by the
// yearly graph and the occupancy graph (TimelineNav.tsx draws them; timelineRows.ts works them out).
describe('the month header and its lines, shared by the two graphs', () => {
  test('a year: twelve months by their Hebrew names and lengths, February of a leap year too', () => {
    const months = monthCells(2028, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    assert.deepEqual(months.map((cell) => cell.label), ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר']);
    assert.deepEqual(months.map((cell) => cell.days), [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]);
    assert.equal(monthCells(2027, [2])[0].days, 28);
    // A quarter: its three months only.
    assert.deepEqual(monthCells(2027, [10, 11, 12]).map((cell) => [cell.label, cell.days]), [['אוקטובר', 31], ['נובמבר', 30], ['דצמבר', 31]]);
  });

  test('a line between each two cells, none after the last; one cell has none', () => {
    const year = cellBoundaries(monthCells(2027, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]));
    assert.equal(year.length, 11);
    assert.deepEqual(year.slice(0, 3), [31, 59, 90]);
    assert.equal(year[10], 334);
    assert.deepEqual(cellBoundaries([{ days: 1 }, { days: 1 }, { days: 1 }]), [1, 2]);
    assert.deepEqual(cellBoundaries([{ days: 30 }]), []);
    assert.deepEqual(cellBoundaries([]), []);
  });
});
