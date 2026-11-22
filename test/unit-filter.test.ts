// The מסגרת filter by group (SharePoint version): `hideUnits` hides a מסגרת with everything beneath
// it (מסגרות added later too), `hideOwn` only a מסגרת's own events (the "(עצמה)" rows). The lists'
// usual form (client/src/unitFilter.ts), the panel's ticks and counts (client/src/filterTree.ts),
// old links and saved defaults with "exact" or chosen מסגרות, the yearly graph and the print header.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { cleanDefaultFilter, filtersAtSignIn, hidesAnything, toDefaultFilter, type FilterChoices } from '../client/src/defaultFilter.ts';
import { activeFilterCount, filterParams, type Filters, NO_FILTERS, readUrl } from '../client/src/filters.ts';
import { ownState, setAllUnits, stateOf, subtreeIds, subtreeState, toggleOwn, toggleSubtree, unitCounts } from '../client/src/filterTree.ts';
import { describeFilters, filterLine } from '../client/src/printHeader.ts';
import { chartUnits } from '../client/src/timelineLabels.ts';
import type { Unit } from '../client/src/types.ts';
import { normalizeUnitFilter, ownHiddenUnits } from '../client/src/unitFilter.ts';
import { DELETED_UNIT } from '../client/src/orphans.ts';
import { folderSite } from './sites.ts';

const unit = (id: string, parentId = '', order = 0): Unit => ({ id, name: `שם ${id}`, parentId, color: '#1f6feb', order, icon: '' }) as Unit;
// Two groups: A (A1 with A1a and A1b, A2) and B (no children). Tree order: A, A1, A1a, A1b, A2, B.
const UNITS = [unit('A', '', 1), unit('A1', 'A', 1), unit('A1a', 'A1', 1), unit('A1b', 'A1', 2), unit('A2', 'A', 2), unit('B', '', 2)];
const none = { hideUnits: [] as string[], hideOwn: [] as string[] };
const hidden = (filter: Parameters<typeof ownHiddenUnits>[1]) => [...ownHiddenUnits(UNITS, filter)].sort();

/** The address bar read as the site reads it; `fileOnly` false is the server version. */
function readLink(search: string, fileOnly = true) {
  (globalThis as any).window = { location: { search } };
  try {
    return readUrl(fileOnly).filters;
  } finally {
    delete (globalThis as any).window;
  }
}

describe('the מסגרת filter: the usual form (pure)', () => {
  test('hideUnits takes everything beneath along; hideOwn only the מסגרת itself', () => {
    assert.deepEqual(hidden({ ...none, hideUnits: ['A1'] }), ['A1', 'A1a', 'A1b']);
    assert.deepEqual(hidden({ ...none, hideOwn: ['A1'] }), ['A1']);
    assert.deepEqual(hidden({ hideUnits: ['A2'], hideOwn: ['A'] }), ['A', 'A2']);
  });

  test('(a) a מסגרת hidden with everything beneath it is kept as one cascading entry', () => {
    assert.deepEqual(normalizeUnitFilter(UNITS, { hideUnits: ['A1a', 'A1b'], hideOwn: ['A1'] }), { hideUnits: ['A1'], hideOwn: [] });
    // Up to the whole group, which then also hides מסגרות added there later.
    assert.deepEqual(normalizeUnitFilter(UNITS, { hideUnits: ['A1', 'A2'], hideOwn: ['A'] }), { hideUnits: ['A'], hideOwn: [] });
    // Not while something beneath is shown.
    assert.deepEqual(normalizeUnitFilter(UNITS, { hideUnits: ['A1a'], hideOwn: ['A1'] }), { hideUnits: ['A1a'], hideOwn: ['A1'] });
  });

  test('(b) a מסגרת with nothing beneath it in hideOwn moves to hideUnits', () => {
    assert.deepEqual(normalizeUnitFilter(UNITS, { hideUnits: [], hideOwn: ['A1a', 'B'] }), { hideUnits: ['A1a', 'B'], hideOwn: [] });
  });

  test('(c) showing a row inside a fully hidden subtree opens it up row by row', () => {
    const shown = toggleOwn(UNITS, { hideUnits: ['A'], hideOwn: [] }, 'A1a');
    assert.deepEqual(shown, { hideUnits: ['A1b', 'A2'], hideOwn: ['A', 'A1'] });
    assert.deepEqual(hidden(shown), ['A', 'A1', 'A1b', 'A2']);
    // And back: hidden again, the group is one entry again.
    assert.deepEqual(toggleOwn(UNITS, shown, 'A1a'), { hideUnits: ['A'], hideOwn: [] });
  });

  test('ids of מסגרות that no longer exist are dropped; the same form twice is the same', () => {
    const once = normalizeUnitFilter(UNITS, { hideUnits: ['GONE', 'A2'], hideOwn: ['GONE2', 'A'] });
    assert.deepEqual(once, { hideUnits: ['A2'], hideOwn: ['A'] });
    assert.deepEqual(normalizeUnitFilter(UNITS, once), once);
  });
});

describe('the מסגרת filter: ticks and counts of the panel (pure)', () => {
  test('a row, a subtree and a group: on, off or mixed', () => {
    assert.deepEqual(subtreeIds(UNITS, 'A1'), ['A1', 'A1a', 'A1b']);
    assert.deepEqual(subtreeIds(UNITS, 'GONE'), []);
    const filter = { hideUnits: ['A1b'], hideOwn: ['A'] };
    assert.equal(subtreeState(UNITS, filter, 'A'), 'mixed');
    assert.equal(subtreeState(UNITS, filter, 'A1'), 'mixed');
    assert.equal(subtreeState(UNITS, filter, 'A2'), 'on');
    assert.equal(subtreeState(UNITS, filter, 'A1b'), 'off');
    assert.equal(subtreeState(UNITS, { hideUnits: ['A'], hideOwn: [] }, 'A'), 'off');
    assert.equal(ownState(UNITS, filter, 'A'), 'off');
    assert.equal(ownState(UNITS, filter, 'A1'), 'on');
    assert.equal(stateOf(new Set(), []), 'on');
  });

  test('a click on a subtree: all shown -> all hidden; some or none -> all shown', () => {
    assert.deepEqual(toggleSubtree(UNITS, none, 'A1'), { hideUnits: ['A1'], hideOwn: [] });
    assert.deepEqual(toggleSubtree(UNITS, { hideUnits: ['A1b'], hideOwn: [] }, 'A1'), none);
    assert.deepEqual(toggleSubtree(UNITS, { hideUnits: ['A1'], hideOwn: [] }, 'A1'), none);
    // A subtree inside a hidden group, shown: the group opens up row by row.
    assert.deepEqual(toggleSubtree(UNITS, { hideUnits: ['A'], hideOwn: [] }, 'A1'), { hideUnits: ['A2'], hideOwn: ['A'] });
    // The group head hides it whole.
    assert.deepEqual(toggleSubtree(UNITS, { hideUnits: [], hideOwn: ['A1'] }, 'A'), none);
    assert.deepEqual(toggleSubtree(UNITS, none, 'A'), { hideUnits: ['A'], hideOwn: [] });
  });

  test('"(עצמה)", "סמן הכל" and "נקה הכל"', () => {
    assert.deepEqual(toggleOwn(UNITS, none, 'A'), { hideUnits: [], hideOwn: ['A'] });
    assert.deepEqual(toggleOwn(UNITS, { hideUnits: [], hideOwn: ['A'] }, 'A'), none);
    assert.deepEqual(setAllUnits(UNITS, true), none);
    assert.deepEqual(setAllUnits(UNITS, false), { hideUnits: ['A', 'B'], hideOwn: [] });
  });

  test('counts: one per מסגרת, by its own events; per group; deleted ids are not counted', () => {
    const filter = { hideUnits: ['A1', 'GONE'], hideOwn: ['A'] };
    assert.deepEqual(unitCounts(UNITS, filter), { shown: 2, total: 6 });
    assert.deepEqual(unitCounts(UNITS, filter, subtreeIds(UNITS, 'A')), { shown: 1, total: 5 });
    assert.deepEqual(unitCounts(UNITS, filter, ['B', 'GONE']), { shown: 1, total: 1 });
    assert.deepEqual(unitCounts(UNITS, none), { shown: 6, total: 6 });
  });
});

describe('the מסגרת filter: links, defaults and "נקה סינון" (pure)', () => {
  test('a link carries hideOwn and never writes exact=1 again; read back the same', () => {
    const filters: Filters = { ...NO_FILTERS, hideUnits: ['A2'], hideOwn: ['A'] };
    const query = filterParams(filters).toString();
    assert.equal(query, 'hideUnits=A2&hideOwn=A');
    const back = readLink(`?${query}`);
    assert.deepEqual([back.hideUnits, back.hideOwn, back.unitsExact], [['A2'], ['A'], false]);
    assert.equal(filterParams(back).toString(), query);
  });

  test('an old exact link: its hidden מסגרות become "(עצמה)" rows; the server version keeps it', () => {
    const old = readLink('?hideUnits=A,A1&exact=1');
    assert.deepEqual([old.hideUnits, old.hideOwn, old.unitsExact], [[], ['A', 'A1'], false]);
    assert.equal(filterParams(old).toString(), 'hideOwn=A%2CA1');
    // Shows exactly what it showed: A's and A1's own events hidden, the rest not.
    assert.deepEqual(hidden(old), hidden({ hideUnits: ['A', 'A1'], unitsExact: true }));
    // The server version knows neither hideOwn nor the "(עצמה)" rows.
    const server = readLink('?hideUnits=A&exact=1&hideOwn=B', false);
    assert.deepEqual([server.hideUnits, server.hideOwn, server.unitsExact], [['A'], [], true]);
    assert.equal(filterParams(server).toString(), 'hideUnits=A&exact=1');
  });

  test('an old link that chooses מסגרות is worked out into the hide lists, showing the same', () => {
    // Chosen A1 (with what is beneath it): the rest hidden. A is above it, so only its own events.
    const chosen = { units: ['A1'], hideUnits: [] };
    assert.deepEqual(normalizeUnitFilter(UNITS, chosen), { hideUnits: ['A2', 'B'], hideOwn: ['A'] });
    assert.deepEqual(hidden(normalizeUnitFilter(UNITS, chosen)), hidden(chosen));
    // Chosen exactly: A1 alone.
    const exact = { units: ['A1'], hideUnits: [], unitsExact: true };
    assert.deepEqual(normalizeUnitFilter(UNITS, exact), { hideUnits: ['A1a', 'A1b', 'A2', 'B'], hideOwn: ['A'] });
    // The link itself keeps "exact" until the מסגרות are known (App works it out then).
    const link = readLink('?units=A1&exact=1');
    assert.deepEqual([link.units, link.unitsExact], [['A1'], true]);
  });

  test('an old saved default with "exact" shows what it showed; it is saved again without it', () => {
    const old = { hideUnits: ['A', 'A1a'], unitsExact: true, hideLayers: [], hideCategories: [], hideStatuses: [] };
    assert.deepEqual(cleanDefaultFilter(old), { hideUnits: [], hideOwn: ['A', 'A1a'], hideLayers: [], hideCategories: [], hideStatuses: [] });
    const choices: FilterChoices = { units: UNITS, layerIds: [], categoryIds: [], statusNames: [] };
    const applied = filtersAtSignIn(NO_FILTERS, old, choices);
    // A1a has nothing beneath it: the usual form keeps it cascading.
    assert.deepEqual([applied.hideUnits, applied.hideOwn, applied.unitsExact], [['A1a'], ['A'], false]);
    assert.deepEqual(hidden(applied), hidden({ hideUnits: ['A', 'A1a'], unitsExact: true }));
    // A default saved without hideOwn at all (before it) still works.
    const older = filtersAtSignIn(NO_FILTERS, { hideUnits: ['A1'], hideLayers: [], hideCategories: [], hideStatuses: [] }, choices);
    assert.deepEqual([older.hideUnits, older.hideOwn], [['A1'], []]);
    // The screen saved as a default: both lists, never "exact".
    const saved = toDefaultFilter({ ...NO_FILTERS, hideUnits: ['A2'], hideOwn: ['A'] }, choices);
    assert.deepEqual(saved, { hideUnits: ['A2'], hideOwn: ['A'], hideLayers: [], hideCategories: [], hideStatuses: [] });
    assert.equal('unitsExact' in saved, false);
    assert.deepEqual(toDefaultFilter({ ...NO_FILTERS, units: ['A1'] }, choices).hideOwn, ['A']);
  });

  test('hideOwn alone is something to save; "נקה סינון (N)" counts the מסגרת filter once', () => {
    assert.equal(hidesAnything({ hideUnits: [], hideOwn: ['A'], hideLayers: [], hideCategories: [], hideStatuses: [] }), true);
    assert.equal(cleanDefaultFilter({ hideOwn: ['A'] })?.hideOwn?.[0], 'A');
    assert.equal(activeFilterCount({ ...NO_FILTERS, hideUnits: ['A2'], hideOwn: ['A'] }), 1);
    assert.equal(activeFilterCount({ ...NO_FILTERS, hideOwn: ['A'] }), 1);
    assert.equal(activeFilterCount({ ...NO_FILTERS, hideOwn: ['A'], hideLayers: ['L'], q: 'x' }), 3);
  });

  test('the server build counts as before: chosen and hidden units are two filters', () => {
    assert.equal(activeFilterCount({ ...NO_FILTERS, units: ['A'], hideUnits: ['A2'] }, true), 2);
    assert.equal(activeFilterCount({ ...NO_FILTERS, hideUnits: ['A2'], unitsExact: true }, true), 1);
    assert.equal(activeFilterCount({ ...NO_FILTERS, units: ['A'], hideUnits: ['A2'] }), 1);
  });
});

describe('the מסגרת filter: the yearly graph and the print header (pure)', () => {
  const rows = (filter: { hideUnits: string[]; hideOwn: string[] }) => {
    const { listed, headings } = chartUnits(UNITS, { units: [], unitsExact: false, ...filter });
    return { ids: listed.map(({ unit: u, depth }) => `${u.id}:${depth}`), headings: [...headings] };
  };

  test('only "X (עצמה)" hidden while some beneath it show: X stays as an empty heading', () => {
    assert.deepEqual(rows({ hideUnits: [], hideOwn: ['A1'] }), { ids: ['A:0', 'A1:1', 'A1a:2', 'A1b:2', 'A2:1', 'B:0'], headings: ['A1'] });
    // A heading above a heading.
    assert.deepEqual(rows({ hideUnits: ['A1a', 'A2'], hideOwn: ['A', 'A1'] }).headings.sort(), ['A', 'A1']);
    // A fully hidden subtree disappears, whichever way it is kept.
    assert.deepEqual(rows({ hideUnits: ['A1'], hideOwn: [] }).ids, ['A:0', 'A2:1', 'B:0']);
    assert.deepEqual(rows({ hideUnits: ['A1a', 'A1b'], hideOwn: ['A1'] }).ids, ['A:0', 'A2:1', 'B:0']);
    // A מסגרת with nothing beneath it, own events hidden: no row.
    assert.deepEqual(rows({ hideUnits: [], hideOwn: ['B'] }), { ids: ['A:0', 'A1:1', 'A1a:2', 'A1b:2', 'A2:1'], headings: [] });
  });

  test('the print header: a hidden group, a hidden subtree, hidden rows and "(עצמה)" rows', () => {
    const names = { units: new Map(UNITS.map((u) => [u.id, u])), categories: new Map(), layers: new Map() };
    const phrases = (filter: Partial<Filters>) => describeFilters({ ...NO_FILTERS, ...filter }, names);
    assert.deepEqual(phrases({ hideUnits: ['A'] }), ['קבוצה שם A מוסתרת']);
    assert.deepEqual(phrases({ hideUnits: ['A1', 'A2', 'GONE'], hideOwn: ['A'] }), [
      'שם A1 והמסגרות שמתחתיה מוסתרות',
      `מסגרות מוסתרות: שם A2, ${DELETED_UNIT}, שם A (עצמה)`,
    ]);
    assert.deepEqual(phrases({ hideUnits: ['B', 'A1a'] }), ['קבוצה שם B מוסתרת', 'מסגרות מוסתרות: שם A1a']);
    for (const phrase of phrases({ hideUnits: ['A1'], hideOwn: ['A'] })) assert.ok(!phrase.includes('בלי המסגרות שמתחת'));
  });

  test('the print header in the server build keeps the old phrases', () => {
    const names = { units: new Map(UNITS.map((u) => [u.id, u])), categories: new Map(), layers: new Map() };
    const server = (filter: Partial<Filters>) => describeFilters({ ...NO_FILTERS, ...filter }, names, false);
    assert.deepEqual(server({ hideUnits: ['A', 'A1', 'GONE'] }), [`מסגרות מוסתרות: שם A, שם A1, ${DELETED_UNIT}`]);
    assert.deepEqual(server({ units: ['A'], hideUnits: ['A1'], unitsExact: true }), [
      'מסגרות: שם A',
      'מסגרות מוסתרות: שם A1',
      'בלי המסגרות שמתחת',
    ]);
    assert.equal(filterLine({ ...NO_FILTERS, hideUnits: ['B'] }, names, false), 'מסגרות מוסתרות: שם B');
  });
});

describe('the מסגרת filter: events (no server)', () => {
  test('hideOwn hides own events only; old exact links still work; a new מסגרת under a fully hidden group stays hidden', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const post = (path: string, body: object) => admin('POST', path, body);
      const groupA = await post('/api/units', { name: 'קבוצה א', parentId: 'U-ROOT', color: '#cf222e' });
      const a1 = await post('/api/units', { name: 'א1', parentId: groupA.id, color: '#cf222e' });
      const groupB = await post('/api/units', { name: 'קבוצה ב', parentId: 'U-ROOT', color: '#2da44e' });
      const b1 = await post('/api/units', { name: 'ב1', parentId: groupB.id, color: '#2da44e' });
      const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };
      for (const [title, unitId] of [['א', groupA.id], ['א1', a1.id], ['ב', groupB.id], ['ב1', b1.id]]) {
        await post('/api/events', { ...day, title, unitId });
      }
      const titles = async (query: string) =>
        (await site.visitor()('GET', `/api/events?from=2026-11-01&to=2026-11-30&${query}`)).map((event: any) => event.title).sort();

      assert.deepEqual(await titles(`hideOwn=${groupA.id}`), ['א1', 'ב', 'ב1']);
      assert.deepEqual(await titles(`hideUnits=${groupA.id}`), ['ב', 'ב1']);
      assert.deepEqual(await titles(`hideUnits=${b1.id}&hideOwn=${groupA.id}`), ['א1', 'ב']);
      // An old exact link, as sent before it is read again: still its own events only.
      assert.deepEqual(await titles(`hideUnits=${groupA.id}&exact=1`), ['א1', 'ב', 'ב1']);

      // Rule 8: A hidden whole (cascading), B hidden only partly (its own row).
      const filter = { hideUnits: [groupA.id], hideOwn: [groupB.id] };
      const query = filterParams({ ...NO_FILTERS, ...filter }).toString();
      const a2 = await post('/api/units', { name: 'א2', parentId: groupA.id, color: '#cf222e' });
      const b2 = await post('/api/units', { name: 'ב2', parentId: groupB.id, color: '#2da44e' });
      await post('/api/events', { ...day, title: 'א2', unitId: a2.id });
      await post('/api/events', { ...day, title: 'ב2', unitId: b2.id });
      assert.deepEqual(await titles(query), ['ב1', 'ב2']);
      // The panel sees it the same way: the new one under A is clear, the new one under B ticked.
      const units = await admin('GET', '/api/units');
      assert.equal(ownState(units, filter, a2.id), 'off');
      assert.equal(ownState(units, filter, b2.id), 'on');
      assert.equal(subtreeState(units, filter, groupB.id), 'mixed');
    } finally {
      await site.close();
    }
  });
});
