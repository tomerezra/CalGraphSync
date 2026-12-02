// The colour legend lists only what has events on screen, and the hover card of an event (SharePoint
// version only). The logic is in client/src/legend.ts; the events come from the site as each view
// asks for them, with the filters on.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { cardContent, cardDates, drawnAsEdges, eventDays, legendFamilies, legendHint, legendItems, NOTHING_ON_SCREEN, onScreen, ownTopOf, sameOnScreen } from '../client/src/legend.ts';
import type { CalendarEvent, Category, Layer, Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD } from './sites.ts';

let next = 0;
function event(fields: Partial<CalendarEvent>): CalendarEvent {
  return {
    id: `E${++next}`, title: 'מופע', startDate: '2026-10-01', endDate: '2026-10-01', startTime: '', endTime: '',
    unitId: 'U-ROOT', layerId: '', categoryId: 'C-EVENT', location: '', description: '', status: 'מתוכנן',
    showInGraph: false, blockedUnits: '', locked: false, createdBy: 'admin', createdAt: '', updatedBy: 'admin',
    updatedAt: '', version: 1, ...fields,
  };
}

const unit = (id: string, name: string, parentId = ''): Unit => ({ id, name, parentId, color: '#1f6feb', order: 1, icon: '' });
const category = (id: string, name: string, edgesOnly = false): Category => ({ id, name, color: '#2da44e', edgesOnly, colorsDay: false });
const layer = (id: string, name: string, kind: 'חגים' | 'מופעים'): Layer =>
  ({ id, name, color: '#8250df', kind, editors: '', order: 1, icon: '' });

const sorted = (set: Iterable<string>) => [...set].sort();

describe('legend: what is on screen', () => {
  test('only events that touch the period count; units, layers and categories apart', () => {
    const shown = onScreen(
      [
        event({ unitId: 'U-A', categoryId: 'C-1', startDate: '2026-09-27', endDate: '2026-09-27' }),
        // Before and after the period: left out.
        event({ unitId: 'U-B', categoryId: 'C-2', startDate: '2026-09-20', endDate: '2026-09-26' }),
        event({ unitId: 'U-C', categoryId: 'C-3', startDate: '2026-11-08', endDate: '2026-11-08' }),
        // Running into the period from before it.
        event({ unitId: 'U-D', categoryId: 'C-1', startDate: '2026-09-01', endDate: '2026-10-02' }),
        // An event of a layer counts for its layer, not a unit; a holiday has no category.
        event({ unitId: '', layerId: 'L-OUT', categoryId: 'C-4' }),
        event({ unitId: '', layerId: 'L-HOL', categoryId: '' }),
      ],
      '2026-09-27',
      '2026-11-07',
    );
    assert.deepEqual(sorted(shown.units), ['U-A', 'U-D']);
    assert.deepEqual(sorted(shown.layers), ['L-HOL', 'L-OUT']);
    assert.deepEqual(sorted(shown.categories), ['C-1', 'C-4']);
  });

  test('a "first and last day only" event counts on any day it runs: the week column lists it', () => {
    // The month view shows it in the week column of every week it runs in, not only on its ends.
    const course = event({ unitId: 'U-A', startDate: '2026-09-01', endDate: '2026-12-31' });
    assert.deepEqual(sorted(onScreen([course], '2026-09-27', '2026-11-07').units), ['U-A']);
    const ending = event({ unitId: 'U-B', startDate: '2026-09-01', endDate: '2026-10-05' });
    assert.deepEqual(sorted(onScreen([ending], '2026-09-27', '2026-11-07').units), ['U-B']);
  });

  test('the same ids, in any order, are the same', () => {
    const a = onScreen([event({ unitId: 'U-A' }), event({ unitId: 'U-B' })], '2026-10-01', '2026-10-31');
    const b = onScreen([event({ unitId: 'U-B' }), event({ unitId: 'U-A' })], '2026-10-01', '2026-10-31');
    assert.ok(sameOnScreen(a, b));
    assert.ok(!sameOnScreen(a, NOTHING_ON_SCREEN));
  });
});

describe('"first and last day only": markers only from 4 days', () => {
  const training = category('C-TRAIN', 'הכשרה', true);
  const plain = category('C-1', 'אירוע');

  test('counts both the first and the last day; 3 days is a bar, 4 days is markers', () => {
    assert.equal(eventDays({ startDate: '2026-10-01', endDate: '2026-10-01' }), 1);
    assert.equal(eventDays({ startDate: '2026-10-01', endDate: '2026-10-03' }), 3);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-01' }), training), false);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-02' }), training), false);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-03' }), training), false);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-04' }), training), true);
    assert.equal(drawnAsEdges(event({ startDate: '2026-09-01', endDate: '2026-12-31' }), training), true);
    // Across a month and a year end, and across the clock change (25.10.2026 in Israel).
    assert.equal(drawnAsEdges(event({ startDate: '2026-12-30', endDate: '2027-01-01' }), training), false);
    assert.equal(drawnAsEdges(event({ startDate: '2026-12-30', endDate: '2027-01-02' }), training), true);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-24', endDate: '2026-10-26' }), training), false);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-24', endDate: '2026-10-27' }), training), true);
  });

  test('a timed event counts the days it touches, whatever the hours', () => {
    // 1.10 23:00 to 3.10 01:00: three days, though barely more than one day long.
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-03', startTime: '23:00', endTime: '01:00' }), training), false);
    // 1.10 23:00 to 4.10 01:00: four days touched.
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-04', startTime: '23:00', endTime: '01:00' }), training), true);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-04', startTime: '08:00', endTime: '16:00' }), training), true);
  });

  test('only a "first and last day only" category, and an unknown category is a bar', () => {
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-10' }), plain), false);
    assert.equal(drawnAsEdges(event({ startDate: '2026-10-01', endDate: '2026-10-10' }), undefined), false);
  });

  test('the legend: a 3-day bar and a 4-day one (markers and week column) both count on any of their days', () => {
    // A period of one day (2.10), inside both events.
    const short = event({ unitId: 'U-A', categoryId: 'C-TRAIN', startDate: '2026-10-01', endDate: '2026-10-03' });
    const long = event({ unitId: 'U-B', categoryId: 'C-TRAIN', startDate: '2026-10-01', endDate: '2026-10-04' });
    assert.deepEqual(sorted(onScreen([short, long], '2026-10-02', '2026-10-02').units), ['U-A', 'U-B']);
    assert.deepEqual(sorted(onScreen([short, long], '2026-10-04', '2026-10-10').units), ['U-B']);
  });
});

describe('legend: the first row', () => {
  const units = [unit('U-TOP', 'הארגון'), unit('U-OPS', 'מבצעים', 'U-TOP'), unit('U-TEAM', 'צוות', 'U-OPS'), unit('U-HR', 'משאבי אנוש', 'U-TOP')];
  const categories = [category('C-1', 'אירוע'), category('C-2', 'הכשרה'), category('C-3', 'ישיבה')];
  const layers = [layer('L-HOL', 'חגים', 'חגים'), layer('L-OUT', 'גורם חיצוני', 'מופעים'), layer('L-EMPTY', 'ריקה', 'מופעים')];
  const lists = { units, categories, layers };

  test('by unit: the layers first, then only the units with events of their own, in tree order', () => {
    // Only the team beneath "מבצעים" has an event: "מבצעים" and the top unit are not listed.
    const shown = onScreen(
      [event({ unitId: 'U-HR' }), event({ unitId: 'U-TEAM' }), event({ unitId: '', layerId: 'L-OUT' }), event({ unitId: '', layerId: 'L-HOL', categoryId: '' })],
      '2026-10-01',
      '2026-10-31',
    );
    const { layers: shownLayers, items } = legendItems(shown, 'unit', lists);
    assert.deepEqual(shownLayers.map((l) => l.id), ['L-HOL', 'L-OUT']);
    assert.deepEqual(items.map((item) => item.id), ['U-TEAM', 'U-HR']);
  });

  test('by category: only the categories on screen, and only the holidays layers', () => {
    const shown = onScreen(
      [event({ categoryId: 'C-3' }), event({ unitId: '', layerId: 'L-OUT', categoryId: 'C-1' }), event({ unitId: '', layerId: 'L-HOL', categoryId: '' })],
      '2026-10-01',
      '2026-10-31',
    );
    const { layers: shownLayers, items } = legendItems(shown, 'category', lists);
    assert.deepEqual(shownLayers.map((l) => l.id), ['L-HOL']);
    // As listed in the settings, not in the order of the events.
    assert.deepEqual(items.map((item) => item.id), ['C-1', 'C-3']);
  });

  test('nothing on screen: nothing listed (the row is then left out)', () => {
    for (const colorBy of ['unit', 'category'] as const) {
      const { layers: shownLayers, items } = legendItems(NOTHING_ON_SCREEN, colorBy, lists);
      assert.equal(shownLayers.length + items.length, 0);
    }
  });

  test('the hint beside the legend', () => {
    assert.equal(legendHint('month'), 'מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים בחודש הזה');
    assert.equal(legendHint('list'), 'מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים בתקופה המוצגת');
    assert.equal(legendHint('year'), 'מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים בתקופה המוצגת');
    // Coloured by category, the legend lists categories.
    assert.equal(legendHint('month', 'category'), 'מוצגות רק קטגוריות שיש להן מופעים בחודש הזה');
    assert.equal(legendHint('list', 'category'), 'מוצגות רק קטגוריות שיש להן מופעים בתקופה המוצגת');
    assert.equal(legendHint('year', 'category'), 'מוצגות רק קטגוריות שיש להן מופעים בתקופה המוצגת');
    assert.equal(legendHint('month', 'unit'), 'מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים בחודש הזה');
  });
});

describe('legend: a card per top unit (coloured by unit)', () => {
  const withOrder = (u: Unit, order: number): Unit => ({ ...u, order });
  // Given out of order: the cards and entries follow the tree, not the list.
  const units = [
    withOrder(unit('S', 'דרום'), 2),
    withOrder(unit('N', 'צפון'), 1),
    withOrder(unit('N2', 'צפון ב', 'N'), 2),
    withOrder(unit('N1', 'צפון א', 'N'), 1),
    unit('N1a', 'צוות א', 'N1'),
    unit('N1a-x', 'חוליה', 'N1a'),
    unit('N1b', 'צוות ב', 'N1'),
    unit('N1c', 'צוות ג', 'N1'),
    unit('N1c-x', 'חוליה ג', 'N1c'),
    unit('S1', 'דרום א', 'S'),
    unit('S1a', 'דרום צוות', 'S1'),
    withOrder(unit('W', 'מערב'), 3),
    unit('W1', 'מערב א', 'W'),
  ];
  const layers = [layer('L-HOL', 'חגים', 'חגים'), layer('L-OUT', 'גורם חיצוני', 'מופעים'), layer('L-EMPTY', 'ריקה', 'מופעים')];
  const shownOf = (unitIds: string[], layerIds: string[] = []) => ({ units: new Set(unitIds), layers: new Set(layerIds), categories: new Set<string>() });
  const ids = (cards: ReturnType<typeof legendFamilies>['cards']) =>
    cards.map((card) => [card.unit.id, card.entries.map((entry) => entry.unit.id)]);

  test('the layers with events come first, apart from the cards', () => {
    const { layers: shownLayers, cards } = legendFamilies(shownOf(['N'], ['L-OUT', 'L-HOL']), units, layers);
    assert.deepEqual(shownLayers.map((l) => l.id), ['L-HOL', 'L-OUT']);
    assert.deepEqual(ids(cards), [['N', []]]);
    // No layer with events: no layers card.
    assert.equal(legendFamilies(shownOf(['N']), units, layers).layers.length, 0);
  });

  test('a card appears through a unit deep beneath it; its second level entry too', () => {
    // Only the fourth level beneath "צפון א" has events.
    const { cards } = legendFamilies(shownOf(['N1a-x']), units, layers);
    assert.deepEqual(ids(cards), [['N', ['N1']]]);
  });

  test('a top unit with events of its own only: the header alone', () => {
    const { cards } = legendFamilies(shownOf(['S']), units, layers);
    assert.deepEqual(ids(cards), [['S', []]]);
  });

  test('cards and entries in tree order; units without events anywhere beneath are left out', () => {
    const { cards } = legendFamilies(shownOf(['W1', 'S1a', 'N2', 'N1b']), units, layers);
    assert.deepEqual(ids(cards), [['N', ['N1', 'N2']], ['S', ['S1']], ['W', ['W1']]]);
  });

  test('an entry lists the units beneath it with events, the fourth level indented; "▾" only then', () => {
    // "צוות ג" has no events of its own, only its "חוליה ג"; "צוות א" has its own (its "חוליה" none).
    const { cards } = legendFamilies(shownOf(['N1a', 'N1c-x', 'N2']), units, layers);
    const [n1, n2] = cards[0].entries;
    assert.deepEqual(
      n1.subs.map((sub) => [sub.unit.id, sub.indent]),
      [['N1a', 0], ['N1c', 0], ['N1c-x', 1]],
    );
    assert.equal(n1.hasList, true);
    assert.deepEqual(n2.subs, []);
    assert.equal(n2.hasList, false);
  });

  test('an entry with events of its own only opens nothing', () => {
    const { cards } = legendFamilies(shownOf(['N1']), units, layers);
    assert.deepEqual(ids(cards), [['N', ['N1']]]);
    assert.equal(cards[0].entries[0].hasList, false);
  });

  test('nothing on screen: no layers and no cards', () => {
    const { layers: shownLayers, cards } = legendFamilies(NOTHING_ON_SCREEN, units, layers);
    assert.equal(shownLayers.length + cards.length, 0);
  });

  test("SharePoint version: the viewer's own branch as above; every other branch collapsed, its units in one list", () => {
    const shown = shownOf(['N1a-x', 'N2', 'S1a', 'W']);
    const { cards } = legendFamilies(shown, units, layers, 'N');
    assert.deepEqual(cards.map((card) => [card.unit.id, card.collapsed]), [['N', false], ['S', true], ['W', true]]);
    // Own branch: the second level as entries, the units beneath in each entry's list.
    assert.deepEqual(ids(cards), [['N', ['N1', 'N2']], ['S', []], ['W', []]]);
    assert.deepEqual(cards[0].entries[0].subs.map((sub) => [sub.unit.id, sub.indent]), [['N1a', 0], ['N1a-x', 1]]);
    assert.deepEqual(cards[0].list, []);
    // Another branch: from the second level down, indented by depth; a top unit with events of its own only - no list.
    assert.deepEqual(cards[1].list.map((sub) => [sub.unit.id, sub.indent]), [['S1', 0], ['S1a', 1]]);
    assert.deepEqual(cards[2].list, []);
    // No unit (an administrator without one, a visitor): every card collapsed.
    const none = legendFamilies(shown, units, layers, null).cards;
    assert.ok(none.every((card) => card.collapsed && card.entries.length === 0));
    assert.deepEqual(none[0].list.map((sub) => [sub.unit.id, sub.indent]), [['N1', 0], ['N1a', 1], ['N1a-x', 2], ['N2', 0]]);
    // Not given (the server version): none collapsed.
    assert.ok(legendFamilies(shown, units, layers).cards.every((card) => !card.collapsed));
  });

  test("the top of the viewer's branch", () => {
    assert.equal(ownTopOf(units, 'N1a-x'), 'N');
    assert.equal(ownTopOf(units, 'S'), 'S');
    assert.equal(ownTopOf(units, ''), null);
    assert.equal(ownTopOf(units, null), null);
    assert.equal(ownTopOf(units, 'GONE'), null);
  });

  test('on paper the lists are written out under their entry or header, without the "▾"', () => {
    const css = fs.readFileSync(new URL('../client/src/styles.css', import.meta.url), 'utf8');
    const print = css.slice(css.indexOf('@media print'));
    const block = (selector: string) => {
      const at = print.indexOf(`\n  ${selector} {`);
      assert.ok(at >= 0, selector);
      return print.slice(at, print.indexOf('}', at));
    };
    assert.match(block('.legend-more'), /display: none !important/);
    const subs = block('.legend-subs');
    assert.match(subs, /position: static/);
    assert.match(subs, /display: block !important/);
    assert.match(subs, /border-inline-start: 1px dashed/);
    assert.match(subs, /font-size: calc\(12px/);
    assert.match(print, /\.legend-card-head\.has-list \{\s*flex-wrap: wrap;/);
  });

  test('a unit whose parent is missing heads a card of its own', () => {
    const { cards } = legendFamilies(shownOf(['LOST']), [...units, unit('LOST', 'יתומה', 'GONE')], layers);
    assert.deepEqual(ids(cards), [['LOST', []]]);
  });

  test('coloured by category the row stays flat, as before', () => {
    const shown = { units: new Set(['N1a']), layers: new Set(['L-OUT', 'L-HOL']), categories: new Set(['C-2']) };
    const categories = [category('C-1', 'אירוע'), category('C-2', 'הכשרה')];
    const { layers: shownLayers, items } = legendItems(shown, 'category', { units, categories, layers });
    assert.deepEqual(shownLayers.map((l) => l.id), ['L-HOL']);
    assert.deepEqual(items.map((item) => item.id), ['C-2']);
  });
});

describe('legend: the events the site gives each view', () => {
  test('filtered-out and unseen internal events add nothing; the graph lists only what it draws', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
      const squad = await admin('POST', '/api/units', { name: 'חוליה', parentId: team.id, color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      const holidays = await admin('POST', '/api/layers', { name: 'חגים', color: '#d4a72c', kind: 'חגים' });
      await admin('POST', `/api/layers/${holidays.id}/holidays`, { holidays: [{ title: 'חג', startDate: '2026-11-10', endDate: '2026-11-10' }] });
      const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };
      await admin('POST', '/api/events', { ...day, title: 'של משאבי אנוש', unitId: hr.id, showInGraph: true });
      await admin('POST', '/api/events', { ...day, title: 'של הצוות', unitId: team.id, categoryId: 'C-MEETING' });
      await admin('POST', '/api/events', { ...day, title: 'פנימי', unitId: team.id, internal: true, categoryId: 'C-TRAINING' });

      const month = async (api: any, query = '') => {
        const events = await api('GET', `/api/events?from=2026-11-01&to=2026-11-30${query}`);
        return onScreen(events, '2026-11-01', '2026-11-30');
      };

      // A visitor who is not logged in: no internal event; the holiday counts for its layer.
      let shown = await month(site.visitor());
      assert.deepEqual(sorted(shown.units), sorted([hr.id, team.id]));
      assert.deepEqual(sorted(shown.layers), [holidays.id]);
      assert.deepEqual(sorted(shown.categories), ['C-EVENT', 'C-MEETING']);
      // "מבצעים" has events beneath it only: not listed.
      assert.ok(!shown.units.has(ops.id));

      // A hidden unit is not on screen, nor is what is beneath it.
      shown = await month(site.visitor(), `&hideUnits=${ops.id}`);
      assert.deepEqual(sorted(shown.units), [hr.id]);
      assert.deepEqual(sorted(shown.layers), [holidays.id]);
      shown = await month(site.visitor(), `&hideLayers=${holidays.id}&hideCategories=C-MEETING`);
      assert.deepEqual(sorted(shown.units), [hr.id]);
      assert.equal(shown.layers.size, 0);

      // The internal event's category is listed only for those who see it: its own unit and the
      // units beneath it - not the unit above, nor another branch, nor an administrator (no unit).
      const add = async (username: string, unitId: string) => {
        await admin('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId });
        const api = site.visitor();
        await api.login(username);
        return api;
      };
      const sees = async (api: any) => (await month(api)).categories.has('C-TRAINING');
      assert.equal(await sees(await add('above', ops.id)), false);
      assert.equal(await sees(await add('own', team.id)), true);
      assert.equal(await sees(await add('beneath', squad.id)), true);
      assert.equal(await sees(await add('branch', hr.id)), false);
      assert.equal(await sees(admin), false);
      assert.equal(await sees(site.visitor()), false);
      // Unless internal events are asked for.
      assert.equal((await month(site.visitor(), '&internal=1')).categories.has('C-TRAINING'), true);

      // The yearly graph: only what is marked for it, and the holidays.
      shown = await month(site.visitor(), '&graph=1');
      assert.deepEqual(sorted(shown.units), [hr.id]);
      assert.deepEqual(sorted(shown.layers), [holidays.id]);
    } finally {
      await site.close();
    }
  });
});

describe('hover card', () => {
  const units = new Map([unit('U-TOP', 'הארגון'), unit('U-OPS', 'מבצעים', 'U-TOP'), unit('U-TEAM', 'צוות', 'U-OPS')].map((u) => [u.id, u]));
  const categories = new Map([category('C-1', 'אירוע'), category('C-2', 'הכשרה', true)].map((c) => [c.id, c]));
  const layers = new Map([layer('L-HOL', 'חגי ישראל', 'חגים'), layer('L-OUT', 'גורם חיצוני', 'מופעים')].map((l) => [l.id, l]));
  const lookups = { units, categories, layers };
  const notRecent = { recent: false, recentDays: 7 };

  test("an event of a unit: the unit's full path, the title, date, time and category", () => {
    const card = cardContent(
      event({ unitId: 'U-TEAM', title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', startTime: '09:00', endTime: '11:00', categoryId: 'C-1' }),
      lookups,
      notRecent,
    );
    assert.deepEqual(card.owner, { parts: ['הארגון', 'מבצעים', 'צוות'], prefix: '', color: '#1f6feb', swatch: 'unit', icon: '' });
    assert.equal(card.title, 'תרגיל');
    assert.equal(card.dates, cardDates('2026-11-03', '2026-11-03'));
    assert.equal(card.time, '09:00–11:00');
    assert.equal(card.category, 'אירוע');
    assert.deepEqual(card.marks, []);
    // No status, place or description.
    assert.deepEqual(Object.keys(card).sort(), ['category', 'dates', 'marks', 'owner', 'time', 'title']);
  });

  test('all day, the marks with their words, and a "first and last day only" event in full', () => {
    const card = cardContent(
      event({ unitId: 'U-OPS', title: 'קורס', startDate: '2026-11-01', endDate: '2026-11-20', categoryId: 'C-2', locked: true, blockedUnits: 'U-TEAM', internal: true }),
      lookups,
      { recent: true, recentDays: 7 },
    );
    // The whole title and the whole range, not "תחילת קורס" on one day.
    assert.equal(card.title, 'קורס');
    assert.equal(card.dates, cardDates('2026-11-01', '2026-11-20'));
    assert.equal(card.time, 'כל היום');
    assert.deepEqual(card.marks, [
      { className: 'lock-mark', label: 'נעול על ידי מנהל מערכת' },
      { className: 'noentry-mark', label: 'חוסם הוספת מופעים' },
      { className: 'internal-mark', label: "מופע מקומי – מוצג למסגרת 'מבצעים' ולמסגרות שמתחתיה" },
      { className: 'recent-mark', label: 'שונה ב-7 הימים האחרונים' },
    ]);
  });

  test('an event of an events layer: the layer instead of a unit', () => {
    const card = cardContent(event({ unitId: '', layerId: 'L-OUT', title: 'ביקור', categoryId: 'C-1' }), lookups, notRecent);
    assert.deepEqual(card.owner, { parts: ['גורם חיצוני'], prefix: 'שכבה', color: '#8250df', swatch: 'layer', icon: '' });
    assert.equal(card.category, 'אירוע');
  });

  test('a holiday: its name, its dates and its layer - no time or category', () => {
    const card = cardContent(
      event({ unitId: '', layerId: 'L-HOL', title: 'סוכות', categoryId: '', status: '', startDate: '2026-09-26', endDate: '2026-10-03', locked: true }),
      lookups,
      { recent: true, recentDays: 7 },
    );
    assert.deepEqual(card, {
      owner: { parts: ['חגי ישראל'], prefix: '', color: '#8250df', swatch: 'holiday', icon: '' },
      title: 'סוכות',
      dates: cardDates('2026-09-26', '2026-10-03'),
      marks: [],
    });
  });

  test('dates: one day and a range, always with the year (dd/mm/yyyy)', () => {
    assert.equal(cardDates('2026-11-03', '2026-11-03'), 'יום ג׳, 03/11/2026');
    assert.equal(cardDates('2026-11-03', '2026-11-05'), 'יום ג׳, 03/11/2026 – יום ה׳, 05/11/2026');
    assert.equal(cardDates('2026-12-30', '2027-01-02'), 'יום ד׳, 30/12/2026 – יום ש׳, 02/01/2027');
  });
});
