// SharePoint version only: the occupancy graph drawn less often (1.12, code scan finding 1). The
// colours of the bars come from occupancyColorsOf - checked here against occupancyColorOf, the rule
// per bar as before - and hovering, dragging and scrolling no longer draw the whole graph again.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { OCCUPANCY_COLORS, occupancyColorOf, occupancyColorsOf } from '../client/src/occupancyRules.ts';
import type { Unit } from '../client/src/types.ts';
import { readComponent } from './source.ts';

const unit = (id: string, parentId: string, extra: Partial<Unit> = {}): Unit =>
  ({ id, parentId, name: `מסגרת ${id}`, color: '#123456', order: 0, ...extra } as Unit);

// A mixed tree: chosen colours (a table one in capitals, one not of the table), a loop, a מסגרת
// whose parent is gone, a duplicate id (the first one counts) and display orders.
const UNITS: Unit[] = [
  unit('R', ''), unit('A', 'R', { order: 2 }), unit('B', 'A', { occupancyColor: OCCUPANCY_COLORS[3].toUpperCase() }), unit('C', 'B'),
  unit('D', 'A', { order: 1 }), unit('E', 'R', { occupancyColor: 'red' }), unit('X', ''), unit('X2', 'X'), unit('L1', 'L2'), unit('L2', 'L1'),
  unit('O', 'GONE'), unit('B', 'X', { occupancyColor: OCCUPANCY_COLORS[7] }),
  ...Array.from({ length: 30 }, (_, index) => unit(`N${index}`, index % 3 ? 'R' : 'X', { order: index % 4 })),
];

/** A file of client/src (a screen split over several files: all of them, see PARTS), on one line. */
const read = async (file: string) => readComponent(file).replace(/\s+/g, ' ');

describe('the occupancy graph drawn less often (SharePoint version)', () => {
  test('occupancyColorsOf gives every מסגרת the colour occupancyColorOf gives, asked once or many times', () => {
    const ids = [...new Set(UNITS.map((one) => one.id)), 'GONE', 'missing', ''];
    for (const units of [UNITS, [...UNITS].reverse(), [], UNITS.slice(0, 5)]) {
      const colorOf = occupancyColorsOf(units);
      for (const round of [1, 2]) {
        for (const id of ids) assert.equal(colorOf(id), occupancyColorOf(units, id), `${id}, round ${round}`);
      }
    }
    // A chosen table colour in capitals comes back in small letters, as before.
    assert.equal(occupancyColorsOf(UNITS)('B'), OCCUPANCY_COLORS[3].toLowerCase());
  });

  test('the graph works its colours and "may change" out once, and hovering or scrolling does not draw it again', async () => {
    const graph = await read('OccupancyGraph.tsx');
    // Colours: one table per list of מסגרות; no colour worked out per bar.
    assert.match(graph, /const colorTable = useMemo\(\(\) => \{ const colorsOf = occupancyColorsOf\(units\);/);
    assert.doesNotMatch(graph, /occupancyColorOf\(/);
    // "May change": once per stay of the plan, for the data and the user shown.
    assert.match(graph, /const changeable = useMemo\(/);
    assert.match(graph, /\[planStays, editable, spaceById, who, rules, admin, today\]/);
    assert.match(graph, /const canChange = \(stay: Stay\) => changeable\.get\(stay\) \?\? mayChange\(stay\);/);
    // Scrolling places the bubble again (once per frame) without a state of the graph.
    assert.doesNotMatch(graph, /setScrolled/);
    assert.match(graph, /<div className="yt-scroll" onScroll=\{onGraphScroll\}>/);
    // The hover card has a state of its own, in GraphTip.
    assert.equal(graph.split('useState<Tip | null>').length - 1, 1);
    assert.match(graph, /function GraphTip\(/);
    assert.match(graph, /<GraphTip control=\{tipControl\} \/>/);
    // A drag follows once per frame, and letting go first catches up with the last move.
    assert.match(graph, /function up\(\) \{ if \(dragFrame\.current\) \{ cancelAnimationFrame\(dragFrame\.current\); dragFrame\.current = 0; follow\(\); \}/);
  });
});
