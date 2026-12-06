// SharePoint version only: two fixes of the occupancy graph's drags. (A) the line beside a bar dragged to
// another row names the space as loaded now (it was read from the first drawing, before the spaces
// were loaded, and showed "העברה ל''"). (B) a drag that would start a stay after the year on screen is
// blocked - to place a stay in a later year, the user moves to that year. (Since the years were
// separated, 6.12, a stay never runs into the next year: the drags stop at 31.12 - see
// occupancy-years.test.ts.)
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { describe, test } from 'node:test';
import {
  applyGesture, borderDate, boundaryAt, movePlacement, MOVE_PAST_YEAR, pastYearProblem, START_PAST_YEAR, startDate, endDate, yearPeriod,
} from '../client/src/occupancyGraph.ts';
import type { Stay } from '../client/src/types.ts';
import { readComponent } from './source.ts';

let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const names: Record<string, string> = { north: 'צפון', south: 'דרום' };
const spaceName = (id: string) => names[id] ?? '';
const flat = (text: string) => text.replace(/\s+/g, ' ');
/** A file of client/src (a screen split over several files: all of them, see PARTS), on one line. */
const read = async (file: string) => flat(readComponent(file));

describe('a drag never starts a stay after the year on screen (SharePoint version)', () => {
  const { to, from, totalDays } = yearPeriod(2031);
  // The left edge of a right-to-left track: the boundary there is the first day of the next year.
  const track = { right: 1000, width: 1000 };
  const leftEdge = boundaryAt(track, 0, from, totalDays);

  test('the words', () => {
    assert.equal(MOVE_PAST_YEAR('צפון'), "אין מקום ב'צפון' בשנה הזו");
    assert.equal(START_PAST_YEAR, 'השיבוץ לא יכול להתחיל אחרי סוף השנה');
    assert.equal(leftEdge, '2032-01-01');
  });

  test('a bar moved to another row: after the last stay there, blocked only when it would start next year', () => {
    const moved = stay({ spaceId: 'south', start: '2031-03-01', end: '2031-03-20' });
    const late = stay({ spaceId: 'north', start: '2031-10-01', end: '2031-12-31' });
    const rows = [moved, late];
    const placed = movePlacement(moved, [late], '2031-05-01');
    assert.equal(placed.start, '2032-01-01');
    const gesture = { type: 'move' as const, id: moved.id, spaceId: 'north', ...placed };
    assert.equal(pastYearProblem(rows, gesture, to, spaceName), "אין מקום ב'צפון' בשנה הזו");
    // Starting on the last day of the year: allowed, and cut there (a stay never runs into the next year).
    const lastDay = stay({ spaceId: 'north', start: '2031-10-01', end: '2031-12-30' });
    const fits = { type: 'move' as const, id: moved.id, spaceId: 'north', ...movePlacement(moved, [lastDay], '2031-05-01') };
    assert.deepEqual([fits.start, fits.end], ['2031-12-31', '2031-12-31']);
    assert.equal(pastYearProblem([moved, lastDay], fits, to, spaceName), '');
    // A gap filled, and an empty row: inside the year, allowed.
    const one = stay({ spaceId: 'north', start: '2031-01-01', end: '2031-01-31' });
    const two = stay({ spaceId: 'north', start: '2031-03-01', end: '2032-03-31' });
    const gap = { type: 'move' as const, id: moved.id, spaceId: 'north', ...movePlacement(moved, [one, two], '2031-02-10') };
    assert.equal(pastYearProblem([moved, one, two], gap, to, spaceName), '');
    const empty = { type: 'move' as const, id: moved.id, spaceId: 'north', ...movePlacement(moved, [], '2031-08-01') };
    assert.equal(pastYearProblem([moved], empty, to, spaceName), '');
    // The same stays seen from the next year: a start in that year is fine.
    assert.equal(pastYearProblem(rows, gesture, yearPeriod(2032).to, spaceName), '');
  });

  test('a border or a start dragged to the left edge, of a stay that runs into the next year: blocked; inside the year: allowed', () => {
    const first = stay({ start: '2031-09-01', end: '2031-10-31' });
    const second = stay({ start: '2031-11-01', end: '2032-02-28' });
    const row = [first, second];
    const border = { type: 'border' as const, first: first.id, second: second.id, date: borderDate(first, second, leftEdge) };
    assert.equal(border.date, '2032-01-01');
    assert.equal(pastYearProblem(row, border, to, spaceName), START_PAST_YEAR);
    const dec31 = { ...border, date: '2031-12-31' };
    assert.equal(pastYearProblem(row, dec31, to, spaceName), '');
    const start = { type: 'start' as const, id: second.id, start: startDate(second, row, leftEdge) };
    assert.equal(start.start, '2032-01-01');
    assert.equal(pastYearProblem(row, start, to, spaceName), START_PAST_YEAR);
    assert.equal(pastYearProblem(row, { ...start, start: '2031-12-31' }, to, spaceName), '');
    // A stay that ends this year: its start never gets past its end, so never past the year.
    const inYear = stay({ start: '2031-12-01', end: '2031-12-20' });
    assert.equal(pastYearProblem([inYear], { type: 'start', id: inYear.id, start: startDate(inYear, [inYear], leftEdge) }, to, spaceName), '');
    // An end never moves a start.
    const end = { type: 'end' as const, id: second.id, end: endDate(second, row, leftEdge) };
    assert.equal(pastYearProblem(row, end, to, spaceName), '');
    assert.equal(applyGesture(row, end)[0].after.start, second.start);
  });

  test('the "אי אפשר" bubble stands at the part of the stay drawn in the year on screen', async () => {
    const graph = await read('OccupancyGraph.tsx');
    const anchor = graph.slice(graph.indexOf('function bubbleAnchor()'), graph.indexOf('function placeBubble()'));
    // Cut to the year (a stay 1.11-31.3 of the next year, dragged past the year end, or a blocked move of
    // such a stay): the arrow aims inside the graph, as with the details bubble at the drawn bar.
    assert.match(anchor, /if \(bubble\.kind === 'blocked'\) \{ const start = bubble\.start < from \? from : bubble\.start > to \? to : bubble\.start; const end = bubble\.end > to \? to : bubble\.end < start \? start : bubble\.end; return \{ spaceId: bubble\.spaceId, start, end \}; \}/);
    assert.doesNotMatch(anchor, /kind === 'blocked'\) return \{ spaceId: bubble\.spaceId, start: bubble\.start, end: bubble\.end \}/);
  });

  test('the graph: blocked while dragging (the row tinted red, the line says why), "אי אפשר" at the stay on letting go; "+" and typed dates are not limited', async () => {
    const graph = await read('OccupancyGraph.tsx');
    assert.match(graph, /const yearProblem = \(gesture: Gesture\) => pastYearProblem\(planStays, gesture, to, spaceName\);/);
    assert.match(graph, /current\.problem = problem \|\| yearText; current\.pastYear = !!yearText;/);
    // Letting go: the "אי אפשר" bubble (it says "השיבוץ חזר למקומו."), at the stay's own place - for a
    // move too (checked before the other blocked moves, which stand at the place the bar was dragged to).
    const up = graph.slice(graph.indexOf('function up()'), graph.indexOf("window.addEventListener('pointermove'"));
    assert.match(up, /if \(current\.pastYear\) \{ .*?setBubble\(\{ kind: 'blocked', text: current\.problem, spaceId: stay\.spaceId, start: stay\.start, end: stay\.end \}\); return; \}/);
    assert.ok(up.indexOf('if (current.pastYear)') < up.indexOf("if (current.kind === 'move' && current.problem)"));
    assert.match(up, /if \(current\.kind === 'move' && current\.problem\) \{ .*?spaceId: g\.spaceId, start: g\.start, end: g\.end \}\);/);
    // While such a drag lasts the stays are drawn where they are, in their normal look (no preview, so
    // no "is-bad" / "is-preview" on them).
    assert.match(graph, /const pastYearDrag = !!\(drag\?\.moved && drag\.pastYear\);/);
    assert.match(graph, /const preview = shownGesture && !pastYearDrag \? applyGesture\(planStays, shownGesture\) : \[\];/);
    // The row it cannot be done in is tinted red: the row a bar is moved to, the stay's own row otherwise.
    assert.match(graph, /const noRoomSpace = pastYearDrag && drag\?\.gesture \? drag\.gesture\.type === 'move' \? drag\.gesture\.spaceId : stayById\(drag\.stayId\)\?\.spaceId : undefined;/);
    assert.match(graph, /className=\{`yt-row occ-row tint-c\$\{[^`]*\}\$\{noRoomSpace === space\.id \? ' no-room' : ''\}`\}/);
    assert.equal(graph.split('no-room').length - 1, 1);
    const css = await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8');
    assert.match(css, /\.yt\.occ-view \.yt-scroll \.occ-row\.no-room \.yt-track \{\s*background-color: #ffd8d3;\s*box-shadow: inset 0 0 0 1\.5px #ff8182;\s*\}/);
    assert.match(css, /\.yt\.occ-view \.yt-scroll \.occ-row\.no-room \.yt-label \{\s*background: #ffebe9;\s*\}/);
    // The red rules come after the row's own tint and the draft's lilac, and are more specific than the
    // draft's label rule (6 classes against 5), so they win in a draft too, without !important. The
    // label rule sets only the background, so the row's edge stripe (box-shadow) stays.
    assert.ok(css.indexOf('.occ-row.no-room .yt-track') > css.indexOf('.occ-row.tint-c .yt-track {'));
    assert.ok(css.indexOf('.occ-row.no-room .yt-label') > css.indexOf('.occ-row.tint-c .yt-label {'));
    assert.ok(css.indexOf('.occ-row.no-room .yt-label') > css.indexOf('.yt.occ-view.is-draft .yt-scroll .yt-label {'));
    const classes = (selector: string) => selector.split('.').length - 1;
    assert.ok(classes('.yt.occ-view .yt-scroll .occ-row.no-room .yt-label') > classes('.yt.occ-view.is-draft .yt-scroll .yt-label'));
    assert.doesNotMatch(css.slice(css.indexOf('.occ-row.no-room .yt-label'), css.indexOf('.tag-off {')), /!important|box-shadow: none/);
    // No other rule sets a background on an occupancy row's label or track with a higher weight.
    for (const rule of css.replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/([^{}]*\.yt-(?:label|track)[^{}]*)\{([^}]*)\}/g)) {
      if (!/background/.test(rule[2]) || rule[1].includes('no-room')) continue;
      for (const selector of rule[1].split(',')) {
        if (!/occ-/.test(selector)) continue;
        assert.ok(classes(selector.trim()) < 6, `outranks the red row: ${selector.trim()}`);
      }
    }
    // The confirm bubble (typed dates) and "+" do not use it: one use only, in the drag.
    assert.equal(graph.split('pastYearProblem(').length - 1, 1);
    assert.equal(graph.split('yearProblem: pastYear').length - 1, 1);
    const gestureProblem = graph.slice(graph.indexOf('function gestureProblem('), graph.indexOf('// ---------- the bubble, the drag'));
    assert.doesNotMatch(gestureProblem, /[yY]earProblem/);
  });
});

test('the line of a drag names the space as loaded now, not as on the first drawing (SharePoint version)', async () => {
  const graph = await read('OccupancyGraph.tsx');
  // The window listeners are set once; they reach the drag's line through `live`, set on every drawing.
  assert.match(graph, /live\.current = \{ [^}]*dragTip[^}]* \};/);
  const follow = graph.slice(graph.indexOf('function follow()'), graph.indexOf('function up()'));
  assert.match(follow, /dragTip: tipOf \} = live\.current;/);
  assert.match(follow, /content: tipOf\(current\)/);
  assert.doesNotMatch(follow, /[^.\w]dragTip\(/);
});
