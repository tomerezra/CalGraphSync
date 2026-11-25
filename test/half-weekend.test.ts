// In "לוח חודשי" (screen and paper) Friday and Saturday are half as wide as the other days
// (SharePoint version); "לוח מיקומים" is unchanged. A Friday's or Saturday's "+N נוספים" box opens
// at least as wide as a regular day and grows towards the middle of the calendar, never past its
// edge. Layout and print were checked in Chrome (1280 and 1920 wide, and a printed PDF); this guards
// the rules and the geometry.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { type Box, grewDown, placeBox } from '../client/src/moreBox.ts';

const read = (name: string) => fs.readFileSync(new URL(`../client/src/${name}`, import.meta.url), 'utf8');
const css = read('styles.css');
const month = read('MonthCalendar.tsx');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}

describe('half-width Friday and Saturday in the monthly calendar', () => {
  test('a day takes 2 parts and a Friday or Saturday 1, in the header and the body alike', () => {
    const day = Number(rule('.month-view .fc th.fc-day,\n.month-view .fc td.fc-day').match(/width:\s*([\d.]+)%/)![1]);
    const weekend = Number(
      rule('.month-view .fc th.fc-day-fri,\n.month-view .fc th.fc-day-sat,\n.month-view .fc td.fc-day-fri,\n.month-view .fc td.fc-day-sat')
        .match(/width:\s*([\d.]+)%/)![1],
    );
    // Five days and two half days fill the width beside the week column.
    assert.ok(Math.abs(5 * day + 2 * weekend - 100) < 0.01);
    assert.ok(Math.abs(day / weekend - 2) < 0.001);
    // The week column keeps its own width.
    assert.match(rule('.fc th.week-head,\n.fc td.week-cell'), /width:\s*var\(--week-col\)/);
    // The month calendar is drawn inside .month-view, and the widths are not limited to the screen
    // nor changed for paper: the print has them too.
    // (With "is-week" too when the week of the switch is shown, see week-view.test.ts.)
    assert.match(month, /<div ref=\{wrapper\} className=\{week \? 'month-view is-week' : 'month-view'\}/);
    assert.equal(css.match(/\.month-view \.fc t[hd]\.fc-day/g)?.length, 6);
    const print = css.slice(css.indexOf('\n@media print'));
    assert.ok(print.length > 0 && print.length < css.length);
    assert.doesNotMatch(print, /\.month-view \.fc t[hd]\.fc-day/);
  });

  test('"לוח מיקומים" is unchanged: no width rule for its days', () => {
    assert.doesNotMatch(css, /\.location-calendar[^{]*fc-day-(fri|sat)[^{]*\{[^}]*width/);
    assert.doesNotMatch(read('LocationView.tsx'), /month-view/);
  });

  test('a long holiday name in a narrow day ends in "…" beside the day\'s number (the hover card shows it whole)', () => {
    // In a Friday or Saturday the name takes the room beside the number, not centred over it.
    const narrow = rule('.month-view .fc .fc-day-fri .day-holiday,\n.month-view .fc .fc-day-sat .day-holiday');
    assert.match(narrow, /left:\s*calc\(26px \* var\(--text-scale\)\)/);
    assert.match(narrow, /right:\s*2px/);
    assert.match(narrow, /max-width:\s*none/);
    assert.match(narrow, /transform:\s*none/);
    const name = rule('.day-holiday button');
    assert.match(name, /overflow:\s*hidden/);
    assert.match(name, /white-space:\s*nowrap/);
    assert.match(name, /text-overflow:\s*ellipsis/);
    assert.match(month, /onMouseEnter=\{\(e\) => showCard\(holiday, e\.currentTarget\)\}/);
  });
});

describe('the "+N" box of a Friday or Saturday', () => {
  // RTL: Sunday is at the right, Saturday at the left edge. The calendar runs 0..1900, a regular day
  // is 240px wide; Saturday 0..120, Friday 120..240.
  const grid: Box = { top: 100, bottom: 700, left: 0, right: 1900 };
  const row = (left: number, right: number): Box => ({ top: 220, bottom: 340, left, right });
  const linkOf = (c: Box): Box => ({ top: c.bottom - 25, bottom: c.bottom - 9, left: c.right - 60, right: c.right - 2 });

  test('opens as wide as a regular day, from the cell towards the middle, within the calendar', () => {
    const saturday = row(0, 120);
    const place = placeBox(saturday, linkOf(saturday), grid, 150, false, 240);
    assert.equal(place.width, 240);
    assert.equal(place.left, 0);
    assert.equal(place.widened, true);
    const friday = row(120, 240);
    const fridayPlace = placeBox(friday, linkOf(friday), grid, 150, false, 240);
    assert.deepEqual([fridayPlace.left, fridayPlace.width], [120, 240]);
    // Nearer the other edge, it keeps its right side and grows to the left.
    const right = row(1800, 1900);
    const rightPlace = placeBox(right, linkOf(right), grid, 150, false, 240);
    assert.deepEqual([rightPlace.left, rightPlace.width], [1660, 240]);
    // Never past the calendar's edges, nor wider than it.
    const narrowGrid: Box = { ...grid, right: 200 };
    const clamped = placeBox(row(50, 150), linkOf(row(50, 150)), narrowGrid, 150, false, 240);
    assert.deepEqual([clamped.left, clamped.width], [0, 200]);
    // Scrolling (taller than the calendar) and the bottom row widen the same way.
    assert.deepEqual([placeBox(saturday, linkOf(saturday), grid, 900, false, 240).width, placeBox(saturday, linkOf(saturday), grid, 80, true, 240).width], [240, 240]);
  });

  test('a regular day, or a cell already wide enough, keeps its own width; a widened box keeps its top border', () => {
    const sunday = row(1660, 1900);
    const place = placeBox(sunday, linkOf(sunday), grid, 150, false, 0);
    assert.deepEqual([place.left, place.width, place.widened], [1660, 240, false]);
    assert.equal(placeBox(sunday, linkOf(sunday), grid, 150, false, 200).widened, false);
    assert.equal(grewDown(place, linkOf(sunday)), true);
    const saturday = row(0, 120);
    assert.equal(grewDown(placeBox(saturday, linkOf(saturday), grid, 150, false, 240), linkOf(saturday)), false);
  });

  test('the minimum is a regular day of the same week, only for a Friday or Saturday', () => {
    assert.match(month, /const narrow = cell\.matches\('\.fc-day-fri, \.fc-day-sat'\);/);
    assert.match(month, /cell\.closest\('tr'\)\?\.querySelector\('td\.fc-day:not\(\.fc-day-fri\):not\(\.fc-day-sat\)'\)/);
    assert.equal(month.match(/placeBox\(cellRect, linkRect, gridRect, measure\(\), lastRow, minWidth\)/g)?.length, 2);
  });
});
