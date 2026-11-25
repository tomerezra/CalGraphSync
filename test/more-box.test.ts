// The "+N נוספים" box of the month view (SharePoint version): pressing "+N" opens the cell itself,
// as wide as the cell, downwards over the weeks beneath it (upwards in the bottom row), listing only
// what did not fit; taller than the calendar it scrolls. The geometry is client/src/moreBox.ts; the
// rest (FullCalendar's window trimmed and placed, the week column's box, closing, focus, staying open
// behind an event's details) was checked in Chrome at 1920x1080. This guards the logic and the rules.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { type Box, coversCellTop, grewDown, placeBox } from '../client/src/moreBox.ts';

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

// A calendar of 5 week rows, 120px each, from 100 to 700; a day cell 240px wide at 500..740.
const grid: Box = { top: 100, bottom: 700, left: 0, right: 1900 };
const cell = (row: number): Box => ({ top: 100 + row * 120, bottom: 220 + row * 120, left: 500, right: 740 });
const linkOf = (c: Box): Box => ({ top: c.bottom - 25, bottom: c.bottom - 9, left: 680, right: 738 });

describe('the "+N" box: where it opens', () => {
  test('downwards from where "+N" was, exactly as wide as the cell', () => {
    const c = cell(1);
    const place = placeBox(c, linkOf(c), grid, 150, false);
    assert.deepEqual(place, { top: linkOf(c).top, left: 500, width: 240, height: 150, scroll: false, up: false, widened: false });
  });

  test('a long list in a middle row moves up just enough to stay within the calendar', () => {
    const c = cell(2);
    const place = placeBox(c, linkOf(c), grid, 400, false);
    assert.equal(place.top, 300);
    assert.equal(place.top + place.height, grid.bottom);
    assert.equal(place.scroll, false);
  });

  test('in the bottom row: upwards, its bottom at the cell\'s bottom, over the weeks above', () => {
    const c = cell(4);
    const short = placeBox(c, linkOf(c), grid, 80, true);
    assert.equal(short.top + short.height, c.bottom);
    assert.equal(short.up, true);
    const tall = placeBox(c, linkOf(c), grid, 300, true);
    assert.equal(tall.top, c.bottom - 300);
    assert.ok(tall.top < c.top, 'covers the weeks above');
    assert.equal(tall.scroll, false);
  });

  test('taller than the calendar: the calendar\'s height, with its own scrollbar (any row)', () => {
    for (const [row, last] of [[1, false], [4, true]] as const) {
      const c = cell(row);
      const place = placeBox(c, linkOf(c), grid, 900, last);
      assert.equal(place.top, grid.top);
      assert.equal(place.height, grid.bottom - grid.top);
      assert.equal(place.scroll, true);
      assert.equal(place.width, 240);
    }
    // Exactly the calendar's height still fits without scrolling.
    assert.equal(placeBox(cell(1), linkOf(cell(1)), grid, 600, false).scroll, false);
  });

  test('it reads as the cell grown (no top border) only when opened down from exactly its "+N"', () => {
    const c = cell(1);
    assert.equal(grewDown(placeBox(c, linkOf(c), grid, 150, false), linkOf(c)), true);
    // Moved up to stay within the calendar: cuts into the cells above, keeps its border.
    const low = cell(3);
    assert.equal(grewDown(placeBox(low, linkOf(low), grid, 300, false), linkOf(low)), false);
    // Upwards (the bottom row) and scrolling keep it too.
    assert.equal(grewDown(placeBox(cell(4), linkOf(cell(4)), grid, 80, true), linkOf(cell(4))), false);
    assert.equal(grewDown(placeBox(c, linkOf(c), grid, 900, false), linkOf(c)), false);
  });

  test('the holiday\'s name goes into the box only when the box covers the top of the cell', () => {
    const c = cell(4);
    const topBottom = c.top + 22;
    assert.equal(coversCellTop(placeBox(c, linkOf(c), grid, 80, true), topBottom), false);
    assert.equal(coversCellTop(placeBox(c, linkOf(c), grid, 200, true), topBottom), true);
    assert.equal(coversCellTop(placeBox(cell(1), linkOf(cell(1)), grid, 150, false), cell(1).top + 22), false);
  });
});

describe('the "+N" box: built on FullCalendar\'s window, only what did not fit', () => {
  test('"+N" opens FullCalendar\'s own window (so bars can be dragged out of it), noting the hidden bars', () => {
    assert.match(month, /moreLinkClick=\{\(\{ date, hiddenSegs, jsEvent \}\) => \{/);
    assert.match(month, /hidden: new Set\(hiddenSegs\.map\(\(seg\) => seg\.event\.id\)\)/);
    assert.match(month, /return 'popover';/);
    assert.match(month, /el\.dataset\.eventId = event\.id;/);
    assert.match(month, /harness\.hidden = !hidden\.has\(id\);/);
    assert.match(rule('.fc .more-box .fc-daygrid-event-harness[hidden]'), /display:\s*none/);
    // Opened from the keyboard, the focus goes to the first hidden bar.
    assert.match(month, /jsEvent\.type === 'keydown' \? 'first' : null/);
  });

  test('no heading or close icon; "פחות" at the bottom; "+N" hidden while open', () => {
    assert.match(rule('.fc .more-box .fc-popover-header'), /display:\s*none/);
    assert.equal(month.match(/<LessButton\b/g)?.length, 2);
    assert.match(month, />\s*פחות\s*</);
    assert.match(rule(".fc .fc-more-link[aria-expanded='true']"), /visibility:\s*hidden/);
    assert.match(month, /aria-expanded=\{open\}/);
    // The old window heading ("שבוע N", the day and its holidays) is gone.
    assert.doesNotMatch(month, /fc-popover-title|dayPopoverFormat|popoverHeading/);
    assert.equal(fs.existsSync(new URL('../client/src/dayPopover.ts', import.meta.url)), false);
  });

  test('opened downwards from inside its cell it reads as the cell grown: no top border, shadow below', () => {
    assert.match(month, /box\.classList\.toggle\('more-down', grewDown\(place, linkRect\)\);/);
    const down = rule('.fc .more-box.more-down');
    assert.match(down, /border-top-width:\s*0/);
    assert.match(down, /box-shadow:\s*0 4px 6px -2px rgb\(0 0 0 \/ 0\.15\)/);
  });

  test('a solid background with the day\'s tint copied under the bars', () => {
    const box = rule('.fc .more-box');
    assert.match(box, /background:\s*var\(--fc-page-bg-color\)/);
    assert.match(box, /isolation:\s*isolate/);
    assert.match(rule('.more-tint'), /z-index:\s*-1/);
    assert.match(rule('.more-tint'), /pointer-events:\s*none/);
    assert.match(month, /tint\.style\.backgroundColor = getComputedStyle\(cell\)\.backgroundColor;/);
    assert.match(month, /cell\.querySelectorAll\('\.fc-daygrid-day-bg \.fc-daygrid-bg-harness'\)/);
  });

  test('long names end with "…"; a long list scrolls inside the box', () => {
    assert.match(rule('.fc .week-items .fc-event-title,\n.fc .more-box .fc-event-title'), /text-overflow:\s*ellipsis/);
    assert.match(rule('.fc .more-box .fc-popover-body'), /overflow-y:\s*auto/);
    assert.match(rule('.fc .more-box .fc-popover-body'), /min-width:\s*0/);
  });

  test('a press on its empty space does not start a new event; a press on a bar still drags it', () => {
    assert.match(month, /target\.closest\?\.\('\.fc-more-popover'\) && !target\.closest\('\.fc-event'\)/);
  });

  test('the week column\'s box lists only the items from where the cell stopped', () => {
    assert.match(month, /onClick=\{\(\) => onMore\(fit, false\)\}/);
    assert.match(month, /onKeyDown=\{\(e\) => e\.key === 'Enter' && onMore\(fit, true\)\}/);
    assert.match(month, /itemsOf\(openWeek\.sunday\)\.slice\(openWeek\.fit\)\.map\(drawItem\)/);
  });
});

describe('the "+N" box: when it closes', () => {
  test('one at a time; a new month, a new size, printing and a reload close it', () => {
    const click = month.slice(month.indexOf('moreLinkClick='), month.indexOf("return 'popover';"));
    assert.match(click, /closeDayBox\(\);\s*setOpenWeek\(null\);/);
    assert.match(month, /onMore=\{\(fit, byKeyboard\) => \{\s*closeDayBox\(\);/);
    assert.match(month, /datesSet=\{[\s\S]*?closeBoxes\(\);\s*\}\}/);
    assert.match(month, /window\.addEventListener\('resize', resize\)/);
    assert.match(month, /closeDayBox\(\);\s*flushSync\(\(\) => \{\s*setPrinting\(forPrint\);/);
    assert.match(month, /useEffect\(\(\) => \{\s*reopen\.current = null;\s*closeBoxesRef\.current\(\);\s*\}, \[refreshKey\]\);/);
  });

  test('it stays open behind an event\'s details - unless the calendar was loaded again (a save)', () => {
    assert.match(month, /if \(dialogOpen\(\)\) \{\s*reopen\.current = \{ day: open\.day, key: currentKey\.current/);
    assert.match(month, /if \(!again \|\| again\.key !== currentKey\.current\) return;/);
    // The week column's box ignores presses and Esc while a window is open.
    assert.match(month, /const press = \(e: Event\) => \{\s*if \(dialogOpen\(\)\) return;/);
    assert.match(month, /e\.key === 'Escape' && !dialogOpen\(\) && closeWeek\(openWeek\.sunday, true\)/);
  });

  test('print is unchanged: every event on paper, no "+N", no box', () => {
    // (The week of the switch never limits a day, on screen or paper: see week-view.test.ts.)
    assert.match(month, /dayMaxEvents=\{week \? false : dayMaxEventsFor\(printing\)\}/);
    assert.match(css, /\.week-popover-layer \{\s*display: none !important;/);
  });
});
