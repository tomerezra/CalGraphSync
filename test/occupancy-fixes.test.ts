// SharePoint version only, "תעסוקה": the occupancy fixes package (2.12). (1) a new stay and editing a
// stay open in a centered window, like an event's; (2) a gap too narrow for its "+" gets a small round
// "+" above the row's edge; (3) narrow gap and deleted-stay marks have hover text; (4) the stacked
// "נמחק" clears its edge; (5) the date ranges of the hover card and the drag card never break; (6) no
// click is lost after "לסגור בלי לשמור?"; (7) a bar dropped on a row with nothing in the year on screen
// never lands before that year (fix round 1: whatever the row holds before or after it); (8) a drag that
// changes nothing opens no confirm, and no "(היה X)" repeats the new value; (9) the stay window fits any
// desktop window (fix round 1); (10) the narrow "+" of the top row and the "+" over a hole (fix round 1).
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { describe, test } from 'node:test';
import {
  applyGesture, dayIn, gestureChanges, gestureRange, rangeDates, movePlacement, MOVE_PAST_YEAR, onBackdrop, pastYearProblem, PLUS_FIT, plusPlace, plusSpots, yearPeriod,
} from '../client/src/occupancyGraph.ts';
import { freeUnits, newStayUnits } from '../client/src/occupancyRules.ts';
import { PICKER_MARGIN, pickerPlace } from '../client/src/dateInput.ts';
import { ADMIN, type Space, type Stay, type Unit } from '../client/src/types.ts';
import { EDITOR } from './sites.ts';
import { cssRule, flat, readComponent } from './source.ts';

const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true });
/** Two branches: T1 > G11, T1 > G12 (T1 owns draft B); T2 > G21 (T2 owns draft C). */
const UNITS: Unit[] = [unit('T1'), unit('G11', 'T1'), unit('G12', 'T1'), unit('T2'), unit('G21', 'T2')];
const SETTINGS = { draftOwners: { B: 'T1', C: 'T2' } };
const space = (id: string, owner: string, classification: Space['classification'] = 'ציבורי'): Space =>
  ({ id, name: id, unitId: owner, classification, active: true });
const SPACES = [space('north', 'G11'), space('south', 'G21'), space('local', 'G11', 'מקומי')];
const RULES = { units: UNITS, spaces: SPACES, settings: SETTINGS };
const admin = { role: ADMIN, unitId: '' };
const editorOf = (unitId: string) => ({ role: EDITOR, unitId });
let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'A', spaceId: 'north', unitId: 'G11', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const graph = flat(readComponent('OccupancyGraph.tsx'));
const dateField = flat(readComponent('DateField.tsx'));
const css = await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8');

describe('(1) a new stay and an edit in a centered window (SharePoint version)', () => {
  test('the new-stay window lists every מסגרת that may come in: the busy ones greyed out, with why', () => {
    const elsewhere = stay({ spaceId: 'south', unitId: 'G12', start: '2031-03-01', end: '2031-06-30' });
    const otherPlan = stay({ plan: 'B', spaceId: 'south', unitId: 'G21', start: '2031-03-01', end: '2031-06-30' });
    const list = [elsewhere, otherPlan];
    const chips = newStayUnits(admin, RULES, list, 'A', 'north', '2031-03-12');
    assert.deepEqual(chips.map((chip) => [chip.id, chip.busy]), [
      ['T1', ''], ['G11', ''], ['G12', "G12 כבר ב'south' עד 30.06"], ['T2', ''], ['G21', ''],
    ]);
    // The free ones are exactly those offered before (freeUnits); the day after the stay ends, G12 is free too.
    assert.deepEqual(chips.filter((chip) => !chip.busy).map((chip) => chip.id), freeUnits(admin, RULES, list, 'A', 'north', '2031-03-12').map((one) => one.id));
    assert.equal(newStayUnits(admin, RULES, list, 'A', 'north', '2031-07-01').find((chip) => chip.id === 'G12')?.busy, '');
    // Who may place, and what the space lets in, as before: an editor of T1 in draft B sees the מסגרות beneath T1 only;
    // a "מקומי" space of G11 lets in its own branch only; an inactive space none.
    assert.deepEqual(newStayUnits(editorOf('T1'), RULES, list, 'B', 'north', '2031-03-12').map((chip) => chip.id), ['G11', 'G12']);
    assert.deepEqual(newStayUnits(admin, RULES, list, 'A', 'local', '2031-03-12').map((chip) => chip.id),
      freeUnits(admin, RULES, [], 'A', 'local', '2031-03-12').map((one) => one.id));
    assert.deepEqual(newStayUnits(null, RULES, list, 'A', 'north', '2031-03-12'), []);
    const inactive = { ...RULES, spaces: [{ ...SPACES[0], active: false }, ...SPACES.slice(1)] };
    assert.deepEqual(newStayUnits(admin, inactive, list, 'A', 'north', '2031-03-12'), []);
  });

  test('the graph draws the two windows instead of their bubbles; the other bubbles stay', () => {
    assert.match(graph, /const openWindow = stayDialog\(view, bubbleError, errorLine\);/);
    assert.match(graph, /\{openWindow\} \{visibleBubble && !inWindow\(bubble\) && \(/);
    assert.match(graph, /export const inWindow = \(bubble: Bubble \| null\) => bubble\?\.kind === 'new' \|\| bubble\?\.kind === 'edit';/);
    assert.match(graph, /if \(bubble\?\.kind !== 'new' && bubble\?\.kind !== 'edit'\) return null;/);
    // The bubbles keep the details, the confirm line and "אי אפשר".
    assert.match(graph, /return stay \? detailsContent\(g, stay, bubble\.asking\) : null; \} if \(inWindow\(bubble\)\) return null; if \(bubble\.kind === 'confirm'\) return confirmContent\(g, bubble\.gesture\);/);
    // A centered <dialog> shown with showModal, as an event's window: its title and ×.
    assert.match(graph, /<dialog ref=\{ref\} className="modal"/);
    assert.match(graph, /dialog\.showModal\(\);/);
    assert.match(graph, /<header> <h2>\{title\}<\/h2> <button type="button" className="close" aria-label="סגירה" onClick=\{onClose\}>×<\/button> <\/header>/);
  });

  test('the new-stay window: its title, the line under it, the chips staying after a choice, the steps, the summary and the buttons', () => {
    assert.match(graph, /title=\{`שיבוץ חדש ב\$\{quotedSpace\(space\.name\)\}`\}/);
    assert.match(graph, /מתחיל <b className="dnum">\{shortDate\(start\)\}<\/b>\{prev && <> – מיד אחרי \{swatch\(prev\.unitId\)\}<b>\{unitName\(prev\)\}<\/b><\/>\} \{limit && <> · המרחב פנוי עד <span className="dnum">\{shortDate\(limit\)\}<\/span><\/>\}/);
    assert.match(graph, /\{hadPrev \? 'השיבוץ הקודם כבר הסתיים – בוחרים תאריך התחלה, מהיום והלאה\.' : 'אין שיבוץ קודם במרחב – בוחרים תאריך התחלה\.'\}/);
    assert.match(graph, /<span className="b-lbl">1\. מי נכנסת\? \(מ־\{shortDate\(start\)\}; תפוסות באפור\)<\/span>/);
    // The chips stay on screen once one is chosen (it is highlighted); a busy one is greyed out with why.
    assert.match(graph, /className=\{chip\.id === chosen \? 'is-on' : undefined\} aria-pressed=\{chip\.id === chosen\} disabled=\{!choose \|\| !!chip\.busy\}/);
    assert.doesNotMatch(graph, /החלפת מסגרת|c-chosen/);
    assert.match(graph, /<span className="len-l">2\. כמה זמן\? <span className="req">\*<\/span><\/span>/);
    // Before a מסגרת is chosen the lengths are shown greyed out.
    assert.match(graph, /\(\['weeks7', 'months4'\] as DurationKind\[\]\)\.map\(\(kind\) => <button key=\{kind\} type="button" disabled>\{DURATION_LABEL\[kind\]\}<\/button>\)/);
    assert.match(graph, /<p className="b-out sd-sum">/);
    assert.match(graph, /hint = !b\.unitId \? 'בוחרים מסגרת ואורך' : !end \? 'בוחרים אורך' : '';/);
    assert.match(graph, /disabled=\{!ready \|\| busy\} onClick=\{\(\) => void save\(\(\) => createStay\(\{ plan, spaceId: space\.id, unitId: b\.unitId, start, end \}\)\)\} > שמירה <\/button> <button type="button" onClick=\{close\}>ביטול<\/button>/);
  });

  test('the edit window: its title and line, the confirm box without the summary line, "ביטול" back to the details; a read-only copy with "סגירה"', () => {
    assert.match(graph, /const title = `עריכת שיבוץ ב\$\{quotedSpace\(spaceName\(stay\.spaceId\)\)\}`;/);
    assert.match(graph, /\{swatch\(stay\.unitId\)\}<b>\{unitName\(stay\)\}<\/b> · \{spaceName\(stay\.spaceId\)\} · <span className="dnum">\{stayRange\(stay, year\)\}<\/span>/);
    // The line of what it will be is hidden while "לשמור את השינוי?" lists the change.
    assert.match(graph, /\{datesValid && \(problem \|\| !changed\) && \(/);
    assert.match(graph, /\{!problem && changed && \( <div className="b-confirm"> <p>לשמור את השינוי\?<\/p>/);
    assert.match(graph, /title=\{!problem && !changed \? 'לא שונה דבר' : undefined\} onClick=\{\(\) => saveEdit\(stay, b\)\} > שמירה <\/button> <button type="button" onClick=\{back\}>ביטול<\/button>/);
    assert.match(graph, /const back = \(\) => setBubble\(\{ kind: 'details', stayId: stay\.id, asking: false \}\);/);
    // An editor's copy from another draft: shown, not changed.
    assert.match(graph, /if \(copiedReadOnly\(stay, who\)\) \{/);
    assert.match(graph, /<p className="read-note">\{copiedNote\(stay, admin\)\}<\/p> <footer className="actions"><button type="button" onClick=\{close\}>סגירה<\/button><\/footer>/);
    assert.match(graph, /\{unitChips\(g, chips, stay\.unitId, null\)\}/);
  });

  test('the look: 700px wide, the calendar may hang over the edge, the reasons in two columns, the buttons under a line', () => {
    assert.match(cssRule(css, '.modal:has(.stay-dialog)'), /width: min\(700px, calc\(100vw - 32px\)\);[\s\S]*overflow: visible;/);
    assert.match(cssRule(css, '.stay-dialog .len-why'), /columns: 2;/);
    assert.match(cssRule(css, '.modal .stay-dialog .actions'), /border-top: 1px solid var\(--border\);/);
    // "עד תאריך" with a red "*" of its own, on the same line (a block label).
    assert.match(cssRule(css, '.stay-dialog .sd-end .typed-field > label'), /display: block;/);
    assert.match(cssRule(css, '.stay-dialog .sd-end .typed-field > label::after'), /content: ' \*';\s*color: #cf222e;/);
    assert.match(graph, /<DateField label="עד תאריך" value=\{cutAtYear \? end : b\.end\} min=\{start\} max=\{yearEndOf\(start\)\} openOn=\{start\} required/);
    // The bubble rules that only served the two (the edit bubble's width, the chips' own scroll) are gone.
    assert.doesNotMatch(css, /\.bub:has\(\.b-dates\)|\.bub \.req/);
  });
});

describe('(6) no click is lost after "לסגור בלי לשמור?" (SharePoint version)', () => {
  const box = { left: 100, right: 800, top: 50, bottom: 600 };

  test('a click on the dimmed page: outside the window, on the window\'s own element', () => {
    assert.equal(onBackdrop(box, 50, 300, true), true);
    assert.equal(onBackdrop(box, 900, 300, true), true);
    assert.equal(onBackdrop(box, 400, 20, true), true);
    assert.equal(onBackdrop(box, 400, 700, true), true);
    // Inside the window (its padding too), or on anything in it - a date field's calendar hanging over its edge.
    assert.equal(onBackdrop(box, 400, 300, true), false);
    assert.equal(onBackdrop(box, 50, 300, false), false);
  });

  test('the question is asked on the click itself (pressed and let go on the dimmed page): nothing swallows a later click', () => {
    assert.match(graph, /onPointerDown=\{\(e\) => \{ pressedOutside\.current = outside\(e\); \}\}/);
    assert.match(graph, /onClick=\{\(e\) => \{ const pressed = pressedOutside\.current; pressedOutside\.current = false; if \(pressed && outside\(e\)\) dismiss\(\); \}\}/);
    assert.doesNotMatch(graph, /swallow|addEventListener\('click'/);
    assert.doesNotMatch(graph, /setTimeout\([^)]*removeEventListener/);
    // × closes at once, as the bubble's did.
    assert.match(graph, /aria-label="סגירה" onClick=\{onClose\}>×/);
  });
});

describe('(2) the "+" of a narrow gap (SharePoint version)', () => {
  const { from, to, totalDays } = yearPeriod(2031);
  const a = stay({ start: '2031-01-01', end: '2031-02-28' });
  const b = stay({ start: '2031-03-04', end: '2031-05-31' });
  const c = stay({ start: '2031-07-01', end: '2031-12-20' });
  const spots = plusSpots([a, b, c]);

  test('narrower on screen than the "+" needs: by the gap\'s days and the track\'s width', () => {
    assert.equal(PLUS_FIT, 28);
    // 3 days at 1280px (a track of ~1080px: ~9px) - narrow; 30 days - not; the last gap (11 days to the year's end) at 1080px: ~33px - not.
    const [gap3, gap30, last] = spots.map((spot) => plusPlace(spot, from, to, totalDays, 1080)!);
    assert.deepEqual([gap3.startDay, gap3.days, gap3.narrow], ['2031-03-01', 3, true]);
    assert.deepEqual([gap30.startDay, gap30.days, gap30.narrow], ['2031-06-01', 30, false]);
    assert.deepEqual([last.startDay, last.days, last.narrow], ['2031-12-21', 11, false]);
    // Over the gap's middle (days from the year's first day).
    assert.equal(gap3.middle, 59 + 1.5);
    // At 1920px (a track of ~1720px) 3 days are still narrow (~14px), 6 not (~28px); unmeasured - never narrow.
    assert.equal(plusPlace(spots[0], from, to, totalDays, 1720)!.narrow, true);
    const six = plusSpots([a, stay({ start: '2031-03-07', end: '2031-03-31' })])[0];
    assert.equal(plusPlace(six, from, to, totalDays, 1720)!.narrow, false);
    assert.equal(plusPlace(spots[0], from, to, totalDays, 0)!.narrow, false);
  });

  test('the row draws it round, above the row\'s edge and the handles, over the middle; the track\'s width is measured as it changes', () => {
    assert.match(graph, /className=\{place\.narrow \? `c-plus is-narrow\$\{first \? ' at-bottom' : ''\}` : 'c-plus'\} style=\{\{ insetInlineStart: place\.narrow \? percent\(place\.middle\) : `calc\(\$\{percent\(offsetOf\(startDay\)\)\} \+ 3px\)` \}\}/);
    const rule = cssRule(css, '.c-plus.is-narrow');
    for (const part of ['top: -7px;', 'z-index: 5;', 'width: 18px;', 'height: 18px;', 'margin-inline-start: -9px;', 'border-radius: 50%;', 'box-shadow: 0 1px 3px rgb(0 0 0 / 0.25);']) {
      assert.ok(rule.includes(part), part);
    }
    // Above the drag handles (z-index 4).
    assert.match(cssRule(css, '.h-border,\n.h-edge'), /z-index: 4;/);
    assert.match(graph, /const observer = new ResizeObserver\(\(\) => setTrackWidth\(track\.getBoundingClientRect\(\)\.width\)\); observer\.observe\(track\); return \(\) => observer\.disconnect\(\);/);
  });
});

describe('(3)-(5) narrow marks on hover, the stacked "נמחק", dates that never break (SharePoint version)', () => {
  test('the gap marks and a deleted stay with no bar under it have hover text', () => {
    assert.match(graph, /title=\{`רווח \$\{daysText\(days\)\} · \$\{shortDate\(gap\.from\)\}–\$\{shortDate\(gap\.to\)\}`\}/);
    assert.match(graph, /title=\{`חור \$\{shortDate\(gap\.from\)\}–\$\{shortDate\(gap\.to\)\} – יש למלא לפני אישור`\}/);
    assert.match(graph, /const covers = list\.some\(\(stay\) => daysOverlap\(stay, ghost\.stay\)\);/);
    assert.match(graph, /title=\{covers \? undefined : `\$\{unitName\(ghost\.stay\)\} · נמחק · \$\{stayRange\(ghost\.stay, year\)\}`\}/);
    // The marks take the pointer so the hover text shows: a gap always (it never lies over a bar), a deleted stay only with no bar under it.
    assert.doesNotMatch(cssRule(css, '.gap-mark'), /pointer-events: none/);
    assert.match(cssRule(css, '.cmp-ghost'), /pointer-events: none;/);
    assert.match(cssRule(css, '.cmp-del.has-title'), /pointer-events: auto;/);
  });

  test('the stacked "נמחק" is a pixel taller, its text clear of the dashed edge', () => {
    assert.match(cssRule(css, '.cmp-del.is-stacked'), /top: 1px;\s*height: 17px;\s*line-height: 13px;/);
    // Still above the gap's half (from 19px).
    assert.match(cssRule(css, '.gap-mark.hole.is-stacked'), /top: 19px;/);
  });

  test('the date range of the hover card and the dates of the drag card are in .dnum', () => {
    assert.match(graph, /<div><span className="dnum">\{showDateRange\(stay\.start, stay\.end\)\}<\/span> · \{daysText\(daysOf\(stay\)\)\}<\/div>/);
    assert.match(graph, /\{unitName\(first\)\} עד <span className="dnum">\{dayIn\(first\.end, year\)\}<\/span> · \{unitName\(second\)\} מ־<span className="dnum">\{dayIn\(second\.start, year\)\}<\/span>/);
    assert.match(graph, /if \(gesture\.type === 'end'\) return <>\{unitName\(first\)\} עד <span className="dnum">\{dayIn\(first\.end, year\)\}<\/span>/);
    assert.match(graph, /if \(gesture\.type === 'start'\) return <>\{unitName\(first\)\} מ־<span className="dnum">\{dayIn\(first\.start, year\)\}<\/span>/);
    assert.match(graph, /<span className="dnum">\{gestureRange\(gesture, year\)\}<\/span> · \{gesture\.fitted \? 'ממלא את הרווח' : 'אחרי השיבוץ האחרון'\}/);
  });
});

describe('(7) a bar dropped on a row with nothing of the year on screen before the drop (SharePoint version)', () => {
  const year = yearPeriod(2031);
  const names: Record<string, string> = { north: 'צפון', south: 'דרום' };
  const spaceName = (id: string) => names[id] ?? '';
  const moved = stay({ spaceId: 'south', start: '2031-03-01', end: '2031-03-20' });

  test('only later stays there: the time from the year\'s first day up to the first of them is the gap it fills', () => {
    const later = stay({ spaceId: 'north', start: '2032-04-01', end: '2032-06-30' });
    const placed = movePlacement(moved, [later], '2031-05-10', year);
    // Cut at 31.12: a stay never runs into the next year.
    assert.deepEqual(placed, { start: '2031-01-01', end: '2031-12-31', fitted: true });
    const gesture = { type: 'move' as const, id: moved.id, spaceId: 'north', ...placed };
    assert.equal(pastYearProblem([moved, later], gesture, year.to, spaceName), '');
    // Before, it went after the last stay, in a later year, and said there was no room.
    const old = { type: 'move' as const, id: moved.id, spaceId: 'north', ...movePlacement(moved, [later], '2031-05-10') };
    assert.equal(pastYearProblem([moved, later], old, year.to, spaceName), MOVE_PAST_YEAR('צפון'));
  });

  test('a stay before the year and one after: from the year\'s first day up to the later one; a stay this year after the drop: from the year\'s first day up to it', () => {
    const before = stay({ spaceId: 'north', start: '2030-01-01', end: '2030-06-30' });
    const after = stay({ spaceId: 'north', start: '2032-04-01', end: '2032-06-30' });
    assert.deepEqual(movePlacement(moved, [before, after], '2031-05-10', year), { start: '2031-01-01', end: '2031-12-31', fitted: true });
    const inYear = stay({ spaceId: 'north', start: '2031-10-01', end: '2031-12-31' });
    assert.deepEqual(movePlacement(moved, [inYear], '2031-05-01', year), { start: '2031-01-01', end: '2031-09-30', fitted: true });
    assert.deepEqual(movePlacement(moved, [before, inYear], '2031-05-01', year), { start: '2031-01-01', end: '2031-09-30', fitted: true });
    // Dropped after a stay of this year: after the last stay, as before.
    assert.deepEqual(movePlacement(moved, [inYear], '2031-12-31', year), { start: '2032-01-01', end: '2032-01-20', fitted: false });
    const early = stay({ spaceId: 'north', start: '2031-01-01', end: '2031-02-28' });
    assert.deepEqual(movePlacement(moved, [early, inYear], '2031-05-01', year), { start: '2031-03-01', end: '2031-09-30', fitted: true });
  });

  test('only stays of an earlier year: from the year\'s first day (or the day after the last of them), as long as the bar', () => {
    // Only May-Oct of the year before: before, it went from 1.11 of that year (in the past).
    const last = stay({ spaceId: 'north', start: '2030-05-01', end: '2030-10-31' });
    assert.deepEqual(movePlacement(moved, [last], '2031-06-15', year), { start: '2031-01-01', end: '2031-01-20', fitted: false });
    assert.equal(movePlacement(moved, [last], '2031-06-15').start, '2030-11-01');
    // One that ends on the year's last day before: the next day is the year's first.
    const toEnd = stay({ spaceId: 'north', start: '2030-05-01', end: '2030-12-31' });
    assert.deepEqual(movePlacement(moved, [toEnd], '2031-03-01', year), { start: '2031-01-01', end: '2031-01-20', fitted: false });
    // One that runs into the year counts as this year's: after it, as before.
    const into = stay({ spaceId: 'north', start: '2030-11-01', end: '2031-02-15' });
    assert.deepEqual(movePlacement(moved, [into], '2031-06-15', year), { start: '2031-02-16', end: '2031-03-07', fitted: false });
  });

  test('a row with no stays at all: the bar\'s own days, from the year\'s first day at the earliest', () => {
    assert.deepEqual(movePlacement(moved, [], '2031-08-01', year), { start: '2031-03-01', end: '2031-03-20', fitted: false });
    const fromLastYear = stay({ spaceId: 'south', start: '2030-12-20', end: '2031-01-10' });
    assert.deepEqual(movePlacement(fromLastYear, [], '2031-08-01', year), { start: '2031-01-01', end: '2031-01-22', fitted: false });
    // Without the year on screen: its own days, cut at 31.12 of the year it starts in.
    assert.deepEqual(movePlacement(fromLastYear, [], '2031-08-01'), { start: '2030-12-20', end: '2030-12-31', fitted: false });
  });

  test('the drag gives it the year on screen', () => {
    assert.match(graph, /\.\.\.movePlacement\(stay, targetRow, dayAt\(targetTrack, e\.clientX, first, total\), \{ from: first, to: last \}\) \};/);
    assert.match(graph, /live\.current = \{ planStays, from, to, totalDays,/);
  });
});

describe('(8) a drag that changes nothing (SharePoint version)', () => {
  const first = stay({ start: '2031-09-01', end: '2031-10-31' });
  const second = stay({ start: '2031-11-01', end: '2031-12-31' });
  const row = [first, second];

  test('what changes nothing: the same border day, an end already at 31.12, the same start', () => {
    assert.equal(gestureChanges(row, { type: 'border', first: first.id, second: second.id, date: '2031-11-01' }), false);
    assert.equal(gestureChanges(row, { type: 'border', first: first.id, second: second.id, date: '2031-11-05' }), true);
    assert.equal(gestureChanges(row, { type: 'end', id: second.id, end: '2031-12-31' }), false);
    assert.equal(gestureChanges(row, { type: 'end', id: second.id, end: '2031-12-30' }), true);
    assert.equal(gestureChanges(row, { type: 'start', id: first.id, start: '2031-09-01' }), false);
    assert.equal(gestureChanges(row, { type: 'move', id: first.id, spaceId: 'south', start: first.start, end: first.end, fitted: false }), true);
    assert.equal(gestureChanges(row, { type: 'end', id: 'gone', end: '2031-12-31' }), false);
    assert.equal(applyGesture(row, { type: 'end', id: second.id, end: '2031-12-31' })[0].after.end, second.end);
  });

  test('letting go opens no confirm then; "(היה X)" only when X is not the new value; "אישור" waits for a change', () => {
    const up = graph.slice(graph.indexOf('function up()'), graph.indexOf("window.addEventListener('pointermove'"));
    assert.match(up, /if \(!current\.gesture\) return; \/\/ [^\n]*? if \(!gestureChanges\(live\.current\.planStays, current\.gesture\)\) return; if \(current\.pastYear\)/);
    assert.match(graph, /const was = \(old: string, now: string\) => old !== now && <span className="muted"> \(היה <span className="dnum">\{old\}<\/span>\)<\/span>;/);
    assert.match(graph, /\{was\(day\(stay\.end\), day\(gesture\.end\)\)\}/);
    assert.match(graph, /\{was\(day\(stay\.start\), day\(gesture\.start\)\)\}/);
    assert.match(graph, /\{was\(day\(first\.end\), day\(addDays\(gesture\.date, -1\)\)\)\}/);
    assert.match(graph, /\{was\(day\(second\.start\), day\(gesture\.date\)\)\}/);
    // Every "(היה" on screen: the helper, the move line (a move always changes the space), and the edit
    // window's two (each shown only when that part changed).
    assert.equal(graph.split('"> (היה ').length - 1, 4);
    assert.match(graph, /\{b\.unitId !== stay\.unitId && \( <li>מסגרת:/);
    assert.match(graph, /\{datesChanged && \( <li> תאריכים:/);
    assert.match(graph, /disabled=\{busy \|\| !changes\} title=\{changes \? undefined : 'לא שונה דבר'\} onClick=\{\(\) => saveGesture\(gesture\)\}/);
  });
});

describe('(9) the stay window fits any desktop window; its calendar is never cut (SharePoint version)', () => {
  test('at most the window\'s height, at a fixed top; the body scrolls, the title, the confirm box and the buttons stay in view', () => {
    const dialog = cssRule(css, '.modal:has(.stay-dialog)');
    assert.match(dialog, /max-height: calc\(100vh - 32px\);/);
    // A fixed top (not centred): growing as a chip is chosen does not move it up.
    assert.match(dialog, /margin-block: 16px auto;/);
    assert.match(cssRule(css, '.modal:has(.stay-dialog) > article'), /display: flex;\s*flex-direction: column;\s*max-height: calc\(100vh - 32px - 2px\);/);
    assert.match(cssRule(css, '.stay-dialog'), /display: flex;\s*flex-direction: column;\s*min-height: 0;/);
    assert.match(cssRule(css, '.stay-dialog > *'), /flex: none;/);
    const body = cssRule(css, '.stay-dialog > .sd-body');
    for (const part of ['flex: 0 1 auto;', 'min-height: 0;', 'overflow-y: auto;']) assert.ok(body.includes(part), part);
    // Each window: what is chosen inside the body; the confirm box, the errors and the buttons after it.
    assert.match(graph, /<div className="sd-body"> \{context\} \{body\} <\/div> \{problem && errorLine\(problem\)\} \{saveError\} <footer className="actions">/);
    assert.match(graph, /\{daysText\(daysOf\(b\)\)\} <\/p> \)\} <\/div> \{problem && errorLine\(problem\)\} \{!problem && changed && \( <div className="b-confirm">/);
    assert.match(graph, /\{readDate\('עד תאריך', stay\.end\)\} <\/div> <\/div> <p className="read-note">/);
  });

  test('a calendar in the scrolling body is drawn over the window, upward when there is no room below', () => {
    const size = { width: 260, height: 300 };
    const view = { width: 1280, height: 800 };
    // Room below: under the field, its right edge on the field's.
    assert.deepEqual(pickerPlace({ left: 600, right: 800, top: 200, bottom: 232 }, size, view), { top: 236, left: 540, up: false });
    // "עד תאריך" low in a 1280x800 window: upward, wholly in the window.
    const low = pickerPlace({ left: 600, right: 800, top: 640, bottom: 672 }, size, view);
    assert.deepEqual(low, { top: 336, left: 540, up: true });
    assert.ok(low.top + size.height <= view.height - PICKER_MARGIN);
    // No room either way: as low as fits, never past the top.
    assert.deepEqual(pickerPlace({ left: 600, right: 800, top: 200, bottom: 232 }, size, { width: 1280, height: 400 }), { top: 92, left: 540, up: false });
    // A field near the window's left edge: from the field's left edge; never past the right edge.
    assert.equal(pickerPlace({ left: 20, right: 220, top: 200, bottom: 232 }, size, view).left, 20);
    assert.equal(pickerPlace({ left: 1100, right: 1300, top: 200, bottom: 232 }, size, view).left, 1280 - 8 - 260);
    // The field: fixed only inside a stay window's body (other windows keep their calendar as before), placed again as it scrolls or changes size.
    assert.match(dateField, /if \(field && picker\.closest\('\.sd-body'\)\) \{/);
    assert.match(dateField, /setFixed\(\{ position: 'fixed', top, left, right: 'auto', bottom: 'auto' \}\);/);
    assert.match(dateField, /window\.addEventListener\('scroll', place, true\);/);
    assert.match(dateField, /observer\.disconnect\(\); window\.removeEventListener\('scroll', place, true\); window\.removeEventListener\('resize', place\);/);
    assert.match(dateField, /style=\{fixed \?\? undefined\}/);
  });
});

describe('(10) the narrow "+" in the top row, and the "+" over a hole (SharePoint version)', () => {
  test('in the top row (under the pinned head) the narrow "+" sits on the row\'s bottom edge, drawn above the next row', () => {
    assert.match(graph, /\{spaces\.map\(\(space, index\) => row\(view, space, index === 0\)\)\}/);
    assert.match(graph, /className=\{place\.narrow \? `c-plus is-narrow\$\{first \? ' at-bottom' : ''\}` : 'c-plus'\}/);
    assert.match(cssRule(css, '.c-plus.is-narrow.at-bottom'), /top: auto;\s*bottom: -7px;/);
    // Above the next row's track (z-index 1), below the sticky labels (3) and the pinned head (4).
    assert.match(cssRule(css, '.yt-track:has(> .c-plus.at-bottom)'), /z-index: 2;/);
  });

  test('a "+" over a hole of a draft carries the hole\'s words in its hover text (narrow or not)', () => {
    assert.match(graph, /const hole = isDraft\(plan\) && gapsOf\.find\(\(gap\) => gap\.spaceId === space\.id && gap\.from === startDay\);/);
    assert.match(graph, /title=\{hole \? `חור – יש למלא לפני אישור · \$\{shortDate\(hole\.from\)\}–\$\{shortDate\(hole\.to\)\} · שיבוץ חדש` : `שיבוץ חדש מ־\$\{shortDate\(startDay\)\}`\}/);
  });
});

describe('(11) a range outside the year on screen shows its years and its days (fix round 2, SharePoint version)', () => {
  test('inside the year as before; once it starts or ends outside it, full dates with the count', () => {
    assert.equal(gestureRange({ start: '2026-03-01', end: '2026-03-31' }, 2026), '01.03–31.03');
    // A drop on a row with only next-year stays: the stay kept runs 01.01.2027–31.01.2028.
    assert.equal(gestureRange({ start: '2027-01-01', end: '2028-01-31' }, 2026), '01.01.2027–31.01.2028 · 396 ימים');
    assert.equal(gestureRange({ start: '2026-12-01', end: '2027-01-31' }, 2026), '01.12.2026–31.01.2027 · 62 ימים');
    assert.equal(gestureRange({ start: '2025-12-31', end: '2026-01-01' }, 2026), '31.12.2025–01.01.2026 · יומיים');
    assert.equal(rangeDates({ start: '2026-12-01', end: '2027-01-31' }, 2026), '01.12.2026–31.01.2027');
    assert.equal(rangeDates({ start: '2026-03-01', end: '2026-03-31' }, 2026), '01.03–31.03');
    assert.equal(dayIn('2026-05-04', 2026), '04.05');
    assert.equal(dayIn('2028-01-31', 2026), '31.01.2028');
  });
  test('the drag tip, the confirm bubbles and the new-stay summary use them', () => {
    assert.match(graph, /<span className="dnum">\{gestureRange\(gesture, year\)\}<\/span> · \{gesture\.fitted/);
    assert.match(graph, /עד <span className="dnum">\{dayIn\(first\.end, year\)\}<\/span> · \{daysText/);
    assert.match(graph, /מ־<span className="dnum">\{dayIn\(first\.start, year\)\}<\/span> · \{daysText/);
    const bubbles = flat(readComponent('OccupancyBubbles.tsx'));
    assert.match(bubbles, /<span className="dnum">\{gestureRange\(gesture, year\)\}<\/span>/);
    assert.match(bubbles, /<span className="dnum">\{gestureRange\(stay, year\)\}<\/span>\)/);
    assert.match(bubbles, /עד <b className="dnum">\{day\(gesture\.end\)\}<\/b>/);
    assert.match(bubbles, /מ־<b className="dnum">\{day\(gesture\.start\)\}<\/b>/);
    assert.doesNotMatch(bubbles, /shortDate\(gesture/);
    const dialog = flat(readComponent('OccupancyStayDialog.tsx'));
    assert.match(dialog, /<span className="dnum">\{rangeDates\(\{ start, end \}, year\)\}<\/span> · \{daysText/);
  });
});
