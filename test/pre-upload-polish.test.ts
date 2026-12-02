// SharePoint version only: the polish before uploading 1.7. (A) one wording for a number of days,
// "יומיים" for two, everywhere (dates.ts daysText). (B) the occupancy graph's new-stay bubble asks
// "לסגור בלי לשמור?" on Escape or a press outside once something was chosen in it. (C) in the compare
// view a deleted stay over a gap is drawn above it, so the two labels do not cover each other. (D) a
// date range (.dnum) never breaks in the graph's bubbles.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { describe, test } from 'node:test';
import { confirmClose, DISCARD_QUESTION } from '../client/src/closing.ts';
import { daysText } from '../client/src/dates.ts';
import { rangeLabel } from '../client/src/listView.ts';
import { daysText as graphDaysText, holeKey, newStayChosen, stackedMarks } from '../client/src/occupancyGraph.ts';
import type { Hole } from '../client/src/occupancyRules.ts';
import type { Stay } from '../client/src/types.ts';
import { readComponent } from './source.ts';

const flat = (text: string) => text.replace(/\s+/g, ' ');
/** A file of client/src (a screen split over several files: all of them, see PARTS), on one line. */
const read = async (file: string) => flat(readComponent(file));

let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('pre-upload polish of 1.7 (SharePoint version)', () => {
  test('a number of days: "יום אחד", "יומיים", "N ימים" - one helper, the graph and the list use it', () => {
    assert.deepEqual([1, 2, 3, 10].map(daysText), ['יום אחד', 'יומיים', '3 ימים', '10 ימים']);
    assert.equal(graphDaysText, daysText);
    assert.equal(rangeLabel('2026-10-11', '2026-10-12'), '11/10/2026 – 12/10/2026 · יומיים');
    assert.equal(rangeLabel('2026-10-11', '2026-10-13'), '11/10/2026 – 13/10/2026 · 3 ימים');
  });

  test('no other place writes "N ימים" by hand', async () => {
    const files = ['occupancyGraph.ts', 'OccupancyGraph.tsx', 'listView.ts', 'legend.ts', 'StayDetails.tsx', 'YearTimeline.tsx', 'timelineRows.ts'];
    for (const file of files) {
      const source = await read(file);
      assert.doesNotMatch(source, /\} ימים|'ימים'|days === 2/, file);
    }
  });

  test('the new-stay bubble: something chosen means asking before closing', () => {
    const empty = { start: '2031-02-01', pickFrom: null, unitId: '', length: '', end: '' };
    // The start that follows the previous stay was not chosen by the user.
    assert.equal(newStayChosen(empty), false);
    assert.equal(newStayChosen({ ...empty, start: '', pickFrom: '2031-01-05' }), false);
    // A start picked by the user, a מסגרת, a length, an end date - each one is a choice.
    assert.equal(newStayChosen({ ...empty, start: '2031-01-09', pickFrom: '2031-01-05' }), true);
    assert.equal(newStayChosen({ ...empty, unitId: 'A1' }), true);
    assert.equal(newStayChosen({ ...empty, unitId: 'A1', length: 'month' }), true);
    assert.equal(newStayChosen({ ...empty, unitId: 'A1', length: 'other', end: '2031-03-01' }), true);
  });

  test('closing asks "לסגור בלי לשמור?" only when something was chosen; cancelling keeps it open', () => {
    const asked: string[] = [];
    let closed = 0;
    const close = () => { closed += 1; };
    confirmClose(false, close, (question) => { asked.push(question); return false; });
    assert.deepEqual([closed, asked.length], [1, 0]);
    confirmClose(true, close, (question) => { asked.push(question); return false; });
    assert.deepEqual([closed, asked], [1, [DISCARD_QUESTION]]);
    confirmClose(true, close, () => true);
    assert.equal(closed, 2);
    assert.equal(DISCARD_QUESTION, 'לסגור בלי לשמור?');
  });

  test('the windows of a new stay and of an edit wire Escape and a click on the dimmed page through the question; the bubbles do not ask', async () => {
    const source = await read('OccupancyGraph.tsx');
    // A new stay asks once something was chosen, an edit once something changed.
    assert.match(source, /<StayDialog title=\{`שיבוץ חדש ב\$\{quotedSpace\(space\.name\)\}`\} dirty=\{newStayChosen\(b\)\} onClose=\{close\}>/);
    assert.match(source, /<StayDialog title=\{title\} dirty=\{changed\} onClose=\{close\}>/);
    assert.match(source, /const dismiss = \(\) => confirmClose\(dirty, onClose\);/);
    assert.match(source, /if \(e\.key !== 'Escape'\) return; e\.preventDefault\(\); dismiss\(\);/);
    // The bubbles left (details, confirm, "אי אפשר") close at once, without a question.
    assert.match(source, /if \(!bubble \|\| inWindow\(bubble\)\) return; const outside = \(e: PointerEvent\) => \{ if \(!bubbleRef\.current \|\| bubbleRef\.current\.contains\(e\.target as Node\)\) return; setBubble\(null\); \};/);
    assert.equal(source.split('confirmClose(').length - 1, 1);
  });
  test('a deleted stay over a gap: both are stacked; apart, or in another space, they are not', () => {
    const removed = stay({ id: 'gone', start: '2031-03-01', end: '2031-03-31' });
    const other = stay({ id: 'far', start: '2031-06-01', end: '2031-06-30' });
    const elsewhere = stay({ id: 'south1', spaceId: 'south', start: '2031-03-01', end: '2031-03-31' });
    const changed = stay({ id: 'was1', start: '2031-03-01', end: '2031-03-31' });
    const gaps: Hole[] = [
      { spaceId: 'north', from: '2031-03-10', to: '2031-03-31' },
      { spaceId: 'north', from: '2031-09-01', to: '2031-09-10' },
    ];
    const ghosts = [
      { kind: 'del' as const, stay: removed },
      { kind: 'del' as const, stay: other },
      { kind: 'del' as const, stay: elsewhere },
      { kind: 'was' as const, stay: changed },
    ];
    const { ghostIds, gapKeys } = stackedMarks(ghosts, gaps);
    assert.deepEqual([...ghostIds], ['gone']);
    assert.deepEqual([...gapKeys], [holeKey(gaps[0])]);
    // One common day is enough.
    const edge = stackedMarks([{ kind: 'del', stay: stay({ id: 'edge', start: '2031-03-31', end: '2031-04-10' }) }], gaps);
    assert.deepEqual([...edge.ghostIds], ['edge']);
    assert.deepEqual(stackedMarks([], gaps).gapKeys.size, 0);
  });

  test('the stacked marks share the row (upper and lower half) and are drawn so', async () => {
    const css = flat(await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8'));
    // The deleted stay one pixel higher and taller, so the "ק" of "נמחק" clears its dashed edge (2560px too).
    assert.match(css, /\.cmp-del\.is-stacked \{ top: 1px; height: 17px; line-height: 13px; \}/);
    assert.match(css, /\.gap-mark\.hole\.is-stacked \{ top: 19px; height: 16px;/);
    const source = await read('OccupancyGraph.tsx');
    assert.match(source, /cmp-del\$\{stacked\.ghostIds\.has\(ghost\.stay\.id\) \? ' is-stacked' : ''\}/);
    assert.match(source, /gap-mark hole\$\{stacked\.gapKeys\.has\(holeKey\(gap\)\) \? ' is-stacked' : ''\}/);
  });

  test('a date range in the graph never breaks (.dnum everywhere, not only in the approve window)', async () => {
    const css = flat(await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8'));
    assert.match(css, /\.dnum \{ font-variant-numeric: tabular-nums; unicode-bidi: isolate; white-space: nowrap; \}/);
    // The new-stay bubble's hint next to "שמירה" keeps its range in one .dnum.
    const source = await read('OccupancyGraph.tsx');
    assert.ok(source.includes('<span className="dnum">{rangeDates({ start, end }, year)}</span>'));
  });
});
