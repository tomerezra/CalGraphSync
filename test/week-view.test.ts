// The week inside the monthly calendar (SharePoint version, package 4 stage 4): a "חודש | שבוע"
// switch beside the arrows and "היום" shows one week at the full height, every event of every day
// (no "+N"), long trainings as one bar, the hours on the bars, bigger bars; the address bar keeps it
// (view=week&date=<Sunday>); search, the legend's words, Outlook and print follow the week. The
// layout (screen at 1280 and 1920, a crowded day scrolling under fixed day heads, the printed PDF of a
// quiet and a crowded week on one page) was checked in Chrome; this guards the rules and the logic.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { readUrl, writeUrl, NO_FILTERS, type ViewState } from '../client/src/filters.ts';
import { bulkEvents, bulkFileName } from '../client/src/ics.ts';
import { legendHint } from '../client/src/legend.ts';
import { addDays, toIsoDate } from '../client/src/dates.ts';
import { barHours, isIsoDate, type LongForm, longFormDisplay, monthOfWeek, showLongForm, sundayOf, weekBounds, weekOfMonth, weekTitle } from '../client/src/weekView.ts';
import { folderSite } from './sites.ts';

const read = (name: string) => fs.readFileSync(new URL(`../client/src/${name}`, import.meta.url), 'utf8');
/** Source text with all whitespace collapsed, so a phrase split over lines is still found. */
const flat = (name: string) => read(name).replace(/\s+/g, ' ');
const css = read('styles.css');
const thisSunday = () => sundayOf(toIsoDate(new Date()));

/** The address bar read as the site reads it; `fileOnly` false is the server version. */
function readLink(search: string, fileOnly = true) {
  (globalThis as any).window = { location: { search } };
  try {
    return readUrl(fileOnly);
  } finally {
    delete (globalThis as any).window;
  }
}

/** The address the site writes for this view. */
function writeLink(state: ViewState, filters = NO_FILTERS) {
  let written = '';
  (globalThis as any).window = { location: { pathname: '/calendar.html' }, history: { replaceState: (_: unknown, __: string, url: string) => (written = url) } };
  try {
    writeUrl(filters, state);
    return written;
  } finally {
    delete (globalThis as any).window;
  }
}

describe('the week view: dates (pure)', () => {
  test('the Sunday of any day, and real dates only', () => {
    assert.equal(sundayOf('2026-11-29'), '2026-11-29', 'a Sunday is its own week');
    assert.equal(sundayOf('2026-12-05'), '2026-11-29', 'a Saturday');
    assert.equal(sundayOf('2026-12-01'), '2026-11-29');
    assert.equal(sundayOf('2027-01-01'), '2026-12-27', 'across the year');
    assert.ok(isIsoDate('2026-02-28'));
    assert.ok(!isIsoDate('2026-02-31'));
    assert.ok(!isIsoDate('2026-2-3'));
    assert.ok(!isIsoDate('x'));
  });

  test('month -> week: this week in the current month, else the week of the 1st; week -> month: its Sunday\'s month', () => {
    const today = '2026-11-25';
    assert.equal(weekOfMonth('2026-11', today), '2026-11-22');
    assert.equal(weekOfMonth('2026-12', today), '2026-11-29', '1 December is a Tuesday: its week starts in November');
    assert.equal(weekOfMonth('2026-10', today), '2026-09-27');
    assert.equal(weekOfMonth('2027-03', today), '2027-02-28');
    assert.equal(monthOfWeek('2026-11-29'), '2026-11');
    assert.equal(monthOfWeek('2026-12-06'), '2026-12');
    // Back and forth from December lands on November (the Sunday's month), as decided.
    assert.equal(monthOfWeek(weekOfMonth('2026-12', today)), '2026-11');
  });

  test('the title: the week number as in the week column (week 1 holds 1 January) and its days', () => {
    assert.deepEqual(weekTitle('2026-11-29'), { name: 'שבוע 49', range: '29/11/2026 – 05/12/2026' });
    assert.deepEqual(weekTitle('2026-11-22'), { name: 'שבוע 48', range: '22/11/2026 – 28/11/2026' });
    // The week that holds 1 January is week 1 of the new year.
    assert.deepEqual(weekTitle('2026-12-27'), { name: 'שבוע 1', range: '27/12/2026 – 02/01/2027' });
    assert.equal(weekTitle('2026-12-20').name, 'שבוע 52');
    assert.equal(weekTitle('2026-01-04').name, 'שבוע 2');
    assert.deepEqual(weekBounds('2026-11-29'), { first: '2026-11-29', last: '2026-12-05' });
  });

  test('the hours on a bar: only when the event has them', () => {
    assert.equal(barHours({ startTime: '08:30', endTime: '16:00' }), '08:30–16:00');
    assert.equal(barHours({ startTime: '20:00', endTime: '' }), '20:00');
    assert.equal(barHours({ startTime: '', endTime: '' }), '');
  });
});

describe('the week view: a long training\'s two drawings (pure)', () => {
  test('the week shows the bar, the month the "תחילת/סיום" pair; other events are left alone', () => {
    assert.equal(longFormDisplay('bar', true), 'block');
    assert.equal(longFormDisplay('edges', true), 'none');
    assert.equal(longFormDisplay('bar', false), 'none');
    assert.equal(longFormDisplay('edges', false), 'block');
    const made = (longForm?: LongForm) => {
      const event = { extendedProps: { longForm }, display: 'unset', setProp: (name: string, value: string) => name === 'display' && (event.display = value) };
      return event;
    };
    const events = [made('bar'), made('edges'), made('edges'), made()];
    showLongForm(events, true);
    assert.deepEqual(events.map((event) => event.display), ['block', 'none', 'none', 'unset']);
    showLongForm(events, false);
    assert.deepEqual(events.map((event) => event.display), ['none', 'block', 'block', 'unset']);
  });
});

describe('the week view: the address bar (pure)', () => {
  test('view=week&date=<day> opens the monthly calendar on that day\'s week, its month the Sunday\'s', () => {
    const link = readLink('?view=week&date=2026-12-02&hideCategories=C-1');
    assert.equal(link.view, 'month');
    assert.equal(link.week, '2026-11-29');
    assert.equal(link.month, '2026-11');
    assert.deepEqual(link.filters.hideCategories, ['C-1'], 'the filters are kept');
  });

  test('no date or a broken one: this week; no view=week: the month as before', () => {
    assert.equal(readLink('?view=week').week, thisSunday());
    assert.equal(readLink('?view=week&date=2026-02-31').week, thisSunday());
    assert.equal(readLink('?view=week&date=junk').week, thisSunday());
    const month = readLink('?month=2026-10&date=2026-11-03');
    assert.equal(month.view, 'month');
    assert.equal(month.week, null);
    assert.equal(month.month, '2026-10');
    assert.equal(readLink('?view=year').week, null);
  });

  test('the server version has no week view: view=week is the month', () => {
    const link = readLink('?view=week&date=2026-12-02', false);
    assert.equal(link.view, 'month');
    assert.equal(link.week, null);
  });

  test('written back: view=week and the Sunday (left out for this week, as the current month is)', () => {
    // A Sunday that is never this week's (a fixed date was, once its week came): a week in the past.
    const OTHER = addDays(thisSunday(), -7);
    const base: ViewState = { view: 'month', month: '2026-11', zoom: 'year', week: null };
    assert.equal(writeLink({ ...base, week: OTHER }), `?view=week&date=${OTHER}`);
    assert.equal(writeLink({ ...base, week: thisSunday() }), '?view=week');
    assert.equal(writeLink({ ...base, week: OTHER }, { ...NO_FILTERS, q: 'ים' }), `?q=${encodeURIComponent('ים')}&view=week&date=${OTHER}`);
    // Without a week, and in the other views, as before.
    assert.equal(writeLink({ ...base, month: '2025-01' }), '?month=2025-01');
    assert.equal(writeLink({ ...base, view: 'list', month: '2025-01', week: OTHER }), '?view=list&month=2025-01');
    // Read back, the same week.
    assert.equal(readLink(writeLink({ ...base, week: OTHER })).week, OTHER);
  });

  test('the week is not part of the saved default filter (filters only)', () => {
    assert.doesNotMatch(read('defaultFilter.ts'), /week/i);
  });
});

describe('the week view: the calendar (source rules)', () => {
  const month = flat('MonthCalendar.tsx');
  const app = flat('App.tsx');

  test('"חודש | שבוע" beside the arrows and "היום", SharePoint version only; the views row is unchanged', () => {
    assert.match(month, /start: FILE_ONLY \? `prev,next today \$\{MONTH_VIEW\},\$\{WEEK_VIEW\}` : 'prev,next today'/);
    assert.match(month, /\[MONTH_VIEW\]: \{ text: 'חודש', click: \(\) => onWeekChange\(null\) \}/);
    assert.match(month, /\[WEEK_VIEW\]: \{ text: 'שבוע', click: \(\) => !week && onWeekChange\(weekOfMonth\(initialMonth\)\) \}/);
    assert.match(month, /const WEEK_VIEW = 'dayGridWeek'/);
    // No fifth view: the views a link can open are as they were ("week" is the month view's week).
    for (const view of ['year', 'list', 'places'] as const) assert.equal(readLink(`?view=${view}`).view, view);
    for (const view of ['week', 'day', 'month', '']) assert.equal(readLink(`?view=${view}`).view, 'month', view);
    // And the list itself: a view added to VIEWS (or to the View type) fails here, whatever its name.
    const filters = flat('filters.ts');
    assert.match(filters, /export type View = 'month' \| 'year' \| 'list' \| 'places';/);
    assert.match(filters, /const VIEWS: readonly View\[\] = \['month', 'year', 'list', 'places'\];/);
    assert.equal(filters.split('VIEWS').length - 1, 2);
    // The pressed button: the accent colour, as the other switches.
    assert.match(css, /\.month-view \.fc \.fc-dayGridWeek-button\.fc-button-active \{\s*border-color: var\(--accent\);\s*background: var\(--accent\);\s*color: #fff;/);
  });

  test('no "+N" in the week: every event of every day, a crowded week scrolls under its fixed day heads', () => {
    assert.match(month, /dayMaxEvents=\{week \? false : dayMaxEventsFor\(printing\)\}/);
    // The height stays the window's (FullCalendar then scrolls the body, its heads outside the scroller).
    assert.match(month, /height=\{printing \? 'auto' : '100%'\}/);
  });

  test('a long training is one bar across its days in the week; the week column shows the number only', () => {
    // Loaded in both drawings, the other view's hidden; the week column is empty in the week.
    assert.match(month, /if \(!drawnAsEdges\(event, category\)\) return \[toInput\(/);
    assert.match(month, /display: longFormDisplay\('bar', inWeek\), extendedProps: \{ source: event, rank: 1, longForm: 'bar' \},/);
    assert.match(month, /display: longFormDisplay\('edges', inWeek\),/);
    assert.match(month, /extendedProps: \{ source: event, rank: 1, longForm: 'edges' \},/);
    assert.match(month, /return \[bar, \.\.\.edgeInputs\(event, color, today, struck, units, inWeek\)\];/);
    // (On paper without the stays, see occupancy-hidden-print.test.ts.)
    assert.match(month, /const itemsOf = \(sunday: string\) => \(week \? \[\] : weekItems\(columnItems, sunday, \(item\) => !\(printing && isStayEvent\(item\.source\)\)\)\);/);
  });

  test('the switch shows the right drawing at once, with the events already loaded (no flash of the other view)', () => {
    // Before anything is drawn, in one drawing with the change of view.
    assert.match(month, /useLayoutEffect\(\(\) => \{ const api = calendar\.current\?\.getApi\(\); if \(!api\) return; const inWeek = !!week; const switched = weekMode\.current !== inWeek;/);
    assert.match(month, /batchRendering\(\(\) => \{ if \(switched\) showLongForm\(api\.getEvents\(\), inWeek\);/);
    // A load decides by the view on screen when it arrives.
    assert.match(month, /const inWeek = weekMode\.current;/);
    // The loaded month is reused for its weeks again (no reload on every move).
    assert.doesNotMatch(month, /lazyFetching/);
  });

  test('the hours before the name, left to right, in the week only', () => {
    // By the `week` prop: right after the switch FullCalendar still passes the month's view.
    assert.match(month, /hours=\{week && source \? barHours\(source\) : ''\}/);
    assert.match(month, /<bdi dir="ltr" className="bar-hours"> \{hours\} <\/bdi> \)\} \{title\}/);
    assert.match(css, /\.fc \.bar-hours \{[^}]*font-variant-numeric: tabular-nums;/);
  });

  test('bigger bars in the week, with whole-pixel marks (slot and drawing both even)', () => {
    const rule = css.match(/\n\.month-view\.is-week \{([^}]*)\}/)![1];
    assert.match(rule, /--bar-font: 13px;/);
    assert.match(rule, /--bar-line: 18px;/);
    const [mark, draw] = ['--mark', '--mark-draw'].map((name) => Number(rule.match(new RegExp(`${name}: (\\d+)px;`))![1]));
    assert.equal(mark, 18);
    assert.equal((mark - draw) % 2, 0);
  });

  test('day heads with the date, today\'s tinted; the title "שבוע N" with its days beside it', () => {
    assert.match(month, /dayHeaderContent: \(\{ date \}\) => `\$\{dayName\(toIsoDate\(date\)\)\} \$\{dayDate\(toIsoDate\(date\)\)\}`/);
    assert.match(css, /\.month-view\.is-week \.fc \.fc-col-header-cell\.fc-day-today \{\s*background: var\(--today\);/);
    assert.match(month, /titleFormat: \(\{ start \}\) => weekTitle\(isoOfParts\(start\.year, start\.month \+ 1, start\.day\)\)\.name/);
    assert.match(css, /\.month-view\.is-week \.fc \.fc-toolbar-title::after \{\s*content: var\(--week-range, ""\);/);
  });

  test('holidays are written in the week\'s days, without day numbers', () => {
    // By the `week` prop (no day numbers right after the switch either).
    assert.match(month, /if \(week\) return names\.length > 0 \? <span className="day-holiday">\{names\.map\(holidayButton\)\}<\/span> : <span \/>;/);
    assert.doesNotMatch(month, /dayCellContent=\{\(\{[^}]*view/);
  });

  test('the arrows move by a week and keep the month of its Sunday for the other views', () => {
    assert.match(month, /if \(view\.type === WEEK_VIEW\) \{ \/\/[^}]*onWeekChange\(first\); onMonthChange\(monthOfWeek\(first\)\);/);
    // Another view (the list stays monthly) leaves the week; back in the monthly calendar it shows the month.
    assert.match(app, /const changeView = \(next: View\) => \{ if \(next !== 'month'\) setShownWeek\(null\); setView\(next\); \};/);
  });

  test('search in the week view goes to the week of the event\'s first day', () => {
    assert.match(read('SearchResults.tsx'), /onClick=\{\(\) => onPick\(row\.event\.startDate\)\}/);
    assert.match(app, /if \(weekShown\) \{ const sunday = sundayOf\(picked\); setShownWeek\(sunday\); setMonth\(monthOfWeek\(sunday\)\); return; \}/);
    assert.match(app, /setMonth\(picked\.slice\(0, 7\)\);/);
  });

  test('the legend lists what is in the week, and says so', () => {
    assert.equal(legendHint('week'), 'מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים בשבוע הזה');
    assert.equal(legendHint('week', 'category'), 'מוצגות רק קטגוריות שיש להן מופעים בשבוע הזה');
    assert.equal(legendHint('month'), 'מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים בחודש הזה');
    assert.match(app, /week=\{weekShown\}/);
    // What is on screen comes from the days the calendar shows (the week, in the week view).
    // (SharePoint version, "תעסוקה": the stays add their pseudo-category only, see stayEvents.ts.)
    assert.match(month, /const shown = onScreen\(loaded, from, addDays\(to, -1\)\);/);
    // (On paper without "תעסוקה", see occupancy-hidden-print.test.ts.)
    assert.match(month, /onScreenChange\(printedOnScreen\(shown, printingRef\.current\)\);/);
  });

  test('print: the week on one landscape page, its title "שבוע N" with its days', () => {
    assert.match(app, /\{weekShown && shownWeek \? \( <> \{weekTitle\(shownWeek\)\.name\} <span className="print-week-range">\{weekTitle\(shownWeek\)\.range\}<\/span>/);
    // The same fit to one page as the month (printFit.ts), and every event printed.
    assert.match(month, /if \(forPrint && app && FILE_ONLY\) fitMonth\(app, relayout\);/);
    const print = css.slice(css.indexOf('\n@media print'));
    assert.match(print, /\.month-view\.is-week \.fc \.fc-daygrid-day-frame \{\s*min-height: 100mm;/);
    // The half-width Friday and Saturday show no hours (too narrow), on screen and on paper alike:
    // the rule stands outside @media print (user, 25.11, "1").
    const screen = css.slice(0, css.indexOf('\n@media print'));
    assert.match(screen, /\.month-view\.is-week \.fc \.fc-day-fri \.bar-hours,\s*\.month-view\.is-week \.fc \.fc-day-sat \.bar-hours \{\s*display: none;/);
    assert.doesNotMatch(print, /fc-day-(fri|sat) \.bar-hours/);
    // Printed landscape, as the month.
    assert.match(app, /orientation: view === 'list' \? 'portrait' : 'landscape'/);
  });
});

describe('the week view: Outlook exports the week on screen', () => {
  test('the dialog asks for the week\'s days and says "השבוע"', () => {
    const dialog = flat('OutlookDialog.tsx');
    assert.match(dialog, /const \{ first, last \} = week \? weekBounds\(week\) : monthBounds\(month\);/);
    assert.match(dialog, /const period = week \? 'השבוע' : 'החודש';/);
    assert.match(dialog, /אין מופעים להורדה ב\{week \? 'שבוע' : 'חודש'\} שעל המסך, לפי הסינון הנוכחי\./);
    assert.match(dialog, /bulkFileName\(week \?\? month\)/);
    assert.equal(bulkFileName('2026-11-29'), 'CalGraphSync-2026-11-29.ics');
    assert.match(flat('App.tsx'), /week=\{weekShown \? shownWeek : null\}/);
  });

  test('(SharePoint version) the week\'s events: one crossing its edge included, the rest of the month not', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const unit = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const add = (title: string, startDate: string, endDate = startDate) =>
        admin('POST', '/api/events', { title, startDate, endDate, unitId: unit.id, categoryId: 'C-EVENT' });
      await add('בתוך השבוע', '2026-12-01');
      await add('חוצה את תחילת השבוע', '2026-11-26', '2026-11-30');
      await add('בשבת של השבוע', '2026-12-05');
      await add('בשבוע הבא', '2026-12-06');
      await add('בשבוע הקודם', '2026-11-25');
      const { first, last } = weekBounds(weekOfMonth('2026-12', '2026-11-25'));
      const found = await site.visitor()('GET', `/api/events?from=${first}&to=${last}`);
      const titles = bulkEvents(found, new Map()).map((event) => event.title).sort();
      assert.deepEqual(titles, ['בשבת של השבוע', 'בתוך השבוע', 'חוצה את תחילת השבוע'].sort());
    } finally {
      await site.close();
    }
  });
});
