// The month's full-screen mode (SharePoint version, 3.12 "Full-screen month view"): "⛶ מסך מלא" in
// the calendar's row (the month only), everything around the calendar hidden on screen, "✕ יציאה"
// and "מסונן" at its top corner, ← → between months (right-to-left: → is the previous month), Esc
// leaves; nothing while a window is open or in a field; Esc closes a "+N" box first; not remembered;
// print unchanged. The layout, the keys, a drag and an opened event in the mode, and the printed page
// (the same in both modes) were checked in Chrome at 1366 and 1920 as administrator, editor and
// viewer, with and without a filter; this guards the rules and the logic.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { focusLostOnEnter, fullScreenAction, type FullScreenKey, fullScreenShown, isTyping } from '../client/src/fullScreen.ts';
import { monthTitle } from '../client/src/listView.ts';

const read = (name: string) => fs.readFileSync(new URL(`../client/src/${name}`, import.meta.url), 'utf8');
/** Source text with all whitespace collapsed, so a phrase split over lines is still found. */
const flat = (name: string) => read(name).replace(/\s+/g, ' ');
const css = flat('styles.css');

const plain: FullScreenKey = { key: '', modified: false, dialogOpen: false, typing: false, boxOpen: false };
const press = (key: string, extra: Partial<FullScreenKey> = {}) => fullScreenAction({ ...plain, key, ...extra });

describe('the full-screen mode: keys (pure)', () => {
  test('→ is the previous month and ← the next (right-to-left, like the arrow buttons); Esc leaves', () => {
    assert.equal(press('ArrowRight'), 'prev');
    assert.equal(press('ArrowLeft'), 'next');
    assert.equal(press('Escape'), 'exit');
    for (const key of ['ArrowUp', 'ArrowDown', 'Enter', ' ', 'a', 'PageUp']) assert.equal(press(key), null, key);
  });

  test('nothing while a window is open, while typing in a field, or with Ctrl/Alt/Meta/Shift held', () => {
    for (const key of ['ArrowRight', 'ArrowLeft', 'Escape']) {
      assert.equal(press(key, { dialogOpen: true }), null, `${key} in a window`);
      assert.equal(press(key, { typing: true }), null, `${key} in a field`);
      assert.equal(press(key, { modified: true }), null, `${key} with a modifier`);
    }
  });

  test('Esc with a "+N" box open closes the box only (the mode stays); the arrows still move', () => {
    assert.equal(press('Escape', { boxOpen: true }), null);
    assert.equal(press('ArrowLeft', { boxOpen: true }), 'next');
  });

  test('a field is an input, a list, a text box or editable text; a button or a bar is not', () => {
    for (const tagName of ['INPUT', 'TEXTAREA', 'SELECT', 'input']) assert.ok(isTyping({ tagName } as unknown as EventTarget), tagName);
    assert.ok(isTyping({ tagName: 'DIV', isContentEditable: true } as unknown as EventTarget));
    for (const tagName of ['BUTTON', 'A', 'DIV', 'BODY']) assert.ok(!isTyping({ tagName } as unknown as EventTarget), tagName);
    assert.ok(!isTyping(null));
  });
});

describe('the full-screen mode: where it applies (pure)', () => {
  const on = { fileOnly: true, on: true, view: 'month', week: null, settings: false };
  test('only the month of the monthly calendar, in the SharePoint version', () => {
    assert.ok(fullScreenShown(on));
    assert.ok(!fullScreenShown({ ...on, on: false }), 'not asked for');
    assert.ok(!fullScreenShown({ ...on, week: '2026-11-29' }), 'the week view is unchanged');
    for (const view of ['year', 'list', 'places']) assert.ok(!fullScreenShown({ ...on, view }), view);
    assert.ok(!fullScreenShown({ ...on, settings: true }), 'the settings page');
    assert.ok(!fullScreenShown({ ...on, fileOnly: false }), 'the server version (frozen)');
  });
});

describe('the full-screen mode: the screen (source)', () => {
  const calendar = flat('MonthCalendar.tsx');
  const app = flat('App.tsx');

  test('"⛶ מסך מלא" in the calendar\'s row, in the month only', () => {
    assert.ok(calendar.includes("fullScreen: { text: '⛶ מסך מלא'"));
    assert.ok(calendar.includes("end: FILE_ONLY && !week && onFullScreenChange ? 'fullScreen' : ''"));
  });

  test('the keys are heard on the window before the calendar\'s own, only while the mode is on', () => {
    assert.ok(calendar.includes("if (!fullScreen) return;"));
    assert.ok(calendar.includes("window.addEventListener('keydown', key, true)"));
    assert.ok(calendar.includes("if (action === 'prev') api?.prev(); else api?.next();"));
    assert.ok(calendar.includes('dialogOpen: dialogOpen()'));
    assert.ok(calendar.includes('typing: isTyping(e.target)'));
  });

  test('"✕ יציאה" and, while a filter is on, "מסונן" (the filters are hidden)', () => {
    assert.ok(app.includes('<button type="button" ref={fullScreenExit} className="full-screen-exit" onClick={() => setFullScreen(false)}> ✕ יציאה </button>'));
    assert.ok(app.includes('{activeFilterCount(filters) > 0 && <span className="full-screen-filtered">מסונן</span>}'));
    assert.ok(app.includes("className={`app view-${view}${fullShown ? ' is-full-screen' : ''}`}"));
  });

  test('the month on screen, small beside "✕ יציאה", in the mode only, following ← → (user, 6.12, "1")', () => {
    // The calendar's own title is hidden in the mode; the strip names the month the same way.
    assert.equal(monthTitle('2026-12'), 'דצמבר 2026');
    assert.equal(monthTitle('2027-01'), 'ינואר 2027');
    // Inside the strip (shown only while the mode is on), before "מסונן" and the way out, from the
    // month App keeps in step with the calendar (datesSet -> onMonthChange, also on ← → and the keys).
    const bar = app.slice(app.indexOf('{fullShown && ( <div className="full-screen-bar">'));
    assert.ok(bar.length < app.length, 'the strip exists');
    assert.ok(bar.startsWith('{fullShown && ( <div className="full-screen-bar"> <span className="full-screen-month" aria-live="polite">{monthTitle(month)}</span> {activeFilterCount(filters) > 0'));
    assert.ok(app.includes('onMonthChange={setMonth}'));
    assert.ok(calendar.includes('} else onMonthChange(first.slice(0, 7));'));
    // Quiet and small; never on paper (the whole strip is hidden in print).
    assert.ok(css.includes('.full-screen-month { color: var(--muted); font-size: calc(13px * var(--text-scale)); }'));
    const print = css.slice(css.indexOf('@media print {'));
    assert.ok(print.includes('.full-screen-bar,'));
  });

  test('not remembered: the mode starts off and is never written to the address bar or storage', () => {
    assert.ok(app.includes('const [fullScreen, setFullScreen] = useState(false);'));
    assert.ok(app.includes('writeUrl(filters, { view, month, zoom, week: shownWeek })'));
    const own = read('fullScreen.ts');
    assert.ok(!/localStorage|sessionStorage|writeUrl/.test(own));
    // It ends when the month leaves the screen, so a return never opens in it.
    assert.ok(app.includes('if (fullScreen && !fullShown) setFullScreen(false);'));
  });

  test('on screen only: everything around the calendar hidden, never while measured for print or on paper', () => {
    const screen = css.slice(css.indexOf('@media screen { .app.is-full-screen:not(.print-fitting)'));
    assert.ok(screen.length < css.length, 'the screen-only block exists');
    for (const part of ['> .app-header', '> .filters', '> .toolbar', '> .legends', '> .app-footer', '.month-view .fc-header-toolbar']) {
      assert.ok(screen.includes(`.app.is-full-screen:not(.print-fitting) ${part}`), part);
    }
    // The notices are not hidden (a refused drag must still say why).
    assert.ok(!/is-full-screen[^{]*\.notice/.test(css));
    const print = css.slice(css.indexOf('@media print {'));
    assert.ok(print.includes('.fc .fc-header-toolbar, .full-screen-bar, .hovercard { display: none !important; }'));
  });

  test('the rows keep sharing the height and "+N נוספים" stays (nothing about the bars changes)', () => {
    assert.ok(calendar.includes("height={printing ? 'auto' : '100%'}"));
    assert.ok(calendar.includes('dayMaxEvents={week ? false : dayMaxEventsFor(printing)}'));
    assert.ok(!/is-full-screen[^{]*(fc-daygrid-event|--bar-)/.test(css));
  });
});

describe('the full-screen mode: the focus on entering', () => {
  const el = (...classes: string[]) => ({ classList: { contains: (c: string) => classes.includes(c) } }) as unknown as Element;
  const body = el();
  test('moves to "✕ יציאה" only when it would be lost: on the hidden "⛶ מסך מלא" or nowhere', () => {
    assert.equal(focusLostOnEnter(el('fc-button', 'fc-fullScreen-button'), body), true);
    assert.equal(focusLostOnEnter(body, body), true);
    assert.equal(focusLostOnEnter(null, body), true);
    assert.equal(focusLostOnEnter(el('fc-button', 'fc-next-button'), body), false);
    assert.equal(focusLostOnEnter(el('event-title'), body), false);
  });

  test('App focuses the exit button through that rule when the mode is shown', () => {
    const app = flat('App.tsx');
    assert.match(app, /if \(fullShown && focusLostOnEnter\(document\.activeElement, document\.body\)\) fullScreenExit\.current\?\.focus\(\)/);
    assert.match(app, /ref=\{fullScreenExit\} className="full-screen-exit"/);
  });
});
