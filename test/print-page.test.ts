// The printed page (SharePoint version, stage 3b): the page rule built before each print - paper size,
// margins, and the first page's foot (time of printing, who printed, the site's version) in the page
// margin, no page number on the month print - the old in-page foot gone, the tint of a day (holiday, category, blocked dates) on a grown
// week on paper, the month scaled to fit one landscape page, and the heading of the "+N נוספים" day
// window on a holiday. The look on paper was checked in Chrome's print to PDF; this guards the text,
// the scale search and the rules.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { HEADING_SEPARATOR, popoverHeading } from '../client/src/dayPopover.ts';
import { FIT_SAFETY, findScale, LANDSCAPE_AREA_MM, printRulesText, ROOM_PX, SCALE_VARIABLE } from '../client/src/printFit.ts';
import { cssString, PAGE_MARGIN_MM, pageRule, PRINT_BRAND_COLOR, printBrand, printStamp } from '../client/src/printHeader.ts';
import { DISPLAY_VERSION } from '../client/src/version.ts';

const read = (name: string) => fs.readFileSync(new URL(`../client/src/${name}`, import.meta.url), 'utf8');

/** A CSS string literal read back as the browser does (the escapes this site writes). */
function unquote(literal: string) {
  assert.match(literal, /^"(?:[^"\\\n]|\\.)*"$/s, 'one closed string');
  return literal
    .slice(1, -1)
    .replace(/\\([0-9a-f]{1,6}) ?|\\(.)/gis, (_, hex, char) => (hex ? String.fromCodePoint(parseInt(hex, 16)) : char));
}

/** The body of the first `@name { ... }` block, as CSS reads it: braces inside strings do not count. */
function block(css: string, name: string) {
  const start = css.indexOf(`${name} {`);
  assert.ok(start >= 0, `missing ${name}`);
  const open = css.indexOf('{', start);
  let depth = 0;
  for (let i = open; i < css.length; i++) {
    if (css[i] === '"') {
      for (i++; css[i] !== '"'; i++) if (css[i] === '\\') i++;
      continue;
    }
    if (css[i] === '{') depth++;
    if (css[i] === '}' && --depth === 0) return css.slice(open + 1, i);
  }
  throw new Error(`unclosed ${name}`);
}

const contentOf = (box: string) => {
  const match = box.match(/content:\s*("(?:[^"\\]|\\.)*")/s);
  assert.ok(match, 'a content string');
  return unquote(match[1]);
};

describe('print: the page rule', () => {
  const foot = { stamp: printStamp(new Date('2026-11-03T12:05:00.000Z'), 'ישראל ישראלי'), brand: printBrand(DISPLAY_VERSION) };

  test('the month across the page and the list along it; a small top margin leaves no room for the browser\'s header', () => {
    for (const orientation of ['landscape', 'portrait'] as const) {
      const css = pageRule({ orientation, foot, pageNumbers: orientation === 'portrait' });
      const page = css.split('\n')[0];
      assert.equal(page, `@page { size: A4 ${orientation}; margin: 5mm 10mm 15mm 10mm; }`);
    }
  });

  test('the first page only: when and by whom at the bottom right, the site and version at the bottom left', () => {
    const css = pageRule({ orientation: 'portrait', foot, pageNumbers: true });
    const first = block(css, '@page :first');
    const right = block(first, '@bottom-right');
    const left = block(first, '@bottom-left');
    // In a right-to-left embedding, so the date, the time and the name read in order.
    assert.equal(contentOf(right), '\u202bהודפס ב-03/11/2026 14:05 · ישראל ישראלי\u202c');
    assert.match(right, /direction: rtl/);
    assert.equal(contentOf(left), `CalGraphSync v${DISPLAY_VERSION}`);
    assert.match(left, new RegExp(`color: ${PRINT_BRAND_COLOR}`));
    assert.equal(PRINT_BRAND_COLOR, '#1b2631');
    assert.match(left, /font-weight: 700/);
    // The page number is not here: it is at the bottom centre of every page (styles.css).
    assert.doesNotMatch(css, /bottom-center|counter\(/);
    // Only the first page has a foot.
    assert.equal(css.match(/@bottom-/g)?.length, 2);
    assert.equal(css.match(/@page/g)?.length, 2);
  });

  test('the version as users see it', () => {
    assert.equal(printBrand('1.3'), 'CalGraphSync v1.3');
    assert.equal(printBrand(DISPLAY_VERSION), `CalGraphSync v${DISPLAY_VERSION}`);
  });

  test('a visitor who is not logged in: the time of printing alone', () => {
    assert.equal(printStamp(new Date('2026-11-03T12:05:00.000Z')), 'הודפס ב-03/11/2026 14:05');
    assert.equal(printStamp(new Date('2026-11-03T12:05:00.000Z'), ''), 'הודפס ב-03/11/2026 14:05');
  });

  test('not printing the month or the list: the paper size and margins only', () => {
    assert.equal(pageRule({ orientation: 'portrait', foot: null, pageNumbers: true }), '@page { size: A4 portrait; margin: 5mm 10mm 15mm 10mm; }');
  });

  test('a name with quotes, backslashes, braces or a line break cannot break out of the rule', () => {
    const name = 'א"ב \\ "} @page { size: A3 } \n/* x */ ג\'';
    const css = pageRule({ orientation: 'portrait', foot: { stamp: printStamp(new Date('2026-11-03T12:05:00.000Z'), name), brand: printBrand('1.3') }, pageNumbers: true });
    const right = block(block(css, '@page :first'), '@bottom-right');
    assert.equal(contentOf(right), `\u202bהודפס ב-03/11/2026 14:05 · ${name}\u202c`);
    // Two page rules, plus the name's own "@page" inside the string; one size only.
    assert.equal(css.match(/@page/g)?.length, 3);
    assert.equal(css.match(/size: A4/g)?.length, 1);
    assert.equal(block(css, '@page :first').match(/@bottom-/g)?.length, 2);
    for (const text of ['', 'שלום', '"', '\\', '\\"', 'a\r\nb\u0000c\u2028d', 'x\\\\"y']) {
      assert.equal(unquote(cssString(text)), text, JSON.stringify(text));
    }
  });
});

describe('print: the old foot in the page is gone, the page number stays in the list print', () => {
  test('no .print-foot in the app or its styles', () => {
    assert.doesNotMatch(read('App.tsx'), /print-foot|print-brand/);
    assert.doesNotMatch(read('styles.css'), /print-foot|print-brand/);
  });

  test('"עמוד X מתוך Y" at the bottom centre of every page (styles.css)', () => {
    const css = read('styles.css');
    const page = block(css, '@page');
    assert.match(block(page, '@bottom-center'), /content: "עמוד " counter\(page\) " מתוך " counter\(pages\)/);
  });

  test('the month print (always one page) has no page number; the list print keeps it', () => {
    const foot = { stamp: printStamp(new Date('2026-11-03T12:05:00.000Z'), 'ישראל ישראלי'), brand: printBrand(DISPLAY_VERSION) };
    for (const withFoot of [foot, null]) {
      // The month: the rule of styles.css is taken away by a later rule for every page.
      const month = pageRule({ orientation: 'landscape', foot: withFoot, pageNumbers: false });
      const pages = month.split('\n').filter((line) => line.startsWith('@page {'));
      assert.equal(pages.length, 2);
      assert.equal(block(pages[1], '@bottom-center').trim(), 'content: none;');
      assert.doesNotMatch(month, /counter\(/);
      // The list: styles.css's page number stays, nothing here touches it.
      const list = pageRule({ orientation: 'portrait', foot: withFoot, pageNumbers: true });
      assert.doesNotMatch(list, /bottom-center/);
    }
    // The first page's foot of the month is still there.
    const first = block(pageRule({ orientation: 'landscape', foot, pageNumbers: false }), '@page :first');
    assert.equal(first.match(/@bottom-(left|right)/g)?.length, 2);
    // The app asks for page numbers in the list view only, and its rule comes after styles.css
    // (appended to the end of the page's head, so it wins over the page number there).
    const app = read('App.tsx');
    assert.match(app, /pageNumbers: view === 'list'/);
    assert.match(app, /document\.head\.appendChild\(style\)/);
  });

  test('on paper, a tinted day (holiday, "colours the day" category, blocked dates) fills its whole day even when the week grew', () => {
    const print = block(read('styles.css'), '@media print');
    const tinted = '\\.fc \\.fc-daygrid-day:has\\(\\.holiday-day, \\.tinted-day, \\.blocked-days\\)';
    assert.match(print, new RegExp(`${tinted} \\{\\s*position: relative;`));
    assert.match(print, new RegExp(`${tinted} \\.fc-daygrid-day-frame \\{\\s*position: static;`));
    // The classes are the ones the month view gives those tints.
    const calendar = read('MonthCalendar.tsx');
    for (const name of ['holiday-day', 'tinted-day', 'blocked-days']) assert.match(calendar, new RegExp(`classNames: .*'${name}'`), name);
    // Only on paper: on screen the day's frame keeps its own position.
    const screen = read('styles.css').replace(print, '');
    assert.doesNotMatch(screen, /:has\(\.holiday-day, \.tinted-day, \.blocked-days\)/);
  });
});

describe('print: the month fits one landscape page', () => {
  test('the printable area of a landscape A4 page with the print margins is 277mm x 190mm', () => {
    assert.deepEqual(LANDSCAPE_AREA_MM, { width: 277, height: 190 });
    assert.deepEqual(PAGE_MARGIN_MM, { top: 5, side: 10, bottom: 15 });
    assert.ok(Math.abs(ROOM_PX - 190 * (96 / 25.4) * FIT_SAFETY) < 1e-9);
    assert.equal(FIT_SAFETY, 0.98);
    // The page rule uses the same margins.
    assert.match(pageRule({ orientation: 'landscape', foot: null, pageNumbers: false }), /margin: 5mm 10mm 15mm 10mm;/);
  });

  test('a month that fits is printed as is, laid out once', () => {
    const asked: number[] = [];
    assert.equal(findScale((scale) => (asked.push(scale), 500), 700), 1);
    assert.deepEqual(asked, [1]);
    assert.equal(findScale(() => 700, 700), 1, 'exactly the room');
  });

  test('a month that runs over is scaled down until it fits, rounded down', () => {
    // Height on paper in proportion to the scale.
    const asked: number[] = [];
    const scale = findScale((s) => (asked.push(s), 1400 * s), 700);
    assert.equal(scale, 0.5);
    assert.ok(1400 * scale <= 700);
    assert.deepEqual(asked, [1, 0.5]);
    assert.equal(findScale((s) => 2100 * s, 700), 0.333);
  });

  test('when the height does not shrink in proportion (lines that stay 1px), more rounds until it fits', () => {
    // 100 fixed pixels plus 1500 that scale.
    const heightAt = (s: number) => 100 + 1500 * s;
    const scale = findScale(heightAt, 700);
    assert.ok(heightAt(scale) <= 700, `fits at ${scale}`);
    assert.ok(heightAt(scale + 0.01) > 700, 'and not much smaller than needed');
  });

  test('the search ends: after its rounds the last scale is kept and laid out', () => {
    const asked: number[] = [];
    const scale = findScale((s) => (asked.push(s), 10_000), 700, 3);
    assert.ok(scale > 0 && scale < 1);
    assert.equal(asked.length, 4);
    assert.equal(asked.at(-1), scale);
    for (let i = 1; i < asked.length; i++) assert.ok(asked[i] < asked[i - 1], 'always lower');
  });

  test('the print rules are applied on screen for measuring: only those of @media print', () => {
    const rule = (cssText: string) => ({ cssText });
    const media = (mediaText: string, ...inner: string[]) => ({ cssText: '', media: { mediaText }, cssRules: inner.map(rule) });
    const unreadable = { get cssRules(): never { throw new Error('SecurityError'); } };
    const text = printRulesText([
      { cssRules: [rule('.a { color: red; }'), media('print', '.b { display: none; }', '.c { zoom: 2; }'), media('screen', '.d { x: y; }')] },
      unreadable,
      { cssRules: [media('(min-width: 1800px)', ':root { --text-scale: 1.1; }'), media('print', '.e { order: 2; }')] },
    ]);
    assert.equal(text, '.b { display: none; }\n.c { zoom: 2; }\n.e { order: 2; }');
  });

  test('on paper the month is zoomed by the scale and still fills the page\'s width; the list is not', () => {
    const css = read('styles.css');
    assert.match(css, /\.month-for-print \{[^}]*width: calc\(277mm \/ var\(--print-scale, 1\)\);/);
    const print = block(css, '@media print');
    assert.match(print, /\n  \.app\.view-month \{\s*zoom: var\(--print-scale, 1\);\s*\}/);
    assert.doesNotMatch(print, /view-list[^{]*\{[^}]*zoom/);
    assert.equal(SCALE_VARIABLE, '--print-scale');
    // Fitted just before printing (also from the browser's menu), and undone after.
    const calendar = read('MonthCalendar.tsx');
    assert.match(calendar, /if \(forPrint && app && FILE_ONLY\) fitMonth\(app, relayout\);/);
    assert.match(calendar, /if \(!forPrint && app\) unfitMonth\(app\);/);
    assert.match(calendar, /addEventListener\('beforeprint', before\)/);
    assert.match(calendar, /addEventListener\('afterprint', after\)/);
  });
});

describe('the "+N נוספים" day window on a holiday', () => {
  const text = (parts: Array<string | { holiday: { title: string } }>) =>
    parts.map((part) => (typeof part === 'string' ? part : part.holiday.title)).join('');

  test('the holiday\'s name after the date, in the heading', () => {
    assert.equal(text(popoverHeading('2026-11-02', [{ title: 'חנוכה' }])), 'יום ב׳, 02/11/2026 · חנוכה');
    assert.equal(text(popoverHeading('2026-11-02', [{ title: 'חנוכה' }, { title: 'יום הזיכרון' }])), 'יום ב׳, 02/11/2026 · חנוכה · יום הזיכרון');
    assert.equal(text(popoverHeading('2026-11-02', [])), 'יום ב׳, 02/11/2026');
    assert.equal(HEADING_SEPARATOR, ' · ');
  });

  test('each name is the holiday itself (to be opened on click, as in the day)', () => {
    const holiday = { title: 'חנוכה', id: 'E1' };
    const parts = popoverHeading('2026-11-02', [holiday]);
    assert.equal((parts[2] as { holiday: typeof holiday }).holiday, holiday);
  });

  test('the full heading is a band at the top of the window, in place of the window\'s own title', () => {
    const css = read('styles.css');
    assert.match(css, /\.fc \.fc-more-popover:has\(\.popover-heading\) \.fc-popover-title \{\s*display: none;/);
    const band = css.match(/\.fc \.fc-more-popover-misc:has\(\.popover-heading\) \{([^}]*)\}/);
    assert.ok(band, 'the heading band rule');
    assert.match(band[1], /background: var\(--fc-neutral-bg-color\)/);
    assert.match(band[1], /padding:/);
    // The heading wraps (no single cut-off line), so every name can be read and clicked.
    const heading = css.match(/\n\.popover-heading \{([^}]*)\}/);
    assert.ok(heading, 'the heading rule');
    assert.match(heading[1], /display: block/);
    assert.doesNotMatch(heading[1], /position: absolute|nowrap|ellipsis/);
    assert.match(read('MonthCalendar.tsx'), /closest\?\.\('\.day-holiday, \.popover-heading button'\)/);
  });
});
