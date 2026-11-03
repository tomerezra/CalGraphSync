// The printed page (SharePoint version, stage 3b): the page rule built before each print - paper size,
// margins, and the first page's foot (time of printing, who printed, the site's version) in the page
// margin - the old in-page foot gone, the holiday tint of a grown week on paper, and the heading of
// the "+N נוספים" day window on a holiday. The look on paper was checked in Chrome's print to PDF;
// this guards the text and the rules.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { HEADING_SEPARATOR, popoverHeading } from '../client/src/dayPopover.ts';
import { cssString, pageRule, PRINT_BRAND_COLOR, printBrand, printStamp } from '../client/src/printHeader.ts';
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
      const css = pageRule({ orientation, foot });
      const page = css.split('\n')[0];
      assert.equal(page, `@page { size: A4 ${orientation}; margin: 5mm 10mm 10mm 10mm; }`);
    }
  });

  test('the first page only: when and by whom at the bottom right, the site and version at the bottom left', () => {
    const css = pageRule({ orientation: 'landscape', foot });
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
    assert.equal(pageRule({ orientation: 'landscape', foot: null }), '@page { size: A4 landscape; margin: 5mm 10mm 10mm 10mm; }');
  });

  test('a name with quotes, backslashes, braces or a line break cannot break out of the rule', () => {
    const name = 'א"ב \\ "} @page { size: A3 } \n/* x */ ג\'';
    const css = pageRule({ orientation: 'portrait', foot: { stamp: printStamp(new Date('2026-11-03T12:05:00.000Z'), name), brand: printBrand('1.3') } });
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

describe('print: the old foot in the page is gone, the page number stays on every page', () => {
  test('no .print-foot in the app or its styles', () => {
    assert.doesNotMatch(read('App.tsx'), /print-foot|print-brand/);
    assert.doesNotMatch(read('styles.css'), /print-foot|print-brand/);
  });

  test('"עמוד X מתוך Y" at the bottom centre of every page', () => {
    const css = read('styles.css');
    const page = block(css, '@page');
    assert.match(block(page, '@bottom-center'), /content: "עמוד " counter\(page\) " מתוך " counter\(pages\)/);
  });

  test('on paper, a holiday\'s tint fills its whole day even when the week grew', () => {
    const print = block(read('styles.css'), '@media print');
    assert.match(print, /\.fc \.fc-daygrid-day:has\(\.holiday-day\) \{\s*position: relative;/);
    assert.match(print, /\.fc \.fc-daygrid-day:has\(\.holiday-day\) \.fc-daygrid-day-frame \{\s*position: static;/);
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
