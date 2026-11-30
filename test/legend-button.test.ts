// The "מקרא" button (SharePoint version): the legend starts closed, the toolbar's button opens it
// above the calendar, the choice is kept per user in this browser, the button is not offered in
// "לוח מיקומים", and the legend is printed open or closed - in the list print too.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { readLegendOpen, writeLegendOpen } from '../client/src/legendOpen.ts';

const dir = path.join(import.meta.dirname, '..', 'client', 'src');
const read = (name: string) => fs.readFile(path.join(dir, name), 'utf8');

/** A browser storage of its own for each test. */
function memory() {
  const items = new Map<string, string>();
  const storage = {
    getItem: (key: string) => items.get(key) ?? null,
    setItem: (key: string, value: string) => void items.set(key, String(value)),
  };
  return { items, storage: () => storage };
}

const blocked = () => {
  throw new Error('storage is blocked');
};

/** The body of the first `name { ... }` block (an @media rule), braces counted. */
function block(css: string, name: string) {
  const start = css.indexOf(`${name} {`);
  assert.ok(start >= 0, `missing ${name}`);
  const open = css.indexOf('{', start);
  let depth = 0;
  for (let i = open; i < css.length; i++) {
    if (css[i] === '{') depth++;
    if (css[i] === '}' && --depth === 0) return css.slice(open + 1, i);
  }
  throw new Error(`unclosed ${name}`);
}

describe('"מקרא": open or closed, kept per user in this browser', () => {
  test('closed at first, for a user and for a visitor who is not logged in', () => {
    const { storage } = memory();
    assert.equal(readLegendOpen('U1', storage), false);
    assert.equal(readLegendOpen(null, storage), false);
  });

  test('each user has their own choice; it lasts after the page is opened again', () => {
    const { storage } = memory();
    writeLegendOpen('U1', true, storage);
    assert.equal(readLegendOpen('U1', storage), true);
    assert.equal(readLegendOpen('U2', storage), false);
    assert.equal(readLegendOpen(null, storage), false);
    writeLegendOpen('U2', true, storage);
    writeLegendOpen('U1', false, storage);
    assert.equal(readLegendOpen('U1', storage), false);
    assert.equal(readLegendOpen('U2', storage), true);
  });

  test('visitors who are not logged in share one choice', () => {
    const { storage } = memory();
    writeLegendOpen(null, true, storage);
    assert.equal(readLegendOpen(undefined, storage), true);
    assert.equal(readLegendOpen('', storage), true);
    assert.equal(readLegendOpen('U1', storage), false);
  });

  test('blocked storage, or anything unreadable kept in it: closed, and nothing breaks', () => {
    assert.equal(readLegendOpen('U1', blocked), false);
    assert.doesNotThrow(() => writeLegendOpen('U1', true, blocked));
    const { items, storage } = memory();
    for (const value of ['true', 'open', '', '{}', '2']) {
      items.set('calgraphsync-legend-open-U1', value);
      assert.equal(readLegendOpen('U1', storage), false, value);
    }
  });
});

describe('"מקרא": the button and the legend', () => {
  test('the button is in the toolbar beside "צבע לפי", shows its state, and is not offered in "לוח מיקומים" (nor in "תעסוקה")', async () => {
    const toolbar = await read('AppToolbar.tsx');
    // "תעסוקה" (SharePoint version) has no "צבע לפי" nor legend either: App passes colorTools false there.
    const notPlaces = toolbar.indexOf("{view !== 'places' && colorTools && (");
    assert.ok(notPlaces >= 0);
    const button = toolbar.indexOf('מקרא\n');
    assert.ok(button > notPlaces, 'the button is inside the part not shown in "לוח מיקומים"');
    assert.ok(toolbar.indexOf('aria-label="צבע לפי"') > notPlaces);
    assert.match(toolbar, /className="legend-toggle segmented"[\s\S]*aria-pressed=\{legendOpen\}[\s\S]*onClick=\{onLegendToggle\}/);
    // Only one "view !== 'places'" part: the button is not outside it.
    assert.equal(toolbar.split("view !== 'places'").length, 2);
  });

  test('the legend is always rendered (outside "לוח מיקומים"), closed by a class rather than left out', async () => {
    const app = await read('App.tsx');
    assert.match(app, /useState\(\(\) => readLegendOpen\(userId\)\)/);
    assert.match(app, /useEffect\(\(\) => setLegendOpen\(readLegendOpen\(userId\)\), \[userId\]\)/);
    assert.match(app, /writeLegendOpen\(userId, next\)/);
    assert.match(app, /\{view !== 'places' && !occupancyShown && \(\s*<AppLegend[\s\S]*?closed=\{!legendOpen\}/);
    assert.match(app, /colorTools=\{!occupancyShown\}/);
    assert.doesNotMatch(app, /legendOpen && \(?\s*<AppLegend/);
    const legend = await read('AppLegend.tsx');
    assert.match(legend, /className=\{closed \? 'legends legends-closed' : 'legends'\}/);
  });

  test('closed, the legend is hidden on screen only - not on paper, and not while the month is fitted to the page', async () => {
    const css = await read('styles.css');
    const screen = block(css, '@media screen');
    assert.match(screen, /\.app:not\(\.print-fitting\) \.legends-closed \{\s*display: none;/);
    // The class that hides it appears nowhere else: not in the print rules (printFit.ts copies those).
    assert.equal(css.split('legends-closed').length, 2);
  });

  test('the legend is printed in the list print too (no longer hidden there)', async () => {
    const print = block(await read('styles.css'), '@media print');
    assert.doesNotMatch(print, /\.view-list \.legends/);
    assert.match(print, /\.legends \{\s*margin-top: 8px;\s*break-inside: avoid;/);
    // Nothing in the print rules hides the legend.
    for (const rule of print.matchAll(/([^{}]*)\{([^{}]*)\}/g)) {
      if (/display: none/.test(rule[2])) assert.doesNotMatch(rule[1], /legends\b(?!-)/, rule[1]);
    }
  });
});
