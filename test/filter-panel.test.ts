// Package 3, stage 3 (and stage 5, many groups), SharePoint version: the filter panel
// (client/src/FilterPanel.tsx) and the מסגרת panel built on it - a column per group (a top מסגרת),
// "(עצמה)" rows, bold rows that tick a subtree, counts, the panel's width, place and narrow mode,
// the summary line and its top buttons. The pure parts are checked directly; the component and the
// filter bar's wiring in their source, as other tests here do.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import {
  GROUP_COLUMN_WIDTH,
  LIST_COLUMN_WIDTH,
  type PanelRow,
  panelLayout,
  panelPosition,
  rowTitle,
  summaryLine,
  topButtons,
} from '../client/src/filterPanelModel.ts';
import { NO_UNITS_BENEATH, OWN_WORD, setAllUnits, unitColumns, unitCounts, unitSummary } from '../client/src/filterTree.ts';
import { COLOR_TABLE } from '../client/src/palette.ts';
import type { Unit } from '../client/src/types.ts';
import { unitsForViewer } from '../client/src/unitColors.ts';
import type { UnitFilter } from '../client/src/unitFilter.ts';

const SRC = new URL('../client/src/', import.meta.url);
const read = (file: string) => fs.readFileSync(new URL(file, SRC), 'utf8');

const unit = (id: string, parentId = '', order = 0, color = '#1f6feb'): Unit => ({ id, name: `שם ${id}`, parentId, color, order, icon: '' }) as Unit;
// Two groups: A (A1 with A1a and A1b, A2) and B (no children). Tree order: A, A1, A1a, A1b, A2, B.
const UNITS = [unit('A', '', 1, '#cf222e'), unit('A1', 'A', 1), unit('A1a', 'A1', 1), unit('A1b', 'A1', 2), unit('A2', 'A', 2), unit('B', '', 2, '#1a7f37')];
const none: UnitFilter = { hideUnits: [], hideOwn: [] };

/** The columns for `filter`, and the filter the last click handed over. */
function columnsFor(filter: UnitFilter, units = UNITS) {
  const result: { set: UnitFilter | null } = { set: null };
  const cols = unitColumns(units, filter, (next) => (result.set = next));
  return { cols, result };
}

/** A column's rows as text: indent by depth, "*" for a bold row, then its name and state. */
function outline(rows: PanelRow[], depth = 0): string[] {
  return rows.flatMap((row) => [
    `${'  '.repeat(depth)}${row.bold ? '*' : ''}${rowTitle(row)}:${row.state}`,
    ...outline(row.children ?? [], depth + 1),
  ]);
}

const find = (rows: PanelRow[], key: string): PanelRow | undefined => {
  for (const row of rows) {
    if (row.key === key) return row;
    const inner = find(row.children ?? [], key);
    if (inner) return inner;
  }
};

describe('the מסגרת panel: columns and rows (pure)', () => {
  test('a column per top מסגרת, in tree order, in its colour; the head counts its group', () => {
    const { cols } = columnsFor(none);
    assert.deepEqual(cols.map((col) => col.key), ['A', 'B']);
    assert.deepEqual(cols.map((col) => col.head?.name), ['שם A', 'שם B']);
    assert.deepEqual(cols.map((col) => col.head?.color), ['#cf222e', '#1a7f37']);
    assert.deepEqual(cols.map((col) => [col.head?.shown, col.head?.total]), [[5, 5], [1, 1]]);
    assert.deepEqual(cols.map((col) => col.head?.state), ['on', 'on']);
  });

  test('a top with children starts with its "(עצמה)" row; a מסגרת with children is bold with an indented block', () => {
    const { cols } = columnsFor(none);
    assert.deepEqual(outline(cols[0].rows), [
      `שם A ${OWN_WORD}:on`,
      '*שם A1:on',
      `  שם A1 ${OWN_WORD}:on`,
      '  שם A1a:on',
      '  שם A1b:on',
      'שם A2:on',
    ]);
    assert.equal(OWN_WORD, '(עצמה)');
    // The muted word is kept apart from the name (the name is cut with "…", the word stays muted).
    assert.equal(cols[0].rows[0].label, 'שם A');
    assert.equal(cols[0].rows[0].suffix, '(עצמה)');
  });

  test('a top with nothing beneath it has no rows, and says so', () => {
    const { cols } = columnsFor(none);
    assert.deepEqual(cols[1].rows, []);
    assert.equal(cols[1].empty, NO_UNITS_BENEATH);
    assert.equal(NO_UNITS_BENEATH, 'אין מסגרות מתחת');
  });

  test('states: a partly hidden subtree is a dash up to the head; a hidden "(עצמה)" row only clears itself', () => {
    const { cols } = columnsFor({ hideUnits: [], hideOwn: ['A1'] });
    assert.equal(cols[0].head?.state, 'mixed');
    assert.deepEqual(outline(cols[0].rows), [
      `שם A ${OWN_WORD}:on`,
      '*שם A1:mixed',
      `  שם A1 ${OWN_WORD}:off`,
      '  שם A1a:on',
      '  שם A1b:on',
      'שם A2:on',
    ]);
    assert.deepEqual([cols[0].head?.shown, cols[0].head?.total], [4, 5]);
    assert.equal(cols[1].head?.state, 'on');
  });

  test('clicks: the head hides the whole group as one cascading entry, and shows it back', () => {
    let { cols, result } = columnsFor(none);
    cols[0].head!.onToggle();
    assert.deepEqual(result.set, { hideUnits: ['A'], hideOwn: [] });
    ({ cols, result } = columnsFor(result.set!));
    assert.equal(cols[0].head?.state, 'off');
    cols[0].head!.onToggle();
    assert.deepEqual(result.set, none);
  });

  test('clicks: a bold row ticks its subtree; a "(עצמה)" row only its own events; a leaf is cascading', () => {
    const { cols, result } = columnsFor(none);
    find(cols[0].rows, 'A1:all')!.onToggle();
    assert.deepEqual(result.set, { hideUnits: ['A1'], hideOwn: [] });
    find(cols[0].rows, 'A1:own')!.onToggle();
    assert.deepEqual(result.set, { hideUnits: [], hideOwn: ['A1'] });
    find(cols[0].rows, 'A:own')!.onToggle();
    assert.deepEqual(result.set, { hideUnits: [], hideOwn: ['A'] });
    find(cols[0].rows, 'A1a')!.onToggle();
    assert.deepEqual(result.set, { hideUnits: ['A1a'], hideOwn: [] });
    // A group without children: its head is its only box, kept cascading.
    cols[1].head!.onToggle();
    assert.deepEqual(result.set, { hideUnits: ['B'], hideOwn: [] });
  });

  test('a partly shown bold row (a dash) shows all of it on a click', () => {
    const { cols, result } = columnsFor({ hideUnits: ['A1a'], hideOwn: [] });
    const row = find(cols[0].rows, 'A1:all')!;
    assert.equal(row.state, 'mixed');
    row.onToggle();
    assert.deepEqual(result.set, none);
  });

  test('showing one row inside a fully hidden group opens it up row by row', () => {
    const { cols, result } = columnsFor({ hideUnits: ['A'], hideOwn: [] });
    find(cols[0].rows, 'A2')!.onToggle();
    assert.deepEqual(result.set, { hideUnits: ['A1'], hideOwn: ['A'] });
  });

  test('the columns use the colours the viewer sees (the colors package): a group in its top מסגרת\'s colour', () => {
    // The filter bar gets the units as the viewer sees them (unitsForViewer, in App.tsx); a top
    // מסגרת keeps its own colour there, and its column takes it.
    const pink = COLOR_TABLE.find((entry) => entry.name === "ורוד-מג'נטה")!.color;
    const seen = unitsForViewer(UNITS, [], { A: { A1: pink } }, 'A1');
    assert.equal(seen.find((u) => u.id === 'A1')!.color.toLowerCase(), pink.toLowerCase());
    const { cols } = columnsFor(none, seen);
    assert.deepEqual(cols.map((col) => col.head?.color), ['#cf222e', '#1a7f37']);
    assert.match(fs.readFileSync(new URL('App.tsx', SRC), 'utf8'), /<FilterBar\s+filters=\{filters\}\s+units=\{lookups\.units\}/);
  });

  test('a מסגרת whose parent is gone is a group of its own', () => {
    const units = [...UNITS, unit('X', 'missing', 3)];
    const { cols } = columnsFor(none, units);
    assert.deepEqual(cols.map((col) => col.key), ['A', 'B', 'X']);
  });

  test('summary, top buttons and counts: "סמן הכל" idle when all is shown, "נקה הכל" when nothing is', () => {
    assert.equal(unitSummary(30, 38), 'מוצגות 30 מתוך 38 מסגרות');
    assert.deepEqual(unitCounts(UNITS, none), { shown: 6, total: 6 });
    assert.deepEqual(topButtons(6, 6), { selectAll: false, clearAll: true });
    assert.deepEqual(topButtons(0, 6), { selectAll: true, clearAll: false });
    assert.deepEqual(topButtons(3, 6), { selectAll: true, clearAll: true });
    // "נקה הכל" hides every group whole (מסגרות added later too); "סמן הכל" nothing.
    assert.deepEqual(setAllUnits(UNITS, false), { hideUnits: ['A', 'B'], hideOwn: [] });
    assert.deepEqual(setAllUnits(UNITS, true), none);
    assert.deepEqual(unitCounts(UNITS, setAllUnits(UNITS, false)), { shown: 0, total: 6 });
  });

  test('the summary turns amber with " - לא יוצג דבר" when nothing is shown', () => {
    assert.deepEqual(summaryLine('מוצגות 0 מתוך 6 מסגרות', 0, 6), { text: 'מוצגות 0 מתוך 6 מסגרות - לא יוצג דבר', warn: true });
    assert.deepEqual(summaryLine('מוצגות 1 מתוך 6 מסגרות', 1, 6), { text: 'מוצגות 1 מתוך 6 מסגרות', warn: false });
    assert.deepEqual(summaryLine('מוצגות 0 מתוך 0 מסגרות', 0, 0).warn, false);
  });
});

describe('the filter panel: width, place and many groups (pure)', () => {
  test('width = min(available, max(300, columns * width + 40))', () => {
    assert.equal(GROUP_COLUMN_WIDTH, 210);
    assert.equal(LIST_COLUMN_WIDTH, 190);
    assert.deepEqual(panelLayout(1, 190, 1920), { width: 300, narrow: false });
    assert.deepEqual(panelLayout(4, 210, 1920), { width: 880, narrow: false });
    // Available: the window less 12px on each side.
    assert.equal(panelLayout(12, 210, 1366).width, 1366 - 24);
  });

  test('many groups: columns narrower than 140px switch to narrow mode', () => {
    // 12 groups in 1342px: (1342 - 40) / 12 = 108px a column.
    assert.equal(panelLayout(12, 210, 1366).narrow, true);
    // 8 groups in 1342px: 162px a column - still the normal look.
    assert.equal(panelLayout(8, 210, 1366).narrow, false);
  });

  test('anchored under its button, from its start edge (right, in a right-to-left page), kept inside the window', () => {
    const screen = { width: 1366, height: 768 };
    assert.deepEqual(panelPosition({ left: 900, right: 1000, bottom: 100 }, 400, screen), { left: 600, top: 108, maxHeight: 768 - 108 - 12 });
    // Too little room before it: moved in, 12px from the edge.
    assert.equal(panelPosition({ left: 200, right: 300, bottom: 100 }, 900, screen).left, 12);
    // Left-to-right: from the button's left edge, and not past the window's right edge.
    assert.equal(panelPosition({ left: 1200, right: 1300, bottom: 100 }, 400, screen, false).left, 1366 - 12 - 400);
  });
});

describe('the filter panel component (source)', () => {
  const panel = read('FilterPanel.tsx');

  test('the head: title, summary, "סמן הכל" and "נקה הכל"; the foot: "אישור", "ביטול" and the hint', () => {
    for (const text of ['סמן הכל', 'נקה הכל', 'אישור', 'ביטול']) {
      assert.ok(panel.includes(text), `missing ${text}`);
    }
    // The keys of the hint look like keys.
    assert.match(panel, /<kbd>Enter<\/kbd> אישור · <kbd>Esc<\/kbd> ביטול · לחיצה מחוץ לחלון לא סוגרת אותו/);
    assert.match(panel, /disabled=\{!can\.selectAll\}/);
    assert.match(panel, /disabled=\{!can\.clearAll\}/);
  });

  test('a draft: "אישור" applies it, "ביטול" and Esc drop it, Enter is "אישור", a click outside does nothing', () => {
    assert.match(panel, /onClick=\{confirm\}/);
    assert.match(panel, /e\.key === 'Escape'[\s\S]*?close\(\)/);
    assert.match(panel, /e\.key === 'Enter'[\s\S]*?confirm\(\)/);
    assert.match(panel, /<button type="button" onClick=\{close\}>\s*ביטול/);
    // The dim layer has no click handler, and nothing listens for a mouse press outside.
    assert.match(panel, /<div className="filter-dim" aria-hidden="true" \/>/);
    assert.doesNotMatch(panel, /mousedown/);
    // "אישור" gets the focus; the page behind does not scroll.
    assert.match(panel, /ok\.current\?\.focus\(\)/);
    assert.match(panel, /overflow = 'hidden'/);
    // Tab stays inside the open panel (the page behind is locked).
    assert.match(panel, /e\.key === 'Tab'[\s\S]*?box\.current\?\.querySelectorAll/);
  });

  test('columns in a grid of equal parts; names cut with "…" and shown whole on hover', () => {
    assert.match(panel, /repeat\(\$\{Math\.max\(1, cols\.length\)\}, minmax\(0, 1fr\)\)/);
    assert.match(panel, /title=\{rowTitle\(row\)\}/);
    assert.match(panel, /title=\{col\.head\.name\}/);
    const css = read('styles.css');
    assert.match(css, /\.filter-panel-name \{[^}]*text-overflow: ellipsis/);
    assert.match(css, /\.filter-panel-col-head \{[^}]*position: sticky/);
    assert.match(css, /\.filter-dim \{[^}]*rgb\(27 38 49 \/ 0\.38\)/);
  });
});

describe('the filter bar uses the panel for מסגרת (SharePoint version only)', () => {
  const bar = read('FilterBar.tsx');
  const [fileOnly, server] = bar.split('// The server version keeps its menus.');

  test('SharePoint version: the panel with its title, summary and the two lists', () => {
    assert.match(fileOnly, /<FilterPanel\s+label="מסגרת"\s+title="סינון לפי מסגרת"/);
    assert.match(fileOnly, /columns=\{\(draft, change\) => unitColumns\(units, draft, change\)\}/);
    assert.match(fileOnly, /onConfirm=\{\(confirmed\) => set\(\{ units: \[\], unitsExact: false, \.\.\.confirmed \}\)\}/);
  });

  test('layers still come before מסגרות: the "שכבה" panel, then the "מסגרת" panel', () => {
    assert.ok(fileOnly.indexOf('label="שכבה"') >= 0);
    assert.ok(fileOnly.indexOf('label="שכבה"') < fileOnly.indexOf('label="מסגרת"'));
  });

  test('the server version keeps its old menu: "כולל המסגרות שמתחת", no "(עצמה)" rows', () => {
    assert.ok(server, 'the server version menu is missing');
    assert.ok(server.includes('כולל המסגרות שמתחת'));
    assert.ok(!server.includes('עצמה'));
  });

  test('user-facing wording: "קבוצה" or nothing, never "ענף" or "יחידה"', () => {
    for (const file of ['FilterPanel.tsx', 'filterPanelModel.ts']) {
      const text = read(file);
      assert.ok(!text.includes('ענף') && !text.includes('יחידה'), file);
    }
    const tree = read('filterTree.ts');
    const strings = tree.match(/'[^'\n]*'|`[^`\n]*`/g) ?? [];
    assert.ok(strings.every((text) => !text.includes('ענף') && !text.includes('יחידה')));
  });
});
