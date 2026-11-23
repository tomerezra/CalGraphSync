// Package 3, stage 4, SharePoint version: the filter panel for layers, categories and statuses
// (client/src/filterLists.ts, FilterBar.tsx), the export picker "מה לייצא" in "ייבוא וגיבוי"
// (TransferTab.tsx), and the panel's empty body and its measuring after the page is locked
// (FilterPanel.tsx). The pure parts are checked directly, the screens in their source, and the
// export's choice against the SharePoint version's own export.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import { type PanelColumn, type PanelRow, NOTHING_SHOWN, NOTHING_TO_LIST, rowTitle, summaryLine } from '../client/src/filterPanelModel.ts';
import {
  categoryColumns, categorySummary, EXPORT_LAYERS, exportChoice, exportColumns, exportKeys, exportSummary, exportWording, GENERAL_CATEGORIES,
  layerSummary, listColumns, listCounts, NOTHING_EXPORTED, setAllItems, statusSummary, toggleItems,
} from '../client/src/filterLists.ts';
import { excelOwners } from '../client/src/excelTool.ts';
import { ADMIN } from '../client/src/files/rules.ts';
import type { Category, Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, type Site } from './sites.ts';

const SRC = new URL('../client/src/', import.meta.url);
const read = (file: string) => fs.readFileSync(new URL(file, SRC), 'utf8');

const unit = (id: string, parentId = '', order = 0, color = '#1f6feb'): Unit => ({ id, name: `שם ${id}`, parentId, color, order, icon: '' }) as Unit;
// Two top מסגרות, no common root: A (A1 with A1a, A2) and B (B1).
const UNITS = [
  unit('A', '', 1, '#cf222e'), unit('A1', 'A', 1), unit('A1a', 'A1', 1), unit('A2', 'A', 2),
  unit('B', '', 2, '#1a7f37'), unit('B1', 'B', 1),
];
const category = (id: string, ownerUnit?: string): Category => ({ id, name: `קטגוריה ${id}`, color: `#00000${id.length}`, ownerUnit }) as Category;

/** The last list a click handed over. */
function clicks<T>() {
  const result: { set: T | null } = { set: null };
  return { result, set: (next: T) => void (result.set = next) };
}
const outline = (rows: PanelRow[], depth = 0): string[] =>
  rows.flatMap((row) => [`${'  '.repeat(depth)}${row.bold ? '*' : ''}${rowTitle({ label: row.label, suffix: row.suffix })}:${row.state}`, ...outline(row.children ?? [], depth + 1)]);
const find = (rows: PanelRow[], key: string): PanelRow | undefined => {
  for (const row of rows) {
    if (row.key === key) return row;
    const inner = find(row.children ?? [], key);
    if (inner) return inner;
  }
};

describe('plain lists: layers and statuses (pure)', () => {
  const layers = [{ id: 'L1', name: 'אירועי פיקוד', color: '#8250df' }, { id: 'L2', name: 'חגים', color: '#d4a72c' }];
  const ids = layers.map((layer) => layer.id);

  test('one column without a head; layers with their colour; the unticked ones clear', () => {
    const { set } = clicks<string[]>();
    const cols = listColumns(layers, ['L2'], set);
    assert.equal(cols.length, 1);
    assert.equal(cols[0].head, undefined);
    assert.deepEqual(cols[0].rows.map((row) => [row.label, row.swatch, row.state]), [['אירועי פיקוד', '#8250df', 'on'], ['חגים', '#d4a72c', 'off']]);
    // Statuses: no swatch.
    const statuses = listColumns([{ id: 'בוטל', name: 'בוטל' }], [], set);
    assert.equal(statuses[0].rows[0].swatch, undefined);
  });

  test('a click hides or shows one item; the list stays in its order; an item added later is ticked', () => {
    const { result, set } = clicks<string[]>();
    listColumns(layers, ['L2'], set)[0].rows[0].onToggle();
    assert.deepEqual(result.set, ['L1', 'L2']);
    listColumns(layers, ['L2'], set)[0].rows[1].onToggle();
    assert.deepEqual(result.set, []);
    // A new layer L3: not in the unticked list, so shown.
    const more = [...layers, { id: 'L3', name: 'חדשה', color: '#000000' }];
    assert.equal(listColumns(more, ['L2'], set)[0].rows[2].state, 'on');
    assert.deepEqual(listCounts(more.map((layer) => layer.id), ['L2']), { shown: 2, total: 3 });
  });

  test('counts, "סמן הכל" / "נקה הכל", and a hidden id that no longer exists', () => {
    assert.deepEqual(listCounts(ids, ['L2', 'gone']), { shown: 1, total: 2 });
    assert.deepEqual(setAllItems(ids, false), ['L1', 'L2']);
    assert.deepEqual(setAllItems(ids, true), []);
    assert.deepEqual(toggleItems(ids, ['gone'], ['L1']), ['L1']);
  });

  test('the summaries', () => {
    assert.equal(layerSummary(3, 5), 'מוצגות 3 מתוך 5 שכבות');
    assert.equal(categorySummary(3, 5), 'מוצגות 3 מתוך 5 קטגוריות');
    assert.equal(statusSummary(3, 5), 'מוצגים 3 מתוך 5 סטטוסים');
    assert.equal(exportSummary(3, 5), 'נבחרו 3 מתוך 5');
    assert.equal(summaryLine(statusSummary(0, 5), 0, 5).text, `מוצגים 0 מתוך 5 סטטוסים${NOTHING_SHOWN}`);
    // The export picker says " - לא ייוצא דבר" (not " - לא יוצג דבר"), in amber, when nothing is chosen.
    assert.equal(NOTHING_EXPORTED, ' - לא ייוצא דבר');
    assert.deepEqual(summaryLine(exportSummary(0, 5), 0, 5, NOTHING_EXPORTED), { text: 'נבחרו 0 מתוך 5 - לא ייוצא דבר', warn: true });
    assert.deepEqual(summaryLine(exportSummary(1, 5), 1, 5, NOTHING_EXPORTED), { text: 'נבחרו 1 מתוך 5', warn: false });
  });

  test('the export wording: administrator (layers) vs editor (מסגרות only)', () => {
    assert.deepEqual(exportWording(true), {
      label: 'שכבות ומסגרות',
      hint: 'הקובץ יכלול את המופעים של השכבות והמסגרות שנבחרו, בטווח התאריכים.',
      pickOne: 'יש לבחור לפחות שכבה או מסגרת אחת.',
    });
    assert.deepEqual(exportWording(false), {
      label: 'מסגרות',
      hint: 'הקובץ יכלול את המופעים של המסגרות שנבחרו, בטווח התאריכים.',
      pickOne: 'יש לבחור לפחות מסגרת אחת.',
    });
  });
});

describe('categories by group (pure)', () => {
  test('no category with an owner: one column without a head', () => {
    const { set } = clicks<string[]>();
    const cols = categoryColumns([category('c1'), category('c2', '')], UNITS, [], set);
    assert.equal(cols.length, 1);
    assert.equal(cols[0].head, undefined);
    assert.deepEqual(cols[0].rows.map((row) => row.label), ['קטגוריה c1', 'קטגוריה c2']);
    assert.ok(cols[0].rows.every((row) => row.swatch));
  });

  test('"כלליות" first (no owner, or a deleted one), then a column per top מסגרת with categories of its own, in tree order', () => {
    const { set } = clicks<string[]>();
    const categories = [category('b', 'B1'), category('g'), category('a', 'A1a'), category('x', 'deleted'), category('t', 'A')];
    const cols = categoryColumns(categories, UNITS, ['a'], set);
    assert.deepEqual(cols.map((col) => col.head?.name), [GENERAL_CATEGORIES, 'שם A', 'שם B']);
    assert.equal(GENERAL_CATEGORIES, 'כלליות');
    assert.deepEqual(cols.map((col) => col.rows.map((row) => row.label)), [
      ['קטגוריה g', 'קטגוריה x'],
      ['קטגוריה a', 'קטגוריה t'],
      ['קטגוריה b'],
    ]);
    // The top's colour (as the viewer sees it); "כלליות" has none.
    assert.deepEqual(cols.map((col) => col.head?.color), [undefined, '#cf222e', '#1a7f37']);
    // The head: tri-state and count within its column.
    assert.deepEqual(cols.map((col) => [col.head?.state, col.head?.shown, col.head?.total]), [['on', 2, 2], ['mixed', 1, 2], ['on', 1, 1]]);
    // Hover: the owner's path; a general category just its name.
    assert.equal(rowTitle(cols[1].rows[0]), 'קטגוריה a (שם A › שם A1 › שם A1a)');
    assert.equal(rowTitle(cols[0].rows[0]), 'קטגוריה g');
  });

  test('a top מסגרת without categories has no column; no general category: no "כלליות"', () => {
    const { set } = clicks<string[]>();
    const cols = categoryColumns([category('a', 'A2')], UNITS, [], set);
    assert.deepEqual(cols.map((col) => col.head?.name), ['שם A']);
  });

  test('clicks: a row hides one category, a head its whole column; the filter stays one flat list', () => {
    const { result, set } = clicks<string[]>();
    const categories = [category('g'), category('a', 'A1'), category('t', 'A'), category('b', 'B')];
    let cols = categoryColumns(categories, UNITS, [], set);
    cols[1].head!.onToggle();
    assert.deepEqual(result.set, ['a', 't']);
    cols = categoryColumns(categories, UNITS, ['a'], set);
    // A partly shown column: a click shows all of it.
    cols[1].head!.onToggle();
    assert.deepEqual(result.set, []);
    cols[2].rows[0].onToggle();
    assert.deepEqual(result.set, ['a', 'b']);
  });
});

describe('the export picker "מה לייצא" (pure)', () => {
  const layers = [{ id: 'L1', name: 'אירועי פיקוד', color: '#8250df' }, { id: 'L2', name: 'ביקורים', color: '#0550ae' }];

  test('an administrator: "שכבות" first (with a head), then a column per top מסגרת', () => {
    const { set } = clicks<string[]>();
    const cols = exportColumns(layers, UNITS, [], set);
    assert.deepEqual(cols.map((col) => col.head?.name), [EXPORT_LAYERS, 'שם A', 'שם B']);
    assert.equal(EXPORT_LAYERS, 'שכבות');
    assert.deepEqual(cols[0].rows.map((row) => [row.label, row.swatch]), [['אירועי פיקוד', '#8250df'], ['ביקורים', '#0550ae']]);
    assert.deepEqual(outline(cols[1].rows), ['שם A (עצמה):on', '*שם A1:on', '  שם A1 (עצמה):on', '  שם A1a:on', 'שם A2:on']);
    assert.deepEqual(exportKeys(layers, UNITS), ['layer:L1', 'layer:L2', 'unit:A', 'unit:A1', 'unit:A1a', 'unit:A2', 'unit:B', 'unit:B1']);
  });

  test('an editor (no layers): no "שכבות" column; their own מסגרת is the group', () => {
    const owners = excelOwners({ role: EDITOR, unitId: 'A1' }, UNITS, layers as any);
    assert.deepEqual(owners.layers, []);
    const reach = UNITS.filter((item) => owners.units.some((own) => own.id === item.id));
    const { set } = clicks<string[]>();
    const cols = exportColumns([], reach, [], set);
    assert.deepEqual(cols.map((col) => col.head?.name), ['שם A1']);
    assert.deepEqual(outline(cols[0].rows), ['שם A1 (עצמה):on', 'שם A1a:on']);
    // An administrator gets every מסגרת and the layers.
    assert.equal(excelOwners({ role: ADMIN, unitId: '' }, UNITS, layers.map((layer) => ({ ...layer, kind: 'מופעים' })) as any).layers.length, 2);
  });

  test('exact rows: a "(עצמה)" row leaves out its own מסגרת only; nothing cascades', () => {
    const { result, set } = clicks<string[]>();
    find(exportColumns(layers, UNITS, [], set)[1].rows, 'A1:own')!.onToggle();
    assert.deepEqual(result.set, ['unit:A1']);
    assert.deepEqual(exportChoice(exportKeys(layers, UNITS).filter((key) => !result.set!.includes(key))), {
      units: ['A', 'A1a', 'A2', 'B', 'B1'],
      layers: ['L1', 'L2'],
    });
  });

  test('a bold row ticks its block, a head its group, the "שכבות" head all layers', () => {
    const { result, set } = clicks<string[]>();
    let cols = exportColumns(layers, UNITS, [], set);
    find(cols[1].rows, 'A1:all')!.onToggle();
    assert.deepEqual(result.set, ['unit:A1', 'unit:A1a']);
    cols = exportColumns(layers, UNITS, result.set!, set);
    assert.equal(cols[1].head?.state, 'mixed');
    assert.deepEqual([cols[1].head?.shown, cols[1].head?.total], [2, 4]);
    cols[1].head!.onToggle();
    assert.deepEqual(result.set, []);
    cols = exportColumns(layers, UNITS, [], set);
    cols[2].head!.onToggle();
    assert.deepEqual(result.set, ['unit:B', 'unit:B1']);
    cols[0].head!.onToggle();
    assert.deepEqual(result.set, ['layer:L1', 'layer:L2']);
    // Layer and מסגרת choices kept together, in the keys' order.
    exportColumns(layers, UNITS, ['unit:B'], set)[0].rows[1].onToggle();
    assert.deepEqual(result.set, ['layer:L2', 'unit:B']);
    assert.deepEqual(listCounts(exportKeys(layers, UNITS), ['layer:L2', 'unit:B']), { shown: 6, total: 8 });
  });
});

describe('the export of what the picker chose (SharePoint version)', () => {
  let site: Site;
  let admin: Api;

  before(async () => {
    site = await folderSite();
    admin = site.admin;
  });
  after(() => site.close());

  test('a parent ticked without the מסגרת beneath it exports the parent\'s events only', async () => {
    const north = await admin('POST', '/api/units', { name: 'פיקוד צפון', parentId: '' });
    const below = await admin('POST', '/api/units', { name: 'חטיבה 1', parentId: north.id });
    const south = await admin('POST', '/api/units', { name: 'פיקוד דרום', parentId: '' });
    const layer = await admin('POST', '/api/layers', { name: 'אירועי פיקוד', color: '#8250df', kind: 'מופעים', editors: [] });
    const at = (title: string, owner: Record<string, string>) =>
      admin('POST', '/api/events', { title, startDate: '2027-05-03', endDate: '2027-05-03', categoryId: 'C-EVENT', internal: false, ...owner });
    await at('בצפון', { unitId: north.id });
    await at('בחטיבה', { unitId: below.id });
    await at('בדרום', { unitId: south.id });
    await at('בשכבה', { layerId: layer.id });

    const units = (await admin('GET', '/api/units')).filter((item: Unit) => [north.id, below.id, south.id].includes(item.id));
    const layers = [{ id: layer.id, name: layer.name, color: layer.color }];
    const keys = exportKeys(layers, units);
    const { result, set } = clicks<string[]>();
    // Untick חטיבה 1 alone, then the whole "פיקוד דרום" group.
    exportColumns(layers, units, [], set).flatMap((col: PanelColumn) => col.rows).find((row) => row.key === below.id)!.onToggle();
    exportColumns(layers, units, result.set!, set).find((col) => col.key === south.id)!.head!.onToggle();
    const chosen = keys.filter((key) => !result.set!.includes(key));
    const file = await admin.reopen().backend!.exportFile({ from: '2027-05-01', to: '2027-05-31', ...exportChoice(chosen) });
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(file);
    const titles: unknown[] = [];
    workbook.getWorksheet('מופעים')!.eachRow((row, number) => number > 1 && titles.push(row.getCell(1).value));
    assert.deepEqual(titles.sort(), ['בצפון', 'בשכבה'].sort());
  });
});

describe('the screens (source)', () => {
  test('the filter bar (SharePoint version): שכבה, מסגרת, קטגוריה, סטטוס as panels with their titles and summaries', () => {
    const bar = read('FilterBar.tsx');
    const [fileOnly, server] = bar.split('// The server version keeps its menus.');
    const at = (text: string) => fileOnly.indexOf(text);
    const order = ['label="שכבה"', 'label="מסגרת"', 'label="קטגוריה"', 'label="סטטוס"'].map(at);
    assert.ok(order.every((index) => index > 0), 'all four panels');
    assert.deepEqual([...order].sort((a, b) => a - b), order, 'in this order');
    for (const title of ['סינון לפי שכבה', 'סינון לפי מסגרת', 'סינון לפי קטגוריה', 'סינון לפי סטטוס']) assert.ok(fileOnly.includes(`title="${title}"`), title);
    for (const summary of ['layerSummary', 'unitSummary', 'categorySummary', 'statusSummary']) assert.ok(fileOnly.includes(`summary={${summary}}`), summary);
    assert.doesNotMatch(fileOnly, /<Dropdown/);
    // Filtering stays flat: the hide lists, an old link's chosen list cleared.
    assert.match(fileOnly, /onConfirm=\{\(hidden\) => set\(\{ layers: \[\], hideLayers: hidden \}\)\}/);
    assert.match(fileOnly, /onConfirm=\{\(hidden\) => set\(\{ categories: \[\], hideCategories: hidden \}\)\}/);
    assert.match(fileOnly, /onConfirm=\{\(hidden\) => set\(\{ statuses: \[\], hideStatuses: hidden \}\)\}/);
    assert.match(fileOnly, /categoryColumns\(categories, units, draft, change\)/);
    assert.equal((fileOnly.match(/columnWidth=\{LIST_COLUMN_WIDTH\}/g) ?? []).length, 3, 'layers, categories, statuses: 190px columns');
    // The server version keeps its four menus.
    for (const label of ['שכבה', 'מסגרת', 'קטגוריה', 'סטטוס']) assert.ok(server.includes(`<Dropdown label="${label}"`), label);
  });

  test('settings > "ייבוא וגיבוי": the export picker is the panel, applied on "אישור" only', () => {
    const tab = read('TransferTab.tsx');
    assert.doesNotMatch(tab, /Dropdown/);
    assert.match(tab, /<span>\{wording\.label\}<\/span>\s*<FilterPanel\s+label="נבחרו"\s+title="מה לייצא"/);
    assert.match(tab, /const wording = exportWording\(pickLayers\.length > 0\);/);
    assert.match(tab, /nothingNote=\{NOTHING_EXPORTED\}/);
    assert.match(tab, /summary=\{exportSummary\}/);
    assert.match(tab, /columns=\{\(draft, change\) => exportColumns\(pickLayers, pickUnits, draft, change\)\}/);
    assert.match(tab, /onConfirm=\{setUnticked\}/);
    assert.match(tab, /<p className="hint">\{wording\.hint\}<\/p>/);
    assert.match(tab, /\{chosen\.length === 0 && <p className="hint">\{wording\.pickOne\}<\/p>\}/);
    assert.ok(!tab.includes('השכבות והמסגרות'), 'the wording lives in exportWording only');
    assert.match(tab, /\.\.\.exportChoice\(chosen\)/);
  });

  test('the panel: an empty body says so; the button is measured again after the page is locked', () => {
    const panel = read('FilterPanel.tsx');
    assert.equal(NOTHING_TO_LIST, 'אין מה להציג');
    assert.match(panel, /const nothing = cols\.every\(\(col\) => !col\.head && col\.rows\.length === 0\);/);
    assert.match(panel, /\{nothing \? \(\s*<p className="filter-panel-empty">\{NOTHING_TO_LIST\}<\/p>/);
    // The lock first, then the measure, before the first paint (a layout effect).
    assert.match(panel, /useLayoutEffect\(\(\) => \{\s*if \(!open\) return;[\s\S]*?document\.body\.style\.overflow = 'hidden';\s*measure\(\);/);
  });

  test('user-facing wording: never "ענף" or "יחידה"', () => {
    const strings = read('filterLists.ts').match(/'[^'\n]*'|`[^`\n]*`/g) ?? [];
    assert.ok(strings.every((text) => !text.includes('ענף') && !text.includes('יחידה')));
  });
});
