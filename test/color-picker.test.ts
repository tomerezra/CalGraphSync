// The colour picker's cells and status line (SharePoint version only, user, 18.11; ColorPicker.tsx):
// the table's 4 rows of 12 and "צבעים כהים" with 4; taken colours with who holds them; the chosen
// colour; the colour of the unit above, with its ring and its own line.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { COLOR_TABLE, heldBy, LAYER_HOLDER, pickerCells, pickerStatus, SIBLING_HOLDER, TOP_HOLDER } from '../client/src/palette.ts';

const byName = (name: string) => COLOR_TABLE.find((entry) => entry.name === name)!.color;
const RED = byName('אדום');
const BLUE = byName('כחול');
const GREEN = byName('ירוק בהיר');

describe('the colour picker', () => {
  test('cells: 4 rows of 12 in the order of the table, then "צבעים כהים" with 4', () => {
    const rows = pickerCells(null, new Map());
    assert.deepEqual(rows.map((row) => [row.label, row.cells.length]), [
      [undefined, 12], [undefined, 12], [undefined, 12], [undefined, 12], ['צבעים כהים', 4],
    ]);
    assert.deepEqual(rows.flatMap((row) => row.cells.map((cell) => cell.color)), COLOR_TABLE.map((entry) => entry.color));
    assert.deepEqual(rows.map((row) => row.cells[0].row), ['pale', 'light', 'base', 'dark', undefined]);
    assert.ok(rows.flat().every((row) => row.cells.every((cell) => !cell.selected && !cell.holder && !cell.parentColor)));
  });

  test('cells: taken with the holder, the chosen one (any case), and the colour of the unit above', () => {
    const cells = pickerCells(RED.toUpperCase(), new Map([[BLUE, LAYER_HOLDER('חגים')]]), { name: 'צפון', color: GREEN }).flatMap((row) => row.cells);
    const cell = (color: string) => cells.find((candidate) => candidate.color === color)!;
    assert.equal(cell(BLUE).holder, 'שכבה "חגים"');
    assert.equal(cells.filter((candidate) => candidate.holder).length, 1);
    assert.ok(cell(RED).selected);
    assert.equal(cells.filter((candidate) => candidate.selected).length, 1);
    assert.ok(cell(GREEN).parentColor);
    assert.equal(cells.filter((candidate) => candidate.parentColor).length, 1);
  });

  test('the status line: free, taken and by whom, the colour above, and the current colour at rest', () => {
    const parent = { name: 'צפון', color: GREEN };
    const cells = pickerCells(RED, new Map([[BLUE, LAYER_HOLDER('חגים')], [byName('סגול'), TOP_HOLDER('דרום')], [byName('טורקיז'), SIBLING_HOLDER('צפון ב')]]), parent).flatMap((row) => row.cells);
    const cell = (color: string) => cells.find((candidate) => candidate.color === color)!;
    assert.deepEqual(pickerStatus(cell(byName('כתום')), RED, parent), ['כתום – פנוי']);
    assert.deepEqual(pickerStatus(cell(BLUE), RED, parent), ['כחול – תפוס', 'מחזיק בו: שכבה "חגים"']);
    assert.deepEqual(pickerStatus(cell(byName('סגול')), RED, parent), ['סגול – תפוס', 'מחזיק בו: המסגרת העליונה דרום']);
    assert.deepEqual(pickerStatus(cell(byName('טורקיז')), RED, parent), ['טורקיז – תפוס', 'מחזיק בו: המסגרת המקבילה צפון ב']);
    assert.deepEqual(pickerStatus(cell(GREEN), RED, parent), ['ירוק בהיר – פנוי', 'זה הצבע של המסגרת שמעל (= "כמו המסגרת שמעל")']);
    assert.deepEqual(pickerStatus(null, RED, parent), ['אדום – הצבע הנוכחי']);
    assert.deepEqual(pickerStatus(null, null, parent), ['כמו המסגרת שמעל (צפון) – הצבע הנוכחי']);
    assert.deepEqual(pickerStatus(null, null), []);
  });

  test('who holds a colour: a layer, a top unit - first come, and never the one chosen for', () => {
    const units = [
      { id: 'N', name: 'צפון', parentId: '', color: RED, order: 1, icon: '' },
      { id: 'N1', name: 'צפון א', parentId: 'N', color: RED, order: 1, icon: '' },
    ];
    const layers = [{ id: 'L', name: 'חגים', color: BLUE, kind: 'חגים' as const, editors: '', order: 1, icon: '' }];
    assert.deepEqual([...heldBy(units, layers).entries()], [[BLUE, 'שכבה "חגים"'], [RED, 'המסגרת העליונה צפון']]);
    assert.deepEqual([...heldBy(units, layers, { owner: 'layer', id: 'L' }).entries()], [[RED, 'המסגרת העליונה צפון']]);
    assert.deepEqual([...heldBy(units, layers, { owner: 'top', id: 'N' }).entries()], [[BLUE, 'שכבה "חגים"']]);
  });
});
