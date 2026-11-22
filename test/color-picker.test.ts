// The colour picker's cells and status line (SharePoint version only, user, 18.11; ColorPicker.tsx):
// the table's 4 rows of 12 and "צבעים כהים" with 4; taken colours with who holds them; the chosen
// colour; the colour of the unit above, with its ring and its own line.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { COLOR_TABLE, pickerCells, pickerStatus } from '../client/src/palette.ts';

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
    const cells = pickerCells(RED.toUpperCase(), new Map([[BLUE, 'שכבת חגים']]), { name: 'צפון', color: GREEN }).flatMap((row) => row.cells);
    const cell = (color: string) => cells.find((candidate) => candidate.color === color)!;
    assert.equal(cell(BLUE).holder, 'שכבת חגים');
    assert.equal(cells.filter((candidate) => candidate.holder).length, 1);
    assert.ok(cell(RED).selected);
    assert.equal(cells.filter((candidate) => candidate.selected).length, 1);
    assert.ok(cell(GREEN).parentColor);
    assert.equal(cells.filter((candidate) => candidate.parentColor).length, 1);
  });

  test('the status line: free, taken and by whom, the colour above, and the current colour at rest', () => {
    const parent = { name: 'צפון', color: GREEN };
    const cells = pickerCells(RED, new Map([[BLUE, 'שכבת חגים']]), parent).flatMap((row) => row.cells);
    const cell = (color: string) => cells.find((candidate) => candidate.color === color)!;
    assert.deepEqual(pickerStatus(cell(byName('כתום')), RED, parent), ['כתום – פנוי']);
    assert.deepEqual(pickerStatus(cell(BLUE), RED, parent), ['כחול – תפוס', 'מחזיק בו: שכבת חגים']);
    assert.deepEqual(pickerStatus(cell(GREEN), RED, parent), ['ירוק בהיר – פנוי', 'זה הצבע של המסגרת שמעל (= "כמו המסגרת שמעל")']);
    assert.deepEqual(pickerStatus(null, RED, parent), ['אדום – הצבע הנוכחי']);
    assert.deepEqual(pickerStatus(null, null, parent), ['כמו המסגרת שמעל (צפון) – הצבע הנוכחי']);
    assert.deepEqual(pickerStatus(null, null), []);
  });
});
