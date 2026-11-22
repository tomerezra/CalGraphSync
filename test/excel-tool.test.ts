// SharePoint version only: the Excel events tool in the settings ("ייבוא וייצוא לאקסל"). The export
// takes chosen dates and מסגרות (an administrator: all מסגרות and events layers; an editor: their own);
// the file has eight columns, with dropdowns kept on a hidden sheet; the empty file is the same
// without rows; an import only adds new events, skipping each row it cannot add with its reason.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import {
  ALREADY_THERE, BAD_TYPE, COLUMNS, dateText, DROPDOWN_ROWS, eventsWorkbook, HOLIDAYS_LAYER, IN_FILE_TWICE, IN_RECYCLE_BIN, importRows,
  LAYER_NOT_FOUND, LISTS_SHEET, LOCAL_IN_TOP, NO_LAYER_RIGHTS, OLD_FORMAT, timeText, UNIT_NOT_FOUND,
} from '../client/src/files/excel.ts';
import { emptyData } from '../client/src/files/dataModel.ts';
import { CATEGORY_NOT_ALLOWED } from '../client/src/categoryScope.ts';
import { LOCATION_REQUIRED } from '../client/src/locationRules.ts';
import { chosenLabel, currentMonthRange, excelOwners, settingsButtonLabel, transferTab } from '../client/src/excelTool.ts';
import { ADMIN } from '../client/src/files/rules.ts';
import { DELETED_LAYER, DELETED_UNIT } from '../client/src/orphans.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const read = (file: string) => fs.readFileSync(new URL(`../client/src/${file}`, import.meta.url), 'utf8');
const HEADERS = ['כותרת', 'תאריך התחלה', 'תאריך סיום', 'שעת התחלה', 'שעת סיום', 'מסגרת / שכבה', 'קטגוריה', 'סוג מופע'];

async function load(file: ArrayBuffer) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(file);
  return workbook;
}
const cells = (row: ExcelJS.Row) => Array.from({ length: 8 }, (_, index) => row.getCell(index + 1).value);
function rowsOf(workbook: ExcelJS.Workbook) {
  const rows: unknown[][] = [];
  workbook.getWorksheet('מופעים')!.eachRow((row, number) => {
    if (number > 1) rows.push(cells(row));
  });
  return rows;
}
const day = (iso: string) => new Date(`${iso}T00:00:00Z`);
const time = (hhmm: string) => new Date(Date.UTC(1899, 11, 30, ...(hhmm.split(':').map(Number) as [number, number])));

describe('the Excel events tool (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  let editorA: Api;
  let editorA1: Api;
  let A: any;
  let A1: any;
  let B: any;
  let layer: any;
  let holidays: any;
  let ofB: any;
  let rooms: any;

  /** A file of the tool's layout with these rows (each in the column order). */
  async function fileWith(rows: unknown[][]) {
    const workbook = await load(await admin.reopen().backend!.templateFile());
    const sheet = workbook.getWorksheet('מופעים')!;
    for (const row of rows) sheet.addRow(row);
    return (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
  }
  const events = async () => admin.reopen()('GET', '/api/events?internal=1');

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    // הארגון > חטיבה א > גדוד 11; הארגון > חטיבה ב
    A = await admin('POST', '/api/units', { name: 'חטיבה א', parentId: 'U-ROOT' });
    A1 = await admin('POST', '/api/units', { name: 'גדוד 11', parentId: A.id });
    B = await admin('POST', '/api/units', { name: 'חטיבה ב', parentId: 'U-ROOT' });
    layer = await admin('POST', '/api/layers', { name: 'אירועי פיקוד', color: '#8250df', kind: 'מופעים', editors: [] });
    holidays = await admin('POST', '/api/layers', { name: 'חגים', color: '#d4a72c', kind: 'חגים', editors: [] });
    ofB = await admin('POST', '/api/categories', { name: 'של ב', color: '#953800', ownerUnit: B.id, ownerScope: 'self' });
    rooms = await admin('POST', '/api/categories', { name: 'חדרים', color: '#0550ae', needsLocation: true });
    await admin('POST', '/api/users', { username: 'editor-a', fullName: 'עורך א', password: PASSWORD, role: EDITOR, unitId: A.id });
    await admin('POST', '/api/users', { username: 'editor-a1', fullName: 'עורך גדוד', password: PASSWORD, role: EDITOR, unitId: A1.id });
    editorA = site.visitor();
    await editorA.login('editor-a');
    editorA1 = site.visitor();
    await editorA1.login('editor-a1');
  });
  after(() => site.close());

  test('who may export what: an administrator all מסגרות and events layers, an editor their own, a visitor nothing', () => {
    const units = [
      { id: 'R', name: 'פיקוד', parentId: '' }, { id: 'A', name: 'חטיבה א', parentId: 'R' }, { id: 'A1', name: 'גדוד 11', parentId: 'A' },
      { id: 'B', name: 'חטיבה ב', parentId: 'R' },
    ].map((unit, order) => ({ ...unit, color: '', order, icon: '' })) as any[];
    const layers = [{ id: 'L', name: 'אירועי פיקוד', kind: 'מופעים' }, { id: 'H', name: 'חגים', kind: 'חגים' }] as any[];
    const all = excelOwners({ role: ADMIN, unitId: '' }, units, layers);
    assert.deepEqual(all.units.map((unit) => unit.label), ['פיקוד', 'פיקוד / חטיבה א', 'פיקוד / חטיבה א / גדוד 11', 'פיקוד / חטיבה ב']);
    assert.deepEqual(all.layers.map((layer) => layer.label), ['שכבה: אירועי פיקוד'], 'never a holidays layer');
    // Beneath (A1), above (R), another branch (B).
    const own = excelOwners({ role: EDITOR, unitId: 'A' }, units, layers);
    assert.deepEqual(own.units.map((unit) => unit.id), ['A', 'A1']);
    assert.deepEqual(own.layers, [], 'an editor imports into no layer, even one they edit');
    assert.deepEqual(excelOwners({ role: EDITOR, unitId: 'A1' }, units, layers).units.map((unit) => unit.id), ['A1']);
    assert.deepEqual(excelOwners(null, units, layers), { units: [], layers: [] });
    assert.deepEqual(currentMonthRange('2026-02-14'), { from: '2026-02-01', to: '2026-02-28' });
    assert.deepEqual(currentMonthRange('2028-02-03'), { from: '2028-02-01', to: '2028-02-29' });
    assert.equal(chosenLabel(3), '3 מסגרות נבחרו');
  });

  test('the export: the chosen dates and מסגרות in eight columns, whatever the screen filter; an editor only their own', async () => {
    const at = (title: string, unitId: string, startDate: string, more = {}) =>
      admin('POST', '/api/events', { title, startDate, endDate: startDate, unitId, categoryId: 'C-EVENT', ...more });
    await at('בחטיבה א', A.id, '2027-03-05', { startTime: '08:30', endTime: '10:00', internal: false });
    await at('בגדוד', A1.id, '2027-03-31', { internal: true });
    await at('בחטיבה ב', B.id, '2027-03-10');
    await at('לפני הטווח', A.id, '2027-02-28');
    await at('בשכבה', '', '2027-03-12', { layerId: layer.id });
    await admin('POST', '/api/events', { title: 'חג', startDate: '2027-03-15', endDate: '2027-03-15', layerId: holidays.id });
    // Across the start of the range: overlaps it.
    await admin('POST', '/api/events', { title: 'ארוך', startDate: '2027-02-27', endDate: '2027-03-02', unitId: A.id, categoryId: 'C-MEETING' });

    const choice = { from: '2027-03-01', to: '2027-03-31', units: [A.id, A1.id], layers: [layer.id, holidays.id] };
    const workbook = await load(await admin.reopen().backend!.exportFile(choice));
    const sheet = workbook.getWorksheet('מופעים')!;
    assert.deepEqual(cells(sheet.getRow(1)), HEADERS);
    assert.equal(sheet.getRow(1).cellCount, 8, 'nothing more: no id, description, place, status, graph, lock or block');
    assert.deepEqual(rowsOf(workbook), [
      ['ארוך', day('2027-02-27'), day('2027-03-02'), null, null, 'הארגון / חטיבה א', 'ישיבה', 'ציבורי (כולם)'],
      ['בחטיבה א', day('2027-03-05'), day('2027-03-05'), time('08:30'), time('10:00'), 'הארגון / חטיבה א', 'אירוע', 'ציבורי (כולם)'],
      ['בשכבה', day('2027-03-12'), day('2027-03-12'), null, null, 'שכבה: אירועי פיקוד', 'אירוע', 'ציבורי (כולם)'],
      ['בגדוד', day('2027-03-31'), day('2027-03-31'), null, null, 'הארגון / חטיבה א / גדוד 11', 'אירוע', 'מקומי'],
    ]);
    assert.equal(sheet.getCell('D3').numFmt, 'hh:mm');
    assert.equal(sheet.getCell('B3').numFmt, 'dd/mm/yyyy');

    // An editor: what is not theirs (another branch, a layer) is left out even when asked for.
    const asked = { ...choice, units: [A1.id, B.id], layers: [layer.id] };
    assert.deepEqual(rowsOf(await load(await editorA.reopen().backend!.exportFile(asked))).map((row) => row[0]), ['בגדוד']);
    assert.deepEqual(rowsOf(await load(await editorA1.reopen().backend!.exportFile({ ...choice, units: [A.id, A1.id] }))).map((row) => row[0]), ['בגדוד']);
    // Nothing chosen: no rows; a visitor who is not logged in: refused.
    assert.deepEqual(rowsOf(await load(await admin.reopen().backend!.exportFile({ ...choice, units: [], layers: [] }))), []);
    await assert.rejects(site.visitor().backend!.exportFile(choice), refused(401));
    await assert.rejects(site.visitor().backend!.templateFile(), refused(401));
    await assert.rejects(admin.reopen().backend!.exportFile({ ...choice, from: '2027-04-01' }), refused(400));
  });

  test('the dropdowns come from a very hidden sheet, by role; the empty file has them and no rows', async () => {
    const template = await load(await admin.reopen().backend!.templateFile());
    assert.deepEqual(rowsOf(template), []);
    assert.deepEqual(cells(template.getWorksheet('מופעים')!.getRow(1)), HEADERS);
    const lists = template.getWorksheet(LISTS_SHEET)!;
    assert.equal(lists.state, 'veryHidden');
    const column = (sheet: ExcelJS.Worksheet, letter: string) => {
      const values: unknown[] = [];
      for (let row = 1; sheet.getCell(`${letter}${row}`).value; row += 1) values.push(sheet.getCell(`${letter}${row}`).value);
      return values;
    };
    // Layers always come before מסגרות.
    assert.deepEqual(column(lists, 'A'), ['שכבה: אירועי פיקוד', 'הארגון', 'הארגון / חטיבה א', 'הארגון / חטיבה א / גדוד 11', 'הארגון / חטיבה ב']);
    assert.ok(column(lists, 'B').includes('של ב'));
    assert.ok(!column(lists, 'B').includes('חדרים'), 'not a category that needs a place');
    assert.deepEqual(column(lists, 'C'), ['מקומי', 'משותף', 'ציבורי (כולם)']);
    const validations = (template.getWorksheet('מופעים') as any).dataValidations.model;
    for (const [cell, letter, count] of [['F2', 'A', 5], [`F${DROPDOWN_ROWS}`, 'A', 5], ['G2', 'B', column(lists, 'B').length], ['H2', 'C', 3]] as const) {
      assert.equal(validations[cell]?.type, 'list', cell);
      assert.deepEqual(validations[cell].formulae, [`'${LISTS_SHEET}'!$${letter}$1:$${letter}$${count}`], cell);
    }
    assert.equal(validations[`F${DROPDOWN_ROWS + 1}`], undefined);

    // An editor's: their own מסגרות only, and only the categories allowed in one of them.
    const own = (await load(await editorA.reopen().backend!.templateFile())).getWorksheet(LISTS_SHEET)!;
    assert.deepEqual(column(own, 'A'), ['הארגון / חטיבה א', 'הארגון / חטיבה א / גדוד 11']);
    assert.ok(!column(own, 'B').includes('של ב'));
    assert.ok(column(own, 'B').includes('אירוע'));
  });

  test('the dropdowns reach 1000 rows past a long export', async () => {
    const data = emptyData();
    const user = { id: 'U', username: 'admin', role: ADMIN, unitId: '', active: true } as any;
    const many = Array.from({ length: 1500 }, (_, index) => ({
      id: `E${index}`, title: `מופע ${index}`, startDate: '2027-01-01', endDate: '2027-01-01', startTime: '', endTime: '', unitId: 'U-ROOT',
      layerId: '', categoryId: 'C-EVENT', location: '', description: '', status: 'מתוכנן', showInGraph: false, blockedUnits: '', locked: false,
    })) as any[];
    const sheet = (await load(await eventsWorkbook(data, user, many))).getWorksheet('מופעים') as any;
    assert.equal(sheet.dataValidations.model.F2501?.type, 'list');
    assert.equal(sheet.dataValidations.model.F2502, undefined);
  });

  test('a file in the old layout is refused whole', async () => {
    const old = new ExcelJS.Workbook();
    old.addWorksheet('מופעים').addRow(['מזהה', ...HEADERS]);
    await assert.rejects(admin.reopen().backend!.importFile((await old.xlsx.writeBuffer()) as ArrayBuffer, true), (error: any) => error.status === 400 && error.message === OLD_FORMAT);
    const missing = new ExcelJS.Workbook();
    missing.addWorksheet('מופעים').addRow(HEADERS.slice(0, 7));
    await assert.rejects(admin.reopen().backend!.importFile((await missing.xlsx.writeBuffer()) as ArrayBuffer, true), (error: any) => error.message === OLD_FORMAT);
    assert.equal(OLD_FORMAT, 'הקובץ בפורמט ישן. יש לייצא קובץ חדש מהאתר ולהעתיק אליו את השורות.');
  });

  test('an exported file imported again adds nothing: every row "already exists"', async () => {
    const exported = await admin.reopen().backend!.exportFile({ from: '2027-03-01', to: '2027-03-31', units: [A.id, A1.id], layers: [layer.id] });
    const report = await admin.reopen().backend!.importFile(exported, false);
    assert.equal(report.added, 0);
    assert.equal(report.applied, false);
    assert.deepEqual(report.invalid.map((row: any) => row.error), Array(4).fill(ALREADY_THERE));
  });

  test('times: time cells, a part of a day and typed "8:30"; dates: cells, typed and day numbers', async () => {
    assert.equal(timeText(time('08:30')), '08:30');
    assert.equal(timeText(new Date(time('08:30').getTime() - 1)), '08:30', 'a millisecond off');
    assert.equal(timeText(0.5), '12:00');
    assert.equal(timeText('8:30'), '08:30');
    assert.equal(timeText('08:30:00'), '08:30');
    assert.equal(timeText('25:00'), '25:00', 'left as typed, to be refused');
    assert.equal(timeText(''), '');
    assert.equal(dateText(day('2027-05-04')), '2027-05-04');
    assert.equal(dateText('4/5/2027'), '2027-05-04');
    assert.equal(dateText('2027-05-04'), '2027-05-04');
    assert.equal(dateText(46511), '2027-05-04');

    const file = await fileWith([
      ['שעה כתא', day('2027-05-04'), null, time('09:15'), time('11:00'), 'הארגון / חטיבה ב', 'אירוע', ''],
      ['שעה בטקסט', '04/05/2027', '', '8:30', '9:45', 'חטיבה ב', 'אירוע', ''],
      ['רק התחלה', day('2027-05-04'), null, '7:00', null, 'הארגון / חטיבה ב', 'אירוע', ''],
    ]);
    const report = await admin.reopen().backend!.importFile(file, false);
    assert.deepEqual([report.added, report.invalid], [3, []]);
    const added = (await events()).filter((event: any) => event.startDate === '2027-05-04');
    const byTitle = (title: string) => added.find((event: any) => event.title === title);
    assert.deepEqual([byTitle('שעה כתא').startTime, byTitle('שעה כתא').endTime], ['09:15', '11:00']);
    assert.deepEqual([byTitle('שעה בטקסט').startTime, byTitle('שעה בטקסט').endTime, byTitle('שעה בטקסט').unitId], ['08:30', '09:45', B.id]);
    assert.deepEqual([byTitle('רק התחלה').startTime, byTitle('רק התחלה').endTime], ['07:00', '']);
  });

  test('an imported event: the first status, the new-event graph default, not locked, never blocking, logged', async () => {
    const file = await fileWith([
      ['יום אחד', day('2027-06-01'), null, null, null, 'הארגון / חטיבה ב', 'אירוע', 'ציבורי (כולם)'],
      ['כמה ימים', day('2027-06-01'), day('2027-06-03'), null, null, 'הארגון / חטיבה ב', 'אירוע', 'ציבורי (כולם)'],
    ]);
    assert.equal((await admin.reopen().backend!.importFile(file, false)).added, 2);
    const statuses = await admin('GET', '/api/statuses');
    for (const event of (await events()).filter((candidate: any) => candidate.startDate === '2027-06-01')) {
      assert.equal(event.status, statuses[0].name);
      assert.equal(event.showInGraph, event.title === 'כמה ימים');
      assert.equal(event.locked, false);
      assert.equal(event.blockedUnits, '');
      assert.deepEqual(event.links, []);
      assert.equal(event.createdBy, 'admin');
    }
    const changes = await admin.reopen()('GET', '/api/changes?internal=1');
    assert.ok(changes.some((change: any) => change.action === 'יצירה' && change.title === 'כמה ימים'));
  });

  test('the type: blank takes the מסגרת default, "משותף" is the level above (own branch in a top מסגרת), "מקומי" never in a top one', async () => {
    const file = await fileWith([
      ['ריק בחטיבה', day('2027-07-01'), null, null, null, 'הארגון / חטיבה א', 'אירוע', ''],
      ['ריק בארגון', day('2027-07-01'), null, null, null, 'הארגון', 'אירוע', ''],
      ['משותף בחטיבה', day('2027-07-01'), null, null, null, 'הארגון / חטיבה א', 'אירוע', 'משותף'],
      ['משותף בארגון', day('2027-07-01'), null, null, null, 'הארגון', 'אירוע', 'משותף'],
      ['מקומי בחטיבה', day('2027-07-01'), null, null, null, 'הארגון / חטיבה א', 'אירוע', 'מקומי'],
      ['מקומי בארגון', day('2027-07-01'), null, null, null, 'הארגון', 'אירוע', 'מקומי'],
      ['שכבה מקומי', day('2027-07-01'), null, null, null, 'שכבה: אירועי פיקוד', 'אירוע', 'מקומי'],
      ['סוג אחר', day('2027-07-01'), null, null, null, 'הארגון', 'אירוע', 'סודי'],
    ]);
    const report = await admin.reopen().backend!.importFile(file, false);
    assert.deepEqual(report.invalid.map((row: any) => [row.title, row.error]), [['מקומי בארגון', LOCAL_IN_TOP], ['סוג אחר', BAD_TYPE]]);
    const level = (title: string) => {
      const event = added.find((candidate: any) => candidate.title === title);
      return [event.internal === true, event.audience ?? ''];
    };
    const added = (await events()).filter((event: any) => event.startDate === '2027-07-01');
    assert.deepEqual(level('ריק בחטיבה'), [true, ''], 'a second-level מסגרת starts out local');
    assert.deepEqual(level('ריק בארגון'), [false, '']);
    assert.deepEqual(level('משותף בחטיבה'), [false, 'parent']);
    assert.deepEqual(level('משותף בארגון'), [true, '']);
    assert.deepEqual(level('מקומי בחטיבה'), [true, '']);
    assert.deepEqual(level('שכבה מקומי'), [false, ''], "a layer's event is everyone's: the type is not read");
  });

  test('each row that cannot be added is skipped with its reason', async () => {
    const kept = await admin('POST', '/api/events', { title: 'קיים', startDate: '2027-08-01', endDate: '2027-08-01', unitId: A.id, categoryId: 'C-EVENT' });
    const binned = await admin('POST', '/api/events', { title: 'נמחק', startDate: '2027-08-01', endDate: '2027-08-01', unitId: A.id, categoryId: 'C-EVENT' });
    await admin('DELETE', `/api/events/${binned.id}`);
    const row = (title: string, owner: string, category = 'אירוע', more: unknown[] = []) =>
      [title, day('2027-08-01'), null, more[0] ?? null, more[1] ?? null, owner, category, more[2] ?? ''];
    const file = await fileWith([
      row('קיים', 'הארגון / חטיבה א'),
      row('נמחק', 'הארגון / חטיבה א'),
      // The same event in the מסגרת above: for everyone, an administrator too.
      row('קיים', 'הארגון / חטיבה א / גדוד 11'),
      row('קטגוריה זרה', 'הארגון / חטיבה א', 'של ב'),
      row('צריך מיקום', 'הארגון / חטיבה א', 'חדרים'),
      row('סיום בלי התחלה', 'הארגון / חטיבה א', 'אירוע', [null, '10:00']),
      row('סיום לפני התחלה', 'הארגון / חטיבה א', 'אירוע', ['10:00', '09:00']),
      row('אין כזו', 'הארגון / חטיבה ג'),
      row('אין שכבה', 'שכבה: אין כזו'),
      row('לחג', 'שכבה: חגים'),
      row('פעמיים', 'הארגון / חטיבה ב'),
      row('פעמיים', 'הארגון / חטיבה ב'),
      row('תקין', 'הארגון / חטיבה ב'),
    ]);
    const preview = await admin.reopen().backend!.importFile(file, true);
    assert.deepEqual(preview.invalid.map((bad: any) => [bad.row, bad.title, bad.error]), [
      [2, 'קיים', ALREADY_THERE],
      [3, 'נמחק', IN_RECYCLE_BIN],
      [4, 'קיים', "מופע זהה כבר קיים במסגרת 'חטיבה א'."],
      [5, 'קטגוריה זרה', CATEGORY_NOT_ALLOWED],
      [6, 'צריך מיקום', LOCATION_REQUIRED],
      [7, 'סיום בלי התחלה', 'שעת סיום דורשת שעת התחלה'],
      [8, 'סיום לפני התחלה', 'שעת הסיום לפני שעת ההתחלה'],
      [9, 'אין כזו', UNIT_NOT_FOUND],
      [10, 'אין שכבה', LAYER_NOT_FOUND],
      [11, 'לחג', HOLIDAYS_LAYER],
      [13, 'פעמיים', IN_FILE_TWICE(12)],
    ]);
    assert.equal(IN_RECYCLE_BIN, 'המופע נמחק, מי שמחק אותו יכול לשחזר אותו מסל המחזור');
    assert.deepEqual([preview.added, preview.applied], [2, false]);
    const report = await admin.reopen().backend!.importFile(file, false);
    assert.deepEqual(report.invalid, preview.invalid, 'the import does what its report said');
    assert.equal(report.added, 2);
    assert.equal((await events()).filter((event: any) => event.title === 'פעמיים').length, 1);
    assert.ok((await events()).some((event: any) => event.id === kept.id && event.version === 1), 'an existing event is never changed');
  });

  test('a deleted מסגרת or layer is never matched, nor are the words "מסגרת שנמחקה" / "שכבה שנמחקה"', async () => {
    const goneUnit = await admin('POST', '/api/units', { name: 'זמנית', parentId: 'U-ROOT' });
    const goneLayer = await admin('POST', '/api/layers', { name: 'שכבה זמנית', color: '#8250df', kind: 'מופעים', editors: [] });
    await admin.reopen()('DELETE', `/api/units/${goneUnit.id}`);
    await admin.reopen()('DELETE', `/api/layers/${goneLayer.id}`);
    // Real ones named like the words: a row naming them by those words is still not put there.
    const named = await admin.reopen()('POST', '/api/units', { name: DELETED_UNIT, parentId: 'U-ROOT' });
    const namedLayer = await admin.reopen()('POST', '/api/layers', { name: DELETED_LAYER, color: '#0550ae', kind: 'מופעים', editors: [] });
    try {
      const row = (title: string, owner: string) => [title, day('2027-12-20'), null, null, null, owner, 'אירוע', 'ציבורי (כולם)'];
      const file = await fileWith([
        row('מסגרת שנמחקה', 'הארגון / זמנית'),
        row('בשם בלבד', 'זמנית'),
        row('שכבה שנמחקה', 'שכבה: שכבה זמנית'),
        row('המילים', DELETED_UNIT),
        row('המילים בנתיב', `הארגון / ${DELETED_UNIT}`),
        row('מילות שכבה', `שכבה: ${DELETED_LAYER}`),
        row('מילות שכבה בלי תחילית', DELETED_LAYER),
      ]);
      const report = await admin.reopen().backend!.importFile(file, true);
      assert.equal(report.added, 0);
      assert.deepEqual(report.invalid.map((bad: any) => bad.error), [
        UNIT_NOT_FOUND, UNIT_NOT_FOUND, LAYER_NOT_FOUND, UNIT_NOT_FOUND, UNIT_NOT_FOUND, LAYER_NOT_FOUND, LAYER_NOT_FOUND,
      ]);
    } finally {
      await admin.reopen()('DELETE', `/api/units/${named.id}`);
      await admin.reopen()('DELETE', `/api/layers/${namedLayer.id}`);
    }
  });

  test('an editor imports into their own מסגרות only: not above, not another branch, not a layer', async () => {
    const row = (title: string, owner: string) => [title, day('2027-09-01'), null, null, null, owner, 'אירוע', 'ציבורי (כולם)'];
    const file = await fileWith([
      row('שלי', 'הארגון / חטיבה א'),
      row('מתחתיי', 'הארגון / חטיבה א / גדוד 11'),
      row('מעליי', 'הארגון'),
      row('ענף אחר', 'הארגון / חטיבה ב'),
      row('בשכבה', 'שכבה: אירועי פיקוד'),
    ]);
    const report = await editorA.reopen().backend!.importFile(file, false);
    assert.deepEqual(report.invalid.map((bad: any) => [bad.title, bad.error]), [
      ['מעליי', 'אין לך הרשאה לערוך מופעים של מסגרת זו'],
      ['ענף אחר', 'אין לך הרשאה לערוך מופעים של מסגרת זו'],
      ['בשכבה', NO_LAYER_RIGHTS],
    ]);
    assert.equal(report.added, 2);
    const mine = (await events()).filter((event: any) => event.startDate === '2027-09-01');
    assert.ok(mine.every((event: any) => event.createdBy === 'editor-a'));
    // The editor's import kept a safety copy too.
    const copies = (await admin.reopen()('GET', '/api/backups')).filter((backup: any) => backup.beforeRestore);
    assert.ok(copies.some((backup: any) => backup.label === 'לפני ייבוא מאקסל'));
    await assert.rejects(site.visitor().backend!.importFile(file, true), refused(401));
  });

  test('approval: a row is skipped only when the site would ask this user for it; "מקומי" goes through', async () => {
    await admin('PUT', `/api/units/${A1.id}/approval`, { needsApproval: true });
    try {
      const row = (title: string, type: string) => [title, day('2027-10-01'), null, null, null, 'הארגון / חטיבה א / גדוד 11', 'אירוע', type];
      const file = await fileWith([row('ציבורי', 'ציבורי (כולם)'), row('מקומי', 'מקומי')]);
      // The editor of the marked מסגרת itself: asked, except for a local event.
      const own = await editorA1.reopen().backend!.importFile(file, true);
      assert.deepEqual(own.invalid.map((bad: any) => bad.title), ['ציבורי']);
      assert.match(own.invalid[0].error, /דורשת אישור/);
      // The editor of the מסגרת above, and an administrator: never asked.
      assert.deepEqual((await editorA.reopen().backend!.importFile(file, true)).invalid, []);
      assert.deepEqual((await admin.reopen().backend!.importFile(file, true)).invalid, []);
    } finally {
      await admin('PUT', `/api/units/${A1.id}/approval`, { needsApproval: false });
    }
  });

  test('blocked dates hold editors (as on the site), not an administrator', async () => {
    await admin('POST', '/api/events', {
      title: 'חוסם', startDate: '2027-11-01', endDate: '2027-11-03', unitId: 'U-ROOT', categoryId: 'C-EVENT', blockedUnits: [A.id],
    });
    const file = await fileWith([['בימים החסומים', day('2027-11-02'), null, null, null, 'הארגון / חטיבה א', 'אירוע', 'ציבורי (כולם)']]);
    const blocked = await editorA.reopen().backend!.importFile(file, true);
    assert.equal(blocked.added, 0);
    assert.match(blocked.invalid[0].error, /^התאריכים חסומים להוספת מופעים בגלל "חוסם"/);
    assert.equal((await admin.reopen().backend!.importFile(file, true)).added, 1);
  });

  test('a save cut short and made again neither adds twice nor loses a row', () => {
    const data = emptyData();
    const user = { id: 'U', username: 'admin', role: ADMIN, unitId: '', active: true } as any;
    const record = (title: string) => ({ title, startDate: '2027-12-01', endDate: '', startTime: '', endTime: '', owner: 'הארגון', category: 'אירוע', type: '' });
    const rows = [{ row: 2, record: record('ראשון'), id: 'E-1' }, { row: 3, record: record('שני'), id: 'E-2' }, { row: 4, record: record('ראשון'), id: 'E-3' }];
    const first = importRows(rows, data, user, false, '', '2027-01-01T00:00:00.000Z');
    const again = importRows(rows, data, user, false, '', '2027-01-01T00:00:00.000Z');
    assert.deepEqual(again, first);
    assert.equal(first.added, 2);
    assert.deepEqual(data.events.map((event) => event.id), ['E-1', 'E-2']);
    assert.deepEqual(first.invalid.map((bad) => bad.error), [IN_FILE_TWICE(2)]);
    assert.equal(COLUMNS.length, 8);
  });

  test('the settings: an editor gets the Excel tab alone, and the header has no export in the SharePoint build', () => {
    assert.deepEqual(transferTab(EDITOR, true), { shown: true, label: 'ייבוא וייצוא לאקסל', excelOnly: true });
    assert.deepEqual(transferTab(ADMIN, true), { shown: true, label: 'ייבוא וגיבוי', excelOnly: false });
    assert.equal(transferTab(EDITOR, false).shown, false, 'the server version: as before');
    assert.equal(settingsButtonLabel(false, false, true), 'הגדרות');
    assert.equal(settingsButtonLabel(false, true, true), 'הגדרות');
    assert.equal(settingsButtonLabel(true, false, true), 'הגדרות');
    assert.equal(settingsButtonLabel(false, false, false), 'ניהול מסגרות');

    const tab = read('TransferTab.tsx');
    const panel = tab.slice(tab.indexOf('export function TransferTab'));
    // An editor's tab returns the Excel panel before any backup, restore, file data or diagnostics.
    const early = panel.indexOf('if (excelOnly) return <ExcelPanel');
    assert.ok(early > 0 && early < panel.indexOf('שחזור מגיבוי') && early < panel.indexOf('<DataFilesPanel') && early < panel.indexOf('אבחון'));
    assert.match(panel, /if \(excelOnly\) return;\s+fetchBackups/, 'nor are the backups even asked for');
    // An administrator's tab loads the backups, the damaged files, the folder status and the
    // diagnostics as soon as it opens (a refactor once dropped this, leaving them all empty).
    const load = panel.slice(panel.indexOf('const loadBackups = useCallback('));
    assert.ok(load.length < panel.length, 'loadBackups is in TransferTab');
    for (const fetch of ['fetchBackups()', 'fetchSiteState()', 'fetchSharePointStatus()', 'fetchDiagnostics()']) {
      assert.ok(load.indexOf(fetch) < load.indexOf('}, [excelOnly]);'), fetch);
    }
    assert.match(load, /^const loadBackups = useCallback\([\s\S]*?\}, \[excelOnly\]\);\s+useEffect\(loadBackups, \[loadBackups\]\);/, 'run on opening the tab');
    for (const text of ['ייבוא וייצוא לאקסל', 'בחר הכל', 'נקה', 'הורדת קובץ ריק לייבוא', 'ייבוא מאקסל', 'מתאריך', 'עד תאריך']) assert.ok(tab.includes(text), text);
    assert.match(tab, /<Dropdown label=\{chosenLabel\(chosen\.length\)\}/, "the filter bar's dropdown");
    assert.match(read('SettingsPage.tsx'), /transferTab\(currentUser\.role, FILE_ONLY\)/);
    assert.match(read('AppHeader.tsx'), /\{onExport && \(/);
    assert.match(read('App.tsx'), /onExport=\{FILE_ONLY \? undefined :/);
    assert.match(read('App.tsx'), /settingsLabel=\{settingsButtonLabel\(/);
  });
});
