import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, test } from 'node:test';
import ExcelJS from 'exceljs';
import { SHEETS } from '../server/store/schema.js';
import { EDITOR } from '../server/users.js';
import { createTestServer, PASSWORD, sampleEvent } from './helpers.js';

const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

let ctx;
let admin;
let cookie;

async function download(query = '') {
  const response = await fetch(`${ctx.base}/api/export${query}`);
  assert.equal(response.status, 200);
  assert.equal(response.headers.get('content-type'), XLSX);
  return Buffer.from(await response.arrayBuffer());
}

async function upload(buffer, { dryRun = false, as = cookie } = {}) {
  return fetch(`${ctx.base}/api/import${dryRun ? '?dryRun=1' : ''}`, {
    method: 'POST',
    headers: { 'content-type': XLSX, cookie: as },
    body: buffer,
  });
}

/** Loads an exported file, lets the test edit its events sheet, and returns the new file. */
async function edit(buffer, change) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  const ws = workbook.getWorksheet(SHEETS.events.name);
  const headers = ws.getRow(1).values;
  const column = (header) => headers.indexOf(header);
  change(ws, column, workbook);
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

const events = async () => (await admin('GET', '/api/events')).json();

before(async () => {
  ctx = await createTestServer();
  admin = ctx.client();
  cookie = (await admin.login('admin')).headers.get('set-cookie').split(';')[0];
  await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
  for (const overrides of [
    { title: 'כנס', location: 'אולם' },
    { title: 'ישיבה', endDate: '2026-11-03', startTime: '09:00', endTime: '10:30', categoryId: 'C-MEETING' },
    { title: 'הדרכה', startDate: '2027-01-10', endDate: '2027-01-12', categoryId: 'C-TRAINING', status: 'מאושר' },
  ]) {
    assert.equal((await admin('POST', '/api/events', sampleEvent(overrides))).status, 201);
  }
});

after(() => ctx.cleanup());

test('anyone can export, and the export follows the filters', async () => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await download('?categories=C-TRAINING'));
  assert.deepEqual(workbook.worksheets.map((ws) => ws.name), ['מופעים', 'מסגרות', 'קטגוריות', 'שכבות']);

  const ws = workbook.getWorksheet('מופעים');
  const headers = ws.getRow(1).values;
  assert.equal(ws.rowCount, 2, 'one header row and the one matching event');
  const row = ws.getRow(2).values;
  assert.equal(row[headers.indexOf('כותרת')], 'הדרכה');
  assert.equal(row[headers.indexOf('שם מסגרת')], 'הארגון');
  assert.equal(row[headers.indexOf('שם קטגוריה')], 'הכשרה');
});

test('importing an exported file changes nothing', async () => {
  const before = await events();
  const fileBefore = await fs.readFile(ctx.config.file);
  const exported = await download();

  const preview = await (await upload(exported, { dryRun: true })).json();
  assert.deepEqual(preview, { added: 0, updated: 0, unchanged: 3, invalid: [], applied: false });

  const applied = await (await upload(exported)).json();
  assert.deepEqual(applied, { added: 0, updated: 0, unchanged: 3, invalid: [], applied: false });
  assert.deepEqual(await events(), before);
  assert.ok(fileBefore.equals(await fs.readFile(ctx.config.file)), 'the workbook was not rewritten');
});

test('an import adds, updates and reports bad rows - only after a real (not dry) run', async () => {
  const before = await events();
  const file = await edit(await download(), (ws, column) => {
    const add = (values) => {
      const row = ws.addRow([]);
      for (const [header, value] of Object.entries(values)) row.getCell(column(header)).value = value;
    };
    // Row 2: an existing event with a new location.
    ws.getRow(2).getCell(column('מיקום')).value = 'חדר ישיבות';
    // New events, without ids. The second gives the unit and category by name only.
    add({ 'כותרת': 'חדש א', 'תאריך התחלה': new Date(Date.UTC(2026, 11, 1)), 'תאריך סיום': new Date(Date.UTC(2026, 11, 3)), 'מזהה מסגרת': 'U-ROOT', 'קטגוריה': 'C-EVENT' });
    add({ 'כותרת': 'חדש ב', 'תאריך התחלה': '15/12/2026', 'שם מסגרת': 'מבצעים', 'שם קטגוריה': 'ישיבה' });
    // Bad rows.
    add({ 'כותרת': '', 'תאריך התחלה': '2026-12-20', 'מזהה מסגרת': 'U-ROOT', 'קטגוריה': 'C-EVENT' });
    add({ 'כותרת': 'מסגרת לא קיימת', 'תאריך התחלה': '2026-12-20', 'מזהה מסגרת': 'U-NONE', 'קטגוריה': 'C-EVENT' });
    add({ 'כותרת': 'תאריך שגוי', 'תאריך התחלה': 'מחר', 'מזהה מסגרת': 'U-ROOT', 'קטגוריה': 'C-EVENT' });
  });

  const preview = await (await upload(file, { dryRun: true })).json();
  assert.deepEqual(
    { added: preview.added, updated: preview.updated, unchanged: preview.unchanged, applied: preview.applied },
    { added: 2, updated: 1, unchanged: 2, applied: false },
  );
  assert.deepEqual(preview.invalid.map((bad) => bad.row), [7, 8, 9]);
  assert.match(preview.invalid[0].error, /כותרת/);
  assert.match(preview.invalid[1].error, /המסגרת/);
  assert.match(preview.invalid[2].error, /תאריך/);
  assert.deepEqual(await events(), before, 'a dry run changes nothing');

  const report = await (await upload(file)).json();
  assert.equal(report.applied, true);
  assert.deepEqual([report.added, report.updated, report.invalid.length], [2, 1, 3]);

  const now = await events();
  assert.equal(now.length, before.length + 2);
  const byTitle = Object.fromEntries(now.map((event) => [event.title, event]));
  assert.equal(byTitle['כנס'].location, 'חדר ישיבות');
  assert.equal(byTitle['כנס'].version, 2);
  assert.equal(byTitle['כנס'].updatedBy, 'admin');
  assert.deepEqual(
    [byTitle['חדש א'].startDate, byTitle['חדש א'].endDate, byTitle['חדש א'].showInGraph],
    ['2026-12-01', '2026-12-03', true],
  );
  const viaNames = byTitle['חדש ב'];
  assert.equal(viaNames.startDate, '2026-12-15');
  assert.equal(viaNames.endDate, '2026-12-15');
  assert.equal(viaNames.categoryId, 'C-MEETING');
  assert.equal(viaNames.showInGraph, false);
  assert.equal((await (await admin('GET', '/api/units')).json()).find((u) => u.id === viaNames.unitId).name, 'מבצעים');

  // The imported changes are in the change log like any other.
  const changes = await (await admin('GET', '/api/changes')).json();
  assert.ok(changes.some((c) => c.title === 'חדש א' && c.action === 'יצירה'));
  assert.ok(changes.some((c) => c.title === 'כנס' && c.action === 'עדכון' && c.changed.includes('מיקום')));
});

test('a file that is not in the expected structure is refused whole', async () => {
  assert.equal((await upload(Buffer.from('not an excel file'))).status, 400);

  // Without the location column, an import would blank every location - so it is not accepted.
  const partial = await edit(await download(), (ws, column) => ws.spliceColumns(column('מיקום'), 1));
  const response = await upload(partial);
  assert.equal(response.status, 400);
  assert.match((await response.json()).error, /מיקום/);

  const noSheet = await edit(await download(), (ws, column, workbook) => workbook.removeWorksheet(ws.id));
  assert.equal((await upload(noSheet)).status, 400);
});

test('import and backups are for administrators only', async () => {
  await admin('POST', '/api/users', {
    username: 'editor', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT',
  });
  const editor = ctx.client();
  const editorCookie = (await editor.login('editor')).headers.get('set-cookie').split(';')[0];
  const file = await download();

  assert.equal((await upload(file, { as: '' })).status, 401);
  assert.equal((await upload(file, { as: editorCookie })).status, 403);
  assert.equal((await editor('GET', '/api/backups')).status, 403);
  assert.equal((await editor('POST', '/api/backups/calendar-2026-01-01.xlsx/restore')).status, 403);
  assert.equal((await ctx.client()('GET', '/api/backups')).status, 401);
});

test('restoring a backup brings back the events and can itself be undone', async () => {
  const backups = await (await admin('GET', '/api/backups')).json();
  assert.equal(backups.length, 1, 'the daily backup, taken before the first change of the day');
  const daily = backups[0];
  assert.equal(daily.beforeRestore, false);

  const before = await events();
  assert.ok(before.length > 0);
  assert.equal((await admin('POST', `/api/backups/${daily.name}/restore`)).status, 204);

  // The daily backup predates every event; users are kept, so the admin is still logged in.
  assert.deepEqual(await events(), []);
  assert.equal((await (await admin('GET', '/api/users')).json()).length, 2);
  assert.equal((await ctx.sheetRows(SHEETS.events.name)).length, 1, 'the file holds only the header row');

  const afterRestore = await (await admin('GET', '/api/backups')).json();
  const undo = afterRestore.find((backup) => backup.beforeRestore);
  assert.ok(undo, 'the state before the restore was saved');
  assert.equal((await admin('POST', `/api/backups/${undo.name}/restore`)).status, 204);
  assert.deepEqual(await events(), before);

  assert.equal((await admin('POST', '/api/backups/calendar-1999-01-01.xlsx/restore')).status, 404);
  assert.equal((await admin('POST', `/api/backups/${encodeURIComponent('../calendar.xlsx')}/restore`)).status, 404);
  assert.ok(await fs.stat(path.join(ctx.config.backupDir, daily.name)));
});
