import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, test } from 'node:test';
import ExcelJS from 'exceljs';
import { SHEETS } from '../server/store/schema.js';
import { createTestServer, sampleEvent as sample } from './helpers.js';

let ctx;
let config;
let api;
const sheetRows = (name) => ctx.sheetRows(name);

before(async () => {
  ctx = await createTestServer();
  config = ctx.config;
  api = ctx.client();
  assert.equal((await api.login('admin')).status, 200);
});

after(() => ctx.cleanup());

test('a new workbook has the five sheets with their headers', async () => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(config.file);
  for (const sheet of Object.values(SHEETS)) {
    const ws = workbook.getWorksheet(sheet.name);
    assert.ok(ws, sheet.name);
    assert.deepEqual(ws.getRow(1).values.slice(1), sheet.columns.map((c) => c.header));
  }
});

test('a daily backup is taken on startup', async () => {
  const backups = await fs.readdir(config.backupDir);
  assert.equal(backups.length, 1);
  assert.match(backups[0], /^calendar-\d{4}-\d{2}-\d{2}\.xlsx$/);
});

test('an event added through the API is in the file and survives a restart', async () => {
  const response = await api('POST', '/api/events', sample());
  assert.equal(response.status, 201);
  const created = await response.json();
  assert.equal(created.version, 1);
  assert.equal(created.status, 'מתוכנן');

  const rows = await sheetRows(SHEETS.events.name);
  const row = rows.find((r) => r[0] === created.id);
  assert.equal(row[1], 'כנס שנתי');
  assert.ok(row[2] instanceof Date, 'stored as a real Excel date');
  assert.equal(row[2].toISOString(), '2026-11-03T00:00:00.000Z');

  await ctx.stop();
  await ctx.start();
  const events = await (await api('GET', '/api/events')).json();
  assert.deepEqual(events.find((e) => e.id === created.id), created);
});

test('invalid events are rejected and nothing is written', async () => {
  const countBefore = (await (await api('GET', '/api/events')).json()).length;
  const bad = [
    sample({ title: '' }),
    sample({ startDate: '2026-02-30' }),
    sample({ endDate: '2026-11-01' }),
    sample({ unitId: 'U-NONE' }),
    sample({ categoryId: 'C-NONE' }),
    sample({ status: 'אחר' }),
    sample({ startTime: '25:00' }),
  ];
  for (const body of bad) {
    const response = await api('POST', '/api/events', body);
    assert.equal(response.status, 400, JSON.stringify(body));
    assert.ok((await response.json()).error);
  }
  assert.equal((await (await api('GET', '/api/events')).json()).length, countBefore);
});

test('a stale version is refused instead of overwriting', async () => {
  const created = await (await api('POST', '/api/events', sample({ title: 'ישיבה' }))).json();

  const first = await api('PUT', `/api/events/${created.id}`, { title: 'ישיבה א', version: 1 });
  assert.equal(first.status, 200);
  assert.equal((await first.json()).version, 2);

  const second = await api('PUT', `/api/events/${created.id}`, { title: 'ישיבה ב', version: 1 });
  assert.equal(second.status, 409);

  // The client resolves the conflict from the latest copy of the event.
  const latest = await (await api('GET', `/api/events/${created.id}`)).json();
  assert.equal(latest.version, 2);
  assert.equal(latest.updatedBy, 'admin');
  assert.equal((await api('GET', '/api/events/E-NONE')).status, 404);

  const events = await (await api('GET', '/api/events')).json();
  assert.equal(events.find((e) => e.id === created.id).title, 'ישיבה א');
});

test('20 simultaneous writes are all kept', async () => {
  const responses = await Promise.all(
    Array.from({ length: 20 }, (_, i) => api('POST', '/api/events', sample({ title: `מקביל ${i}` }))),
  );
  assert.ok(responses.every((r) => r.status === 201));

  const titles = (await sheetRows(SHEETS.events.name)).map((r) => r[1]);
  for (let i = 0; i < 20; i++) assert.ok(titles.includes(`מקביל ${i}`), `מקביל ${i}`);
});

test('filters: date range, category, status and free text', async () => {
  const created = await (
    await api('POST', '/api/events', sample({
      title: 'הדרכת בטיחות',
      startDate: '2027-03-10',
      endDate: '2027-03-12',
      categoryId: 'C-TRAINING',
      status: 'מאושר',
    }))
  ).json();
  const ids = async (query) =>
    (await (await api('GET', `/api/events?${query}`)).json()).map((e) => e.id);

  assert.deepEqual(await ids('from=2027-03-12&to=2027-03-31'), [created.id]);
  assert.deepEqual(await ids('from=2027-03-13&to=2027-03-31'), []);
  assert.deepEqual(await ids('categories=C-TRAINING'), [created.id]);
  assert.deepEqual(await ids(`statuses=${encodeURIComponent('מאושר')}`), [created.id]);
  assert.deepEqual(await ids(`q=${encodeURIComponent('בטיחות')}`), [created.id]);
  assert.ok((await ids('units=U-ROOT')).includes(created.id));
});

test('delete removes the event and every change is in the audit log', async () => {
  const created = await (await api('POST', '/api/events', sample({ title: 'למחיקה' }))).json();
  assert.equal((await api('DELETE', `/api/events/${created.id}`)).status, 204);
  assert.equal((await api('DELETE', `/api/events/${created.id}`)).status, 404);

  const actions = (await sheetRows(SHEETS.audit.name))
    .filter((r) => r[3] === created.id)
    .map((r) => r[2]);
  assert.deepEqual(actions, ['יצירה', 'מחיקה']);
});

test('showing in the yearly graph: several days by default, one day not', async () => {
  const post = async (body) => (await api('POST', '/api/events', sample(body))).json();
  const multi = await post({ title: 'גרף רב-יומי' });
  const single = await post({ title: 'גרף חד-יומי', endDate: '2026-11-03' });
  assert.equal(multi.showInGraph, true);
  assert.equal(single.showInGraph, false);

  // The user's explicit choice wins over the default.
  const hiddenMulti = await post({ title: 'גרף מוסתר', showInGraph: false });
  const shownSingle = await post({ title: 'גרף נקודה', endDate: '2026-11-03', showInGraph: true });
  assert.equal(hiddenMulti.showInGraph, false);
  assert.equal(shownSingle.showInGraph, true);

  const inGraph = (await (await api('GET', `/api/events?graph=1&q=${encodeURIComponent('גרף')}`)).json())
    .map((e) => e.title).sort();
  assert.deepEqual(inGraph, ['גרף נקודה', 'גרף רב-יומי']);

  // Stretching a one-day event by dragging puts it in the graph; other edits leave the choice alone.
  const stretched = await (await api('PUT', `/api/events/${single.id}`, { endDate: '2026-11-06', version: 1 })).json();
  assert.equal(stretched.showInGraph, true);
  const renamed = await (await api('PUT', `/api/events/${hiddenMulti.id}`, { title: 'גרף מוסתר 2', version: 1 })).json();
  assert.equal(renamed.showInGraph, false);

  const rows = await sheetRows(SHEETS.events.name);
  const column = rows[0].indexOf('הצגה בגרף');
  assert.equal(rows.find((r) => r[0] === shownSingle.id)[column], 'כן');
  assert.equal(rows.find((r) => r[0] === renamed.id)[column], 'לא');
});

test('a workbook from before the graph column existed still loads, with the default filled in', async () => {
  const before = await (await api('GET', `/api/events?q=${encodeURIComponent('גרף')}`)).json();
  await ctx.stop();

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(config.file);
  const ws = workbook.getWorksheet(SHEETS.events.name);
  ws.spliceColumns(ws.getRow(1).values.indexOf('הצגה בגרף'), 1);
  await workbook.xlsx.writeFile(config.file);

  await ctx.start();
  const after = await (await api('GET', `/api/events?q=${encodeURIComponent('גרף')}`)).json();
  assert.equal(after.length, before.length);
  for (const event of after) {
    assert.equal(event.showInGraph, event.startDate !== event.endDate, event.title);
    assert.equal(event.status, 'מתוכנן', 'the columns after the removed one are still read correctly');
  }
});

test('a second process cannot open a workbook that is in use', async () => {
  const { execFile } = await import('node:child_process');
  const script = `
    import { ExcelStore } from './server/store/excelStore.js';
    import { loadConfig } from './server/config.js';
    await new ExcelStore(loadConfig()).init();
  `;
  const result = await new Promise((resolve) => {
    execFile(
      process.execPath,
      ['--input-type=module', '-e', script],
      { env: { ...process.env, DATA_DIR: path.dirname(config.file) } },
      (error, stdout, stderr) => resolve({ code: error?.code ?? 0, stderr }),
    );
  });
  assert.notEqual(result.code, 0);
  assert.match(result.stderr, /כבר בשימוש/);
});

test('responses carry the security headers', async () => {
  const response = await api('GET', '/api/health');
  assert.match(response.headers.get('content-security-policy'), /default-src 'self'/);
  assert.equal(response.headers.get('x-content-type-options'), 'nosniff');
  assert.equal(response.headers.get('x-powered-by'), null);
});
