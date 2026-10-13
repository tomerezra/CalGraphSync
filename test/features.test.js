import assert from 'node:assert/strict';
import { after, before, test } from 'node:test';
import ExcelJS from 'exceljs';
import { SHEETS } from '../server/store/schema.js';
import { EDITOR } from '../server/users.js';
import { createTestServer, PASSWORD, sampleEvent } from './helpers.js';

let ctx;
let admin;
const editors = {};
let units;

const json = async (response, status) => {
  assert.equal(response.status, status, await response.clone().text());
  return status === 204 ? null : response.json();
};
const add = (client, overrides) => client('POST', '/api/events', sampleEvent(overrides));

before(async () => {
  ctx = await createTestServer();
  admin = ctx.client();
  await admin.login('admin');
  const unit = async (name, parentId) => json(await admin('POST', '/api/units', { name, parentId, color: '#112233' }), 201);
  const ops = await unit('מבצעים', 'U-ROOT');
  const north = await unit('צפון', ops.id);
  const hr = await unit('משאבי אנוש', 'U-ROOT');
  // A second top unit, with a branch of its own.
  const other = await unit('ארגון שני', '');
  const otherBranch = await unit('ענף', other.id);
  units = { root: 'U-ROOT', ops: ops.id, north: north.id, hr: hr.id, other: other.id, otherBranch: otherBranch.id };
  for (const [name, unitId] of Object.entries(units)) {
    await json(await admin('POST', '/api/users', {
      username: `${name}-editor`, fullName: name, password: PASSWORD, role: EDITOR, unitId,
    }), 201);
    editors[name] = ctx.client();
    await editors[name].login(`${name}-editor`);
  }
});

after(() => ctx.cleanup());

test('an administrator can block the whole organisation: every editor, in every branch', async () => {
  const blocker = await json(
    await add(admin, {
      title: 'תרגיל כללי', startDate: '2026-11-10', endDate: '2026-11-12', blockedUnits: [units.root, units.other],
    }),
    201,
  );
  assert.equal(blocker.blockedUnits, `${units.root},${units.other}`);

  for (const name of ['ops', 'north', 'hr', 'other', 'otherBranch', 'root']) {
    const refused = await add(editors[name], { unitId: units[name], startDate: '2026-11-12', endDate: '2026-11-14' });
    assert.equal(refused.status, 403, name);
    assert.match((await refused.json()).error, /חסומים.*תרגיל כללי.*הארגון/);
    // Outside the blocked dates there is no restriction.
    await json(await add(editors[name], { unitId: units[name], startDate: '2026-11-13', endDate: '2026-11-14' }), 201);
  }
  // An administrator is never blocked.
  await json(await add(admin, { unitId: units.north, startDate: '2026-11-11', endDate: '2026-11-11' }), 201);
});

test('an editor blocks units beneath their own, and only those', async () => {
  const dates = { startDate: '2026-12-01', endDate: '2026-12-03' };
  // Not their own unit, not another branch, not a unit that does not exist.
  for (const blockedUnits of [[units.ops], [units.hr], [units.north, units.hr]]) {
    assert.equal((await add(editors.ops, { unitId: units.ops, ...dates, blockedUnits })).status, 403);
  }
  assert.equal((await add(admin, { ...dates, blockedUnits: ['U-NONE'] })).status, 400);

  const blocker = await json(
    await add(editors.ops, { title: 'אימון אגפי', unitId: units.ops, ...dates, blockedUnits: [units.north] }),
    201,
  );
  assert.equal(blocker.blockedUnits, units.north);

  const day = { startDate: '2026-12-02', endDate: '2026-12-02' };
  assert.equal((await add(editors.north, { unitId: units.north, ...day })).status, 403);
  // The editor who set the block, other branches and the units above are free.
  await json(await add(editors.ops, { unitId: units.ops, ...day }), 201);
  await json(await add(editors.hr, { unitId: units.hr, ...day }), 201);
  await json(await add(editors.root, { unitId: units.root, ...day }), 201);
  await json(await add(editors.otherBranch, { unitId: units.otherBranch, ...day }), 201);
});

test('an administrator can block any chosen units; a unit beneath a chosen one is covered by it', async () => {
  const dates = { startDate: '2027-01-05', endDate: '2027-01-06' };
  const blocker = await json(
    await add(admin, { title: 'ביקורת', unitId: units.hr, ...dates, blockedUnits: [units.ops, units.north, units.otherBranch] }),
    201,
  );
  assert.equal(blocker.blockedUnits, `${units.ops},${units.otherBranch}`, 'north is beneath ops');

  for (const name of ['ops', 'north', 'otherBranch']) {
    assert.equal((await add(editors[name], { unitId: units[name], ...dates })).status, 403, name);
  }
  for (const name of ['hr', 'root', 'other']) {
    await json(await add(editors[name], { unitId: units[name], ...dates }), 201);
  }

  // An editor who may edit the event cannot touch a block that reaches beyond their own units.
  const kept = await json(await editors.hr('PUT', `/api/events/${blocker.id}`, { title: 'ביקורת שנתית', version: 1 }), 200);
  assert.equal(kept.blockedUnits, blocker.blockedUnits);
  const removal = await editors.hr('PUT', `/api/events/${blocker.id}`, { blockedUnits: [], version: 2 });
  assert.equal(removal.status, 403);
});

test('an event cannot be moved into blocked dates, but one already there can still be edited', async () => {
  const outside = await json(await add(editors.north, { unitId: units.north, startDate: '2026-11-20', endDate: '2026-11-20' }), 201);
  const moved = await editors.north('PUT', `/api/events/${outside.id}`, { startDate: '2026-11-10', endDate: '2026-11-10', version: 1 });
  assert.equal(moved.status, 403);

  const inside = await json(await add(admin, { title: 'כבר שם', unitId: units.north, startDate: '2026-11-10', endDate: '2026-11-10' }), 201);
  const renamed = await json(await editors.north('PUT', `/api/events/${inside.id}`, { title: 'שם חדש', version: 1 }), 200);
  assert.equal(renamed.title, 'שם חדש');
  await json(await editors.north('DELETE', `/api/events/${inside.id}`), 204);
});

test('blocking can be switched off, and the blocking events can be asked for on their own', async () => {
  const blockers = await json(await admin('GET', '/api/events?blocking=1&from=2026-11-01&to=2026-11-30'), 200);
  assert.deepEqual(blockers.map((event) => event.title), ['תרגיל כללי']);

  const off = await json(await admin('PUT', `/api/events/${blockers[0].id}`, { blockedUnits: [], version: blockers[0].version }), 200);
  assert.equal(off.blockedUnits, '');
  await json(await add(editors.hr, { unitId: units.hr, startDate: '2026-11-11', endDate: '2026-11-11' }), 201);
  await json(await admin('PUT', `/api/events/${off.id}`, { blockedUnits: [units.root], version: off.version }), 200);

  const changes = await json(await admin('GET', '/api/changes'), 200);
  assert.ok(changes.some((change) => change.changed.includes('יחידות חסומות')));
});

test('blocking survives an Excel round trip and a restart', async () => {
  const exported = Buffer.from(await (await fetch(`${ctx.base}/api/export`)).arrayBuffer());
  const cookie = (await admin.login('admin')).headers.get('set-cookie').split(';')[0];
  const report = await (await fetch(`${ctx.base}/api/import`, {
    method: 'POST',
    headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', cookie },
    body: exported,
  })).json();
  assert.deepEqual([report.added, report.updated, report.invalid.length], [0, 0, 0]);

  await ctx.stop();
  await ctx.start();
  const blockers = await json(await admin('GET', '/api/events?blocking=1'), 200);
  assert.deepEqual(blockers.map((event) => event.title).sort(), ['אימון אגפי', 'ביקורת שנתית', 'תרגיל כללי']);
});

test('a category can be set to show only the first and last day; the training category is by default', async () => {
  const categories = await json(await ctx.client()('GET', '/api/categories'), 200);
  assert.deepEqual(
    categories.map((category) => [category.name, category.edgesOnly]),
    [['אירוע', false], ['הכשרה', true], ['ישיבה', false]],
  );
  const created = await json(await admin('POST', '/api/categories', { name: 'קורס', color: '#8250df', edgesOnly: true }), 201);
  assert.equal(created.edgesOnly, true);
  const changed = await json(await admin('PUT', `/api/categories/${created.id}`, { edgesOnly: false }), 200);
  assert.deepEqual([changed.name, changed.edgesOnly], ['קורס', false]);
  assert.equal((await editors.ops('PUT', `/api/categories/${created.id}`, { edgesOnly: true })).status, 403);
});

test('pinning the top units is a site setting only an administrator changes', async () => {
  const guest = ctx.client();
  assert.deepEqual(await json(await guest('GET', '/api/settings'), 200), { pinTopUnits: false });
  assert.equal((await guest('PUT', '/api/settings', { pinTopUnits: true })).status, 401);
  assert.equal((await editors.root('PUT', '/api/settings', { pinTopUnits: true })).status, 403);

  assert.deepEqual(await json(await admin('PUT', '/api/settings', { pinTopUnits: true }), 200), { pinTopUnits: true });
  await ctx.stop();
  await ctx.start();
  assert.deepEqual(await json(await guest('GET', '/api/settings'), 200), { pinTopUnits: true });
});

test('a workbook from before these features loads, with everything off', async () => {
  await ctx.stop();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(ctx.config.file);
  workbook.removeWorksheet(workbook.getWorksheet(SHEETS.settings.name).id);
  for (const [sheet, header] of [[SHEETS.events.name, 'יחידות חסומות'], [SHEETS.categories.name, 'רק תחילה וסיום']]) {
    const ws = workbook.getWorksheet(sheet);
    ws.spliceColumns(ws.getRow(1).values.indexOf(header), 1);
  }
  await workbook.xlsx.writeFile(ctx.config.file);
  await ctx.start();

  assert.deepEqual(await json(await admin('GET', '/api/settings'), 200), { pinTopUnits: false });
  assert.deepEqual(await json(await admin('GET', '/api/events?blocking=1'), 200), []);
  const categories = await json(await admin('GET', '/api/categories'), 200);
  assert.ok(categories.every((category) => category.edgesOnly === false));
  // And the next save writes the new columns and sheet.
  await json(await admin('PUT', '/api/settings', { pinTopUnits: true }), 200);
  const saved = new ExcelJS.Workbook();
  await saved.xlsx.readFile(ctx.config.file);
  assert.ok(saved.getWorksheet(SHEETS.settings.name));
});
