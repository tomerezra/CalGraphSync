import assert from 'node:assert/strict';
import { after, before, test } from 'node:test';
import { SHEETS } from '../server/store/schema.js';
import { EDITOR } from '../server/users.js';
import { createTestServer, PASSWORD, sampleEvent } from './helpers.js';

let ctx;
let admin;
let editor;

const json = async (response, status) => {
  assert.equal(response.status, status, await response.clone().text());
  return response.json();
};

before(async () => {
  ctx = await createTestServer();
  admin = ctx.client();
  await admin.login('admin');
});

after(() => ctx.cleanup());

test('an administrator builds and edits the unit tree', async () => {
  const ops = await json(await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' }), 201);
  const north = await json(await admin('POST', '/api/units', { name: 'צפון', parentId: ops.id, color: '#e16f24' }), 201);
  const hr = await json(await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' }), 201);
  assert.deepEqual([ops.order, hr.order, north.order], [1, 2, 1], 'new units go last among their siblings');

  const renamed = await json(await admin('PUT', `/api/units/${north.id}`, { name: 'מרחב צפון', color: '#000000' }), 200);
  assert.deepEqual([renamed.name, renamed.color, renamed.parentId], ['מרחב צפון', '#000000', ops.id]);

  const moved = await json(await admin('PUT', `/api/units/${north.id}`, { parentId: hr.id }), 200);
  assert.equal(moved.parentId, hr.id);

  const rows = await ctx.sheetRows(SHEETS.units.name);
  assert.ok(rows.some((row) => row[0] === north.id && row[1] === 'מרחב צפון' && row[2] === hr.id));
});

test('invalid units are rejected', async () => {
  const units = await (await admin('GET', '/api/units')).json();
  const ops = units.find((unit) => unit.name === 'מבצעים');
  const hr = units.find((unit) => unit.name === 'משאבי אנוש');
  const north = units.find((unit) => unit.name === 'מרחב צפון');

  const bad = [
    { name: '', parentId: 'U-ROOT', color: '#112233' },
    { name: 'חדשה', parentId: 'U-NONE', color: '#112233' },
    { name: 'חדשה', parentId: 'U-ROOT', color: 'red' },
    { name: 'מבצעים', parentId: 'U-ROOT', color: '#112233' },
  ];
  for (const body of bad) {
    assert.equal((await admin('POST', '/api/units', body)).status, 400, JSON.stringify(body));
  }
  // A unit cannot be moved beneath itself or beneath its own sub-unit.
  assert.equal((await admin('PUT', `/api/units/${hr.id}`, { parentId: hr.id })).status, 400);
  assert.equal((await admin('PUT', `/api/units/${hr.id}`, { parentId: north.id })).status, 400);
  assert.equal((await admin('PUT', '/api/units/U-NONE', { name: 'x' })).status, 404);
  assert.equal((await (await admin('GET', '/api/units')).json()).length, units.length);
  assert.ok(ops);
});

test('a unit in use cannot be deleted; an empty one can', async () => {
  const units = await (await admin('GET', '/api/units')).json();
  const ops = units.find((unit) => unit.name === 'מבצעים');
  const hr = units.find((unit) => unit.name === 'משאבי אנוש');
  const north = units.find((unit) => unit.name === 'מרחב צפון');

  assert.equal((await admin('DELETE', `/api/units/${hr.id}`)).status, 400, 'has a sub-unit');

  const event = await json(await admin('POST', '/api/events', sampleEvent({ unitId: north.id })), 201);
  assert.equal((await admin('DELETE', `/api/units/${north.id}`)).status, 400, 'has an event');
  await admin('DELETE', `/api/events/${event.id}`);

  await json(await admin('POST', '/api/users', {
    username: 'ops-editor', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id,
  }), 201);
  const refused = await admin('DELETE', `/api/units/${ops.id}`);
  assert.equal(refused.status, 400, 'has a user');
  assert.match((await refused.json()).error, /1 משתמשים/);

  assert.equal((await admin('DELETE', `/api/units/${north.id}`)).status, 204);
  assert.equal((await admin('DELETE', `/api/units/${north.id}`)).status, 404);
});

test('an administrator adds, edits and deletes categories', async () => {
  const created = await json(await admin('POST', '/api/categories', { name: 'ביקור', color: '#8250df' }), 201);
  const updated = await json(await admin('PUT', `/api/categories/${created.id}`, { color: '#0969da' }), 200);
  assert.deepEqual([updated.name, updated.color], ['ביקור', '#0969da']);

  assert.equal((await admin('POST', '/api/categories', { name: 'ביקור', color: '#8250df' })).status, 400);
  assert.equal((await admin('POST', '/api/categories', { name: 'אחר', color: '' })).status, 400);

  const event = await json(await admin('POST', '/api/events', sampleEvent({ categoryId: created.id })), 201);
  const refused = await admin('DELETE', `/api/categories/${created.id}`);
  assert.equal(refused.status, 400);
  assert.match((await refused.json()).error, /1 מופעים/);

  await admin('DELETE', `/api/events/${event.id}`);
  assert.equal((await admin('DELETE', `/api/categories/${created.id}`)).status, 204);
  const names = (await (await admin('GET', '/api/categories')).json()).map((c) => c.name);
  assert.ok(!names.includes('ביקור'));
});

test('settings are readable by everyone and changeable only by an administrator', async () => {
  const guest = ctx.client();
  editor = ctx.client();
  assert.equal((await editor.login('ops-editor')).status, 200);

  for (const [client, status] of [[guest, 401], [editor, 403]]) {
    assert.equal((await client('GET', '/api/units')).status, 200);
    assert.equal((await client('GET', '/api/categories')).status, 200);
    assert.equal((await client('POST', '/api/units', { name: 'x', color: '#112233' })).status, status);
    assert.equal((await client('PUT', '/api/units/U-ROOT', { name: 'x' })).status, status);
    assert.equal((await client('DELETE', '/api/units/U-ROOT')).status, status);
    assert.equal((await client('POST', '/api/categories', { name: 'x', color: '#112233' })).status, status);
    assert.equal((await client('PUT', '/api/categories/C-EVENT', { name: 'x' })).status, status);
    assert.equal((await client('DELETE', '/api/categories/C-EVENT')).status, status);
  }
});
