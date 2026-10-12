import assert from 'node:assert/strict';
import { after, before, test } from 'node:test';
import { SHEETS } from '../server/store/schema.js';
import { EDITOR } from '../server/users.js';
import { createTestServer, PASSWORD, sampleEvent } from './helpers.js';

let ctx;
let admin;
let opsEditor;
let hrEvent;

const create = async (api, overrides) => api('POST', '/api/events', sampleEvent(overrides));

before(async () => {
  ctx = await createTestServer();
  await ctx.store.mutate((tables) => {
    tables.units.push(
      { id: 'U-OPS', name: 'מבצעים', parentId: 'U-ROOT', color: '', order: 1 },
      { id: 'U-OPS-N', name: 'צפון', parentId: 'U-OPS', color: '', order: 1 },
      { id: 'U-HR', name: 'משאבי אנוש', parentId: 'U-ROOT', color: '', order: 2 },
    );
  });

  admin = ctx.client();
  await admin.login('admin');
  const added = await admin('POST', '/api/users', {
    username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: 'U-OPS',
  });
  assert.equal(added.status, 201);

  opsEditor = ctx.client();
  assert.equal((await opsEditor.login('ops')).status, 200);
  hrEvent = await (await create(admin, { unitId: 'U-HR', title: 'מופע של משאבי אנוש' })).json();
});

after(() => ctx.cleanup());

test('viewing is open, editing requires a login', async () => {
  const guest = ctx.client();
  assert.equal((await guest('GET', '/api/events')).status, 200);
  assert.deepEqual(await (await guest('GET', '/api/auth/me')).json(), { user: null });
  assert.equal((await create(guest)).status, 401);
  assert.equal((await guest('PUT', `/api/events/${hrEvent.id}`, { title: 'x', version: 1 })).status, 401);
  assert.equal((await guest('DELETE', `/api/events/${hrEvent.id}`)).status, 401);
  assert.equal((await guest('GET', '/api/users')).status, 401);
});

test('a unit editor can edit their own unit and the units beneath it', async () => {
  for (const unitId of ['U-OPS', 'U-OPS-N']) {
    const response = await create(opsEditor, { unitId });
    assert.equal(response.status, 201, unitId);
    const event = await response.json();
    assert.equal(event.createdBy, 'ops');
    const updated = await opsEditor('PUT', `/api/events/${event.id}`, { title: 'עודכן', version: 1 });
    assert.equal(updated.status, 200);
    assert.equal((await opsEditor('DELETE', `/api/events/${event.id}`)).status, 204);
  }
});

test("a unit editor cannot change another unit's events", async () => {
  // Not a sibling unit, not the parent unit.
  assert.equal((await create(opsEditor, { unitId: 'U-HR' })).status, 403);
  assert.equal((await create(opsEditor, { unitId: 'U-ROOT' })).status, 403);

  const edit = await opsEditor('PUT', `/api/events/${hrEvent.id}`, { title: 'נחטף', version: 1 });
  assert.equal(edit.status, 403);
  assert.equal((await opsEditor('DELETE', `/api/events/${hrEvent.id}`)).status, 403);

  // Nor move one of their own events out of their scope.
  const own = await (await create(opsEditor, { unitId: 'U-OPS' })).json();
  const move = await opsEditor('PUT', `/api/events/${own.id}`, { unitId: 'U-HR', version: 1 });
  assert.equal(move.status, 403);

  const events = await (await admin('GET', '/api/events')).json();
  assert.equal(events.find((e) => e.id === hrEvent.id).title, 'מופע של משאבי אנוש');
  assert.equal(events.find((e) => e.id === own.id).unitId, 'U-OPS');
});

test('user management is for administrators only and never exposes password hashes', async () => {
  assert.equal((await opsEditor('GET', '/api/users')).status, 403);
  assert.equal((await opsEditor('POST', '/api/users', {})).status, 403);

  const users = await (await admin('GET', '/api/users')).json();
  assert.deepEqual(users.map((u) => u.username).sort(), ['admin', 'ops']);
  assert.ok(users.every((u) => !('passwordHash' in u)));
  const me = await (await opsEditor('GET', '/api/auth/me')).json();
  assert.ok(!('passwordHash' in me.user));

  const rows = await ctx.sheetRows(SHEETS.users.name);
  const hashes = rows.slice(1).map((row) => row[3]);
  assert.ok(hashes.every((hash) => hash.startsWith('$2') && !hash.includes(PASSWORD)));
});

test('invalid users are rejected', async () => {
  const base = { username: 'new.user', fullName: 'חדש', password: PASSWORD, role: EDITOR, unitId: 'U-HR' };
  const bad = [
    { ...base, username: 'ab' },
    { ...base, username: 'OPS' },
    { ...base, fullName: '' },
    { ...base, password: 'short' },
    { ...base, role: 'אחר' },
    { ...base, unitId: '' },
    { ...base, unitId: 'U-NONE' },
  ];
  for (const body of bad) {
    assert.equal((await admin('POST', '/api/users', body)).status, 400, JSON.stringify(body));
  }
});

test('the last active administrator cannot be disabled or demoted', async () => {
  const { user } = await (await admin('GET', '/api/auth/me')).json();
  assert.equal((await admin('PUT', `/api/users/${user.id}`, { active: false })).status, 400);
  const demote = await admin('PUT', `/api/users/${user.id}`, { role: EDITOR, unitId: 'U-HR' });
  assert.equal(demote.status, 400);
});

test('the session cookie is HttpOnly and logout ends the session', async () => {
  const client = ctx.client();
  const response = await client.login('ops');
  const cookie = response.headers.get('set-cookie');
  assert.match(cookie, /HttpOnly/);
  assert.match(cookie, /SameSite=Strict/);
  assert.equal((await (await client('GET', '/api/auth/me')).json()).user.username, 'ops');

  await client('POST', '/api/auth/logout');
  assert.equal((await (await client('GET', '/api/auth/me')).json()).user, null);
});

test('a tampered cookie is not a session', async () => {
  const client = ctx.client();
  const cookie = (await client.login('ops')).headers.get('set-cookie').split(';')[0];
  const { user } = await (await admin('GET', '/api/auth/me')).json();
  const forged = cookie.replace(/=[^.]+\./, `=${user.id}.`);
  const response = await fetch(`${ctx.base}/api/users`, { headers: { cookie: forged } });
  assert.equal(response.status, 401);
});

test('changing and resetting a password ends the old sessions', async () => {
  await admin('POST', '/api/users', {
    username: 'hr-editor', fullName: 'עורכת משאבי אנוש', password: PASSWORD, role: EDITOR, unitId: 'U-HR',
  });
  const first = ctx.client();
  const second = ctx.client();
  await first.login('hr-editor');
  await second.login('hr-editor');

  const wrong = await first('POST', '/api/auth/password', { currentPassword: 'nope', newPassword: 'new-password-2' });
  assert.equal(wrong.status, 400);
  const short = await first('POST', '/api/auth/password', { currentPassword: PASSWORD, newPassword: '' });
  assert.equal(short.status, 400);
  const changed = await first('POST', '/api/auth/password', { currentPassword: PASSWORD, newPassword: 'new-password-2' });
  assert.equal(changed.status, 204);

  assert.ok((await (await first('GET', '/api/auth/me')).json()).user, 'the changing session continues');
  assert.equal((await (await second('GET', '/api/auth/me')).json()).user, null);
  assert.equal((await ctx.client().login('hr-editor', PASSWORD)).status, 401);
  assert.equal((await ctx.client().login('hr-editor', 'new-password-2')).status, 200);

  const hr = (await (await admin('GET', '/api/users')).json()).find((u) => u.username === 'hr-editor');
  await admin('PUT', `/api/users/${hr.id}`, { password: 'reset-password-3' });
  assert.equal((await (await first('GET', '/api/auth/me')).json()).user, null);
  assert.equal((await ctx.client().login('hr-editor', 'reset-password-3')).status, 200);
});

test('a disabled user is logged out and cannot log in', async () => {
  const hr = (await (await admin('GET', '/api/users')).json()).find((u) => u.username === 'hr-editor');
  const client = ctx.client();
  await client.login('hr-editor', 'reset-password-3');

  assert.equal((await admin('PUT', `/api/users/${hr.id}`, { active: false })).status, 200);
  assert.equal((await create(client, { unitId: 'U-HR' })).status, 401);
  assert.equal((await ctx.client().login('hr-editor', 'reset-password-3')).status, 401);
});

test('five failed logins lock the username temporarily', async () => {
  await admin('POST', '/api/users', {
    username: 'locked', fullName: 'ננעל', password: PASSWORD, role: EDITOR, unitId: 'U-HR',
  });
  const client = ctx.client();
  for (let i = 0; i < 5; i++) {
    assert.equal((await client.login('locked', 'wrong-password')).status, 401);
  }
  // Even the right password is refused while locked.
  assert.equal((await client.login('locked')).status, 429);
  // Other users are unaffected.
  assert.equal((await ctx.client().login('ops')).status, 200);
});

test('recent changes list what happened to events, newest first', async () => {
  const created = await (await create(admin, { title: 'מופע לשינויים', unitId: 'U-OPS' })).json();
  await admin('PUT', `/api/events/${created.id}`, { location: 'אולם', startDate: '2026-11-04', version: 1 });
  const other = await (await create(admin, { title: 'יימחק', unitId: 'U-OPS' })).json();
  await admin('DELETE', `/api/events/${other.id}`);

  // Open to viewers, like the calendar itself.
  const changes = await (await ctx.client()('GET', '/api/changes')).json();
  assert.deepEqual(
    changes.slice(0, 4).map((c) => [c.action, c.title, c.exists]),
    [['מחיקה', 'יימחק', false], ['יצירה', 'יימחק', false], ['עדכון', 'מופע לשינויים', true], ['יצירה', 'מופע לשינויים', true]],
  );
  assert.deepEqual(changes[2].changed, ['תאריך התחלה', 'מיקום']);
  assert.equal(changes[2].user, 'admin');
  // An update that moved the event says when it used to be.
  assert.deepEqual(changes[2].previousDates, { startDate: '2026-11-03', endDate: '2026-11-05' });
  assert.equal(changes[2].startDate, '2026-11-04');
  assert.equal(changes[3].previousDates, null);

  // Entries older than a week drop out of the list.
  await ctx.store.mutate((tables) => {
    const old = new Date(Date.now() - 8 * 24 * 60 * 60 * 1000).toISOString();
    tables.audit = tables.audit.map((entry) => (entry.eventId === other.id ? { ...entry, time: old } : entry));
  });
  const later = await (await admin('GET', '/api/changes')).json();
  assert.ok(!later.some((c) => c.eventId === other.id));
  assert.ok(later.some((c) => c.eventId === created.id));
});
