// Locked events and requests to change them, in both versions of the site (the same scenario runs
// against the server and against the version without a server).
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { EDITOR, PASSWORD, refused, SITES, type Site } from './sites.ts';

const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };

/** A site with a unit, an editor of it ("ops") and a second editor ("ops2") of the same unit. */
async function prepare(open: () => Promise<Site>) {
  const site = await open();
  const ops = await site.admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
  for (const username of ['ops', 'ops2']) {
    await site.admin('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId: ops.id });
  }
  const editor = site.visitor();
  await editor.login('ops');
  const second = site.visitor();
  await second.login('ops2');
  return { site, admin: site.admin, editor, second, unitId: ops.id };
}

for (const [name, open] of SITES) {
  describe(`locked events and requests (${name})`, () => {
    test('only an administrator locks; a locked event is changed only by an administrator', async () => {
      const { site, admin, editor, unitId } = await prepare(open);
      try {
        // An editor cannot lock.
        const own = await editor('POST', '/api/events', { ...day, title: 'של העורך', unitId, locked: true });
        assert.equal(own.locked, false);

        const locked = await admin('PUT', `/api/events/${own.id}`, { ...own, locked: true });
        assert.equal(locked.locked, true);
        await assert.rejects(editor('PUT', `/api/events/${own.id}`, { ...locked, title: 'שינוי' }), refused(403));
        await assert.rejects(editor('DELETE', `/api/events/${own.id}`), refused(403));
        // Nor can an editor unlock it.
        await assert.rejects(editor('PUT', `/api/events/${own.id}`, { ...locked, locked: false }), refused(403));

        const changed = await admin('PUT', `/api/events/${own.id}`, { ...locked, title: 'שינה המנהל' });
        assert.equal(changed.title, 'שינה המנהל');
        assert.equal(changed.locked, true, 'still locked after an administrator edits it');
      } finally {
        await site.close();
      }
    });

    test('an editor asks; the administrator approves, and the change is made with the event still locked', async () => {
      const { site, admin, editor, unitId } = await prepare(open);
      try {
        const event = await admin('POST', '/api/events', { ...day, title: 'כנס', unitId, locked: true });
        // Only for a locked event, and only what changes.
        const free = await admin('POST', '/api/events', { ...day, title: 'פתוח', unitId });
        await assert.rejects(editor('POST', '/api/requests', { eventId: free.id, action: 'עדכון', changes: { title: 'x' } }), refused(400));
        await assert.rejects(editor('POST', '/api/requests', { eventId: event.id, action: 'עדכון', changes: { title: 'כנס' } }), refused(400));
        // Not something the editor could not do either.
        await assert.rejects(editor('POST', '/api/requests', { eventId: event.id, action: 'עדכון', changes: { unitId: 'U-ROOT' } }), refused(403));

        const request = await editor('POST', '/api/requests', {
          eventId: event.id, action: 'עדכון', changes: { ...event, startDate: '2026-11-05', endDate: '2026-11-05' }, note: 'נדחה ביומיים',
        });
        assert.deepEqual(request.changes, { startDate: '2026-11-05', endDate: '2026-11-05' });
        assert.deepEqual(request.before, { startDate: '2026-11-03', endDate: '2026-11-03' });
        assert.equal(request.status, 'ממתינה');
        // Nothing changes until it is approved.
        assert.equal((await admin('GET', `/api/events/${event.id}`)).startDate, '2026-11-03');

        // The editor sees their own requests; the administrator sees all, with no warning here.
        assert.equal((await editor('GET', '/api/requests')).length, 1);
        assert.equal((await admin('GET', '/api/requests'))[0].warning, '');
        await assert.rejects(editor('POST', `/api/requests/${request.id}/approve`), refused(403));

        const approved = await admin('POST', `/api/requests/${request.id}/approve`);
        assert.equal(approved.status, 'אושרה');
        const after = await admin('GET', `/api/events/${event.id}`);
        assert.equal(after.startDate, '2026-11-05');
        assert.equal(after.locked, true);
        await assert.rejects(admin('POST', `/api/requests/${request.id}/approve`), refused(409));
        assert.equal((await editor('GET', '/api/requests'))[0].status, 'אושרה');
        // The change log says who asked.
        assert.match((await admin('GET', '/api/changes'))[0].user, /אישור בקשה של ops/);
      } finally {
        await site.close();
      }
    });

    test('rejecting keeps the event as it was; asking again replaces a pending request; deleting can be asked too', async () => {
      const { site, admin, editor, unitId } = await prepare(open);
      try {
        const event = await admin('POST', '/api/events', { ...day, title: 'כנס', unitId, locked: true });
        await editor('POST', '/api/requests', { eventId: event.id, action: 'עדכון', changes: { title: 'ראשון' } });
        const second = await editor('POST', '/api/requests', { eventId: event.id, action: 'עדכון', changes: { title: 'שני' } });
        const pending = (await admin('GET', '/api/requests')).filter((request: any) => request.status === 'ממתינה');
        assert.deepEqual(pending.map((request: any) => request.changes.title), ['שני']);

        const rejected = await admin('POST', `/api/requests/${second.id}/reject`, { reason: 'לא מתאים' });
        assert.deepEqual([rejected.status, rejected.reason], ['נדחתה', 'לא מתאים']);
        assert.equal((await admin('GET', `/api/events/${event.id}`)).title, 'כנס');

        const removal = await editor('POST', '/api/requests', { eventId: event.id, action: 'מחיקה', note: 'בוטל' });
        await admin('POST', `/api/requests/${removal.id}/approve`);
        await assert.rejects(admin('GET', `/api/events/${event.id}`), refused(404));
      } finally {
        await site.close();
      }
    });

    test('approve all: what needs a closer look is left, and requests on one event are taken in turn', async () => {
      const { site, admin, editor, second, unitId } = await prepare(open);
      try {
        const a = await admin('POST', '/api/events', { ...day, title: 'א', unitId, locked: true });
        const b = await admin('POST', '/api/events', { ...day, title: 'ב', unitId, locked: true });
        const c = await admin('POST', '/api/events', { ...day, title: 'ג', unitId, locked: true });
        // Two editors on the same event: different fields (both go), then the same field (left).
        await editor('POST', '/api/requests', { eventId: a.id, action: 'עדכון', changes: { title: 'א מעודכן' } });
        await second('POST', '/api/requests', { eventId: a.id, action: 'עדכון', changes: { location: 'אולם' } });
        await editor('POST', '/api/requests', { eventId: b.id, action: 'עדכון', changes: { title: 'ב מעודכן' } });
        await second('POST', '/api/requests', { eventId: b.id, action: 'עדכון', changes: { title: 'ב אחר' } });
        // The event changed after the request: left with a warning.
        await editor('POST', '/api/requests', { eventId: c.id, action: 'עדכון', changes: { title: 'ג מעודכן' } });
        await admin('PUT', `/api/events/${c.id}`, { ...c, description: 'שינוי של המנהל' });
        const warned = (await admin('GET', '/api/requests')).find((request: any) => request.eventId === c.id);
        assert.equal(warned.warning, 'המופע השתנה מאז הבקשה');

        assert.deepEqual(await admin('POST', '/api/requests/approve-all'), { approved: 3, left: 2 });
        const now = async (id: string) => admin('GET', `/api/events/${id}`);
        assert.deepEqual([(await now(a.id)).title, (await now(a.id)).location], ['א מעודכן', 'אולם']);
        assert.equal((await now(b.id)).title, 'ב מעודכן');
        assert.equal((await now(c.id)).title, 'ג');
        const left = (await admin('GET', '/api/requests')).filter((request: any) => request.status === 'ממתינה');
        assert.equal(left.length, 2);
        assert.ok(left.every((request: any) => request.warning));

        // Marked handled after the administrator changed it by hand.
        const handled = await admin('POST', `/api/requests/${warned.id}/handled`);
        assert.equal(handled.status, 'טופלה');
      } finally {
        await site.close();
      }
    });
  });
}
