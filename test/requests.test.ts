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
        await assert.rejects(editor('POST', '/api/requests', { targetId: free.id, action: 'עדכון', changes: { title: 'x' } }), refused(400));
        await assert.rejects(editor('POST', '/api/requests', { targetId: event.id, action: 'עדכון', changes: { title: 'כנס' } }), refused(400));
        // Not something the editor could not do either.
        await assert.rejects(editor('POST', '/api/requests', { targetId: event.id, action: 'עדכון', changes: { unitId: 'U-ROOT' } }), refused(403));

        const request = await editor('POST', '/api/requests', {
          targetId: event.id, action: 'עדכון', changes: { ...event, startDate: '2026-11-05', endDate: '2026-11-05' }, note: 'נדחה ביומיים',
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
        // The server writes "admin (אישור בקשה של ops)"; the SharePoint version keeps who asked apart.
        const [approval] = await admin('GET', '/api/changes');
        if (name === 'server') {
          assert.match(approval.user, /^admin \(אישור בקשה של ops\)$/);
        } else {
          assert.equal(approval.user, 'admin');
          assert.equal(approval.approvedFor, 'ops');
        }
      } finally {
        await site.close();
      }
    });

    test('rejecting keeps the event as it was; asking again replaces a pending request; deleting can be asked too', async () => {
      const { site, admin, editor, unitId } = await prepare(open);
      try {
        const event = await admin('POST', '/api/events', { ...day, title: 'כנס', unitId, locked: true });
        await editor('POST', '/api/requests', { targetId: event.id, action: 'עדכון', changes: { title: 'ראשון' } });
        const second = await editor('POST', '/api/requests', { targetId: event.id, action: 'עדכון', changes: { title: 'שני' } });
        const pending = (await admin('GET', '/api/requests')).filter((request: any) => request.status === 'ממתינה');
        assert.deepEqual(pending.map((request: any) => request.changes.title), ['שני']);

        const rejected = await admin('POST', `/api/requests/${second.id}/reject`, { reason: 'לא מתאים' });
        assert.deepEqual([rejected.status, rejected.reason], ['נדחתה', 'לא מתאים']);
        assert.equal((await admin('GET', `/api/events/${event.id}`)).title, 'כנס');

        const removal = await editor('POST', '/api/requests', { targetId: event.id, action: 'מחיקה', note: 'בוטל' });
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
        await editor('POST', '/api/requests', { targetId: a.id, action: 'עדכון', changes: { title: 'א מעודכן' } });
        await second('POST', '/api/requests', { targetId: a.id, action: 'עדכון', changes: { location: 'אולם' } });
        await editor('POST', '/api/requests', { targetId: b.id, action: 'עדכון', changes: { title: 'ב מעודכן' } });
        await second('POST', '/api/requests', { targetId: b.id, action: 'עדכון', changes: { title: 'ב אחר' } });
        // The event changed after the request: left with a warning.
        await editor('POST', '/api/requests', { targetId: c.id, action: 'עדכון', changes: { title: 'ג מעודכן' } });
        await admin('PUT', `/api/events/${c.id}`, { ...c, description: 'שינוי של המנהל' });
        const warned = (await admin('GET', '/api/requests')).find((request: any) => request.targetId === c.id);
        assert.equal(warned.warning, 'המופע השתנה מאז הבקשה');

        assert.deepEqual(await admin('POST', '/api/requests/approve-all'), { approved: 3, left: 2 });
        const now = async (id: string) => admin('GET', `/api/events/${id}`);
        assert.deepEqual([(await now(a.id)).title, (await now(a.id)).location], ['א מעודכן', 'אולם']);
        assert.equal((await now(b.id)).title, 'ב מעודכן');
        assert.equal((await now(c.id)).title, 'ג');
        const left = (await admin('GET', '/api/requests')).filter((request: any) => request.status === 'ממתינה');
        assert.equal(left.length, 2);
        assert.ok(left.every((request: any) => request.warning));

        // There is no "handled": a request is approved or rejected.
        await assert.rejects(admin('POST', `/api/requests/${warned.id}/handled`), refused(404));
      } finally {
        await site.close();
      }
    });

    test("an editor's changes to the units beneath them wait for an administrator", async () => {
      const { site, admin, editor, unitId } = await prepare(open);
      try {
        const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
        // Directly: refused, for every kind of change.
        await assert.rejects(editor('POST', '/api/units', { name: 'צוות', parentId: unitId, color: '#334455' }), refused(403));
        await assert.rejects(editor('PUT', `/api/units/${unitId}`, { name: 'x' }), refused(403));

        // Asked: checked as the change itself would be - only beneath their own unit.
        const ask = (body: object) => editor('POST', '/api/requests', { subject: 'מסגרת', note: '', ...body });
        await assert.rejects(ask({ action: 'הוספה', changes: { name: 'x', parentId: hr.id, color: '#334455' } }), refused(403));
        await assert.rejects(ask({ action: 'הוספה', changes: { name: 'x', parentId: '', color: '#334455' } }), refused(403));
        await assert.rejects(ask({ action: 'עדכון', targetId: unitId, changes: { name: 'x' } }), refused(403));
        await assert.rejects(ask({ action: 'מחיקה', targetId: hr.id }), refused(403));
        await assert.rejects(ask({ action: 'הוספה', changes: { name: '', parentId: unitId, color: '#334455' } }), refused(400));

        const adding = await ask({ action: 'הוספה', changes: { name: 'צוות תכנון', parentId: unitId, color: '#334455' } });
        assert.equal(adding.title, 'צוות תכנון');
        // Not there until approved.
        assert.ok(!(await admin('GET', '/api/units')).some((unit: any) => unit.name === 'צוות תכנון'));
        await admin('POST', `/api/requests/${adding.id}/approve`);
        const team = (await admin('GET', '/api/units')).find((unit: any) => unit.name === 'צוות תכנון');
        assert.equal(team.parentId, unitId);
        assert.equal(team.id, adding.targetId);

        // A change, and a warning when the unit changed meanwhile.
        const renaming = await ask({ action: 'עדכון', targetId: team.id, changes: { name: 'צוות תכנון ובקרה' } });
        assert.deepEqual([renaming.before.name, renaming.changes.name], ['צוות תכנון', 'צוות תכנון ובקרה']);
        await admin('PUT', `/api/units/${team.id}`, { name: 'שם של המנהל' });
        assert.equal((await admin('GET', '/api/requests')).find((request: any) => request.id === renaming.id).warning, 'המסגרת השתנתה מאז הבקשה');
        assert.deepEqual(await admin('POST', '/api/requests/approve-all'), { approved: 0, left: 1 });
        await admin('POST', `/api/requests/${renaming.id}/reject`, { reason: 'כבר שונה' });

        const removing = await ask({ action: 'מחיקה', targetId: team.id });
        assert.deepEqual(await admin('POST', '/api/requests/approve-all'), { approved: 1, left: 0 });
        assert.ok(!(await admin('GET', '/api/units')).some((unit: any) => unit.id === team.id));
        assert.equal((await editor('GET', '/api/requests')).find((request: any) => request.id === removing.id).status, 'אושרה');
      } finally {
        await site.close();
      }
    });

    test('an event in blocked dates is asked of the editors of the unit that blocks', async () => {
      const site = await open();
      const { admin } = site;
      try {
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const north = await admin('POST', '/api/units', { name: 'צפון', parentId: ops.id, color: '#e16f24' });
        const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
        const as = async (username: string, unitId: string) => {
          await admin('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId });
          const client = site.visitor();
          await client.login(username);
          return client;
        };
        const opsEditor = await as('ops-ed', ops.id);
        const northEditor = await as('north-ed', north.id);
        const hrEditor = await as('hr-ed', hr.id);

        // Operations blocks the north for three days.
        await opsEditor('POST', '/api/events', { title: 'תרגיל', startDate: '2026-11-10', endDate: '2026-11-12', unitId: ops.id, categoryId: 'C-EVENT', blockedUnits: [north.id] });
        const wanted = { title: 'ביקור', startDate: '2026-11-11', endDate: '2026-11-11', unitId: north.id, categoryId: 'C-EVENT' };
        await assert.rejects(northEditor('POST', '/api/events', wanted), refused(403));
        // Asking for dates that are not blocked is refused: those are saved directly.
        await assert.rejects(northEditor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...wanted, startDate: '2026-11-20', endDate: '2026-11-20' }, note: '' }), refused(400));

        const asked = await northEditor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: wanted, note: 'דחוף' });
        assert.equal(asked.toUnit, ops.id);
        assert.match(asked.blockedBy, /תרגיל \(מבצעים\)/);

        // The editors of the blocking unit see it and decide; others do not.
        const forOps = (await opsEditor('GET', '/api/requests')).find((request: any) => request.id === asked.id);
        assert.equal(forOps.canDecide, true);
        assert.equal((await northEditor('GET', '/api/requests')).find((request: any) => request.id === asked.id).canDecide, false);
        assert.ok(!(await hrEditor('GET', '/api/requests')).some((request: any) => request.id === asked.id));
        await assert.rejects(northEditor('POST', `/api/requests/${asked.id}/approve`), refused(403));
        await assert.rejects(hrEditor('POST', `/api/requests/${asked.id}/approve`), refused(403));

        await opsEditor('POST', `/api/requests/${asked.id}/approve`);
        const added = await admin('GET', `/api/events/${asked.targetId}`);
        assert.deepEqual([added.title, added.startDate, added.createdBy], ['ביקור', '2026-11-11', 'north-ed']);

        // Moving an event into the blocked dates is asked too; rejected, it stays where it was.
        const own = await northEditor('POST', '/api/events', { ...wanted, title: 'שלי', startDate: '2026-11-20', endDate: '2026-11-20' });
        const move = await northEditor('POST', '/api/requests', {
          subject: 'חסימה', action: 'עדכון', targetId: own.id, changes: { startDate: '2026-11-12', endDate: '2026-11-12' }, note: '',
        });
        assert.deepEqual(move.changes, { startDate: '2026-11-12', endDate: '2026-11-12' });
        await opsEditor('POST', `/api/requests/${move.id}/reject`, { reason: 'לא בתרגיל' });
        assert.equal((await admin('GET', `/api/events/${own.id}`)).startDate, '2026-11-20');

        // Blocks from two units: only an administrator decides.
        await admin('POST', '/api/events', { title: 'חסימה כללית', startDate: '2026-11-25', endDate: '2026-11-25', unitId: hr.id, categoryId: 'C-EVENT', blockedUnits: [north.id] });
        await opsEditor('POST', '/api/events', { title: 'עוד חסימה', startDate: '2026-11-25', endDate: '2026-11-25', unitId: ops.id, categoryId: 'C-EVENT', blockedUnits: [north.id] });
        const twice = await northEditor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...wanted, startDate: '2026-11-25', endDate: '2026-11-25' }, note: '' });
        assert.equal(twice.toUnit, '');
        await assert.rejects(opsEditor('POST', `/api/requests/${twice.id}/approve`), refused(403));
        // "Approve all" approves only what the one pressing it may decide.
        assert.deepEqual(await opsEditor('POST', '/api/requests/approve-all', { ids: [twice.id] }), { approved: 0, left: 0 });
        assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [twice.id] }), { approved: 1, left: 0 });

        // A block of a unit nobody edits (here, the administrator's on the whole organisation): to an administrator.
        await admin('POST', '/api/events', { title: 'יום ארגוני', startDate: '2026-12-01', endDate: '2026-12-01', unitId: 'U-ROOT', categoryId: 'C-EVENT', blockedUnits: ['U-ROOT'] });
        const toAdmin = await northEditor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...wanted, startDate: '2026-12-01', endDate: '2026-12-01' }, note: '' });
        assert.equal(toAdmin.toUnit, '');
      } finally {
        await site.close();
      }
    });
  });
}
