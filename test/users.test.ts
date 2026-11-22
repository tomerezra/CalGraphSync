// An administrator renames and deletes users, in both versions of the site.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { EDITOR, PASSWORD, refused, SITES } from './sites.ts';

/** A colour of the colour table a top unit can take (see palette.ts). */
const TURQUOISE = '#00ac9f';

for (const [name, open] of SITES) {
  describe(`users (${name})`, () => {
    test('a new username replaces the old one in the history, and the login goes on', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const user = await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const editor = site.visitor();
        await editor.login('ops');
        const event = await editor('POST', '/api/events', {
          title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', unitId: ops.id, categoryId: 'C-EVENT',
        });
        await admin('PUT', `/api/events/${event.id}`, { ...event, locked: true });
        await editor('POST', '/api/requests', { subject: 'מופע', action: 'מחיקה', targetId: event.id, note: '' });

        // The rules for a username hold, and a name taken is refused.
        await assert.rejects(admin('PUT', `/api/users/${user.id}`, { username: 'א' }), refused(400));
        await assert.rejects(admin('PUT', `/api/users/${user.id}`, { username: 'ADMIN' }), refused(400));
        const renamed = await admin('PUT', `/api/users/${user.id}`, { username: 'ops.chief' });
        assert.equal(renamed.username, 'ops.chief');

        // Still logged in, and the history follows the new name.
        const again = editor.reopen();
        assert.equal((await again('GET', '/api/auth/me')).user.username, 'ops.chief');
        const stored = await again('GET', `/api/events/${event.id}`);
        assert.equal(stored.createdBy, 'ops.chief');
        const changes = await again('GET', '/api/changes');
        assert.ok(changes.some((change: any) => change.action === 'יצירה' && change.user === 'ops.chief'));
        assert.ok(!changes.some((change: any) => change.user === 'ops'));
        const [request] = await again('GET', '/api/requests');
        assert.equal(request.user, 'ops.chief');

        // The old name no longer logs in; the new one does, with the same password.
        await assert.rejects(site.visitor().login('ops'), refused(401));
        await site.visitor().login('ops.chief');
      } finally {
        await site.close();
      }
    });

    test('a new user starts on the initial password and must choose one before doing anything', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const created = await admin('POST', '/api/users', { username: 'newbie', fullName: 'חדש', role: EDITOR, unitId: ops.id });
        assert.equal(created.mustChangePassword, true);
        assert.equal(created.passwordHash, undefined);

        const user = site.visitor();
        await user('POST', '/api/auth/login', { username: 'newbie', password: '12345678' });
        assert.equal((await user('GET', '/api/auth/me')).user.mustChangePassword, true);
        // Looking is fine; anything else waits for a password of one's own.
        await user('GET', '/api/events');
        const event = { title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', unitId: ops.id, categoryId: 'C-EVENT' };
        await assert.rejects(user('POST', '/api/events', event), refused(403));
        await assert.rejects(user('POST', '/api/auth/password', { currentPassword: '12345678', newPassword: '12345678' }), refused(400));
        // An administrator's edit does not let the user skip choosing a password.
        await admin('PUT', `/api/users/${created.id}`, { mustChangePassword: false });
        assert.equal((await user.reopen()('GET', '/api/auth/me')).user.mustChangePassword, true);
        await user('POST', '/api/auth/password', { currentPassword: '12345678', newPassword: 'my-own-pass' });
        const again = user.reopen();
        assert.equal((await again('GET', '/api/auth/me')).user.mustChangePassword, false);
        await again('POST', '/api/events', event);
        // The initial password no longer works.
        await assert.rejects(site.visitor()('POST', '/api/auth/login', { username: 'newbie', password: '12345678' }), refused(401));
      } finally {
        await site.close();
      }
    });

    test("an editor asks to change their own unit's icon (and, in the server version, colour) - nothing else of it", async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: '', color: '#cf222e' });
        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const editor = site.visitor();
        await editor.login('ops');
        const ask = (action: string, changes?: object) => editor('POST', '/api/requests', { subject: 'מסגרת', action, targetId: ops.id, changes, note: '' });

        await assert.rejects(ask('עדכון', { name: 'שם אחר' }), refused(403));
        await assert.rejects(ask('עדכון', { color: TURQUOISE, order: 7 }), refused(403));
        await assert.rejects(ask('מחיקה'), refused(403));
        if (name === 'server') {
          const request = await ask('עדכון', { color: TURQUOISE });
          assert.deepEqual(request.changes, { color: TURQUOISE });
          await admin('POST', `/api/requests/${request.id}/approve`, {});
          const unit = (await site.visitor()('GET', '/api/units')).find((candidate: any) => candidate.id === ops.id);
          assert.equal(unit.color, TURQUOISE);
          assert.equal(unit.name, 'מבצעים');
        } else {
          // The SharePoint version: a top unit's colour is the administrator's, never asked for
          // (see test/unit-color-save.test.ts); the colour is left out of the request.
          await assert.rejects(ask('עדכון', { color: TURQUOISE }), refused(400));
          const icon = `data:image/png;base64,${Buffer.from('picture').toString('base64')}`;
          const request = await ask('עדכון', { color: TURQUOISE, icon });
          assert.deepEqual(request.changes, { icon });
          await admin('POST', `/api/requests/${request.id}/approve`, {});
          const unit = (await site.visitor()('GET', '/api/units')).find((candidate: any) => candidate.id === ops.id);
          assert.notEqual(unit.color, TURQUOISE);
          assert.equal(unit.icon, icon);
        }
      } finally {
        await site.close();
      }
    });

    // The server version keeps a free colour for every unit: an editor of a second-level unit may still ask for one.
    if (name === 'server') {
      test("server version: an editor asks for any colour of their own second-level unit", async () => {
        const site = await open();
        try {
          const { admin } = site;
          const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
          await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
          const editor = site.visitor();
          await editor.login('ops');
          const request = await editor('POST', '/api/requests', { subject: 'מסגרת', action: 'עדכון', targetId: ops.id, changes: { color: '#111111' }, note: '' });
          assert.deepEqual(request.changes, { color: '#111111' });
          await admin('POST', `/api/requests/${request.id}/approve`, {});
          assert.equal((await admin('GET', '/api/units')).find((unit: any) => unit.id === ops.id).color, '#111111');
        } finally {
          await site.close();
        }
      });
    }

    test('an administrator deletes a user, but not themselves or the last administrator', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const me = (await admin('GET', '/api/auth/me')).user;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const user = await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים', editors: [user.id] });
        const editor = site.visitor();
        await editor.login('ops');
        const event = await editor('POST', '/api/events', {
          title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', unitId: ops.id, categoryId: 'C-EVENT',
        });

        await assert.rejects(editor('DELETE', `/api/users/${me.id}`), refused(403));
        await assert.rejects(admin('DELETE', `/api/users/${me.id}`), refused(400));
        await admin('DELETE', `/api/users/${user.id}`);
        await assert.rejects(admin('DELETE', `/api/users/${user.id}`), refused(404));

        assert.deepEqual((await admin('GET', '/api/users')).map((u: any) => u.username), [me.username]);
        assert.equal((await admin('GET', '/api/layers')).find((l: any) => l.id === layer.id).editors, '');
        // The name stays in the history, and the deleted user is logged out.
        assert.equal((await site.visitor()('GET', `/api/events/${event.id}`)).createdBy, 'ops');
        assert.equal((await editor.reopen()('GET', '/api/auth/me')).user, null);

        // Another administrator can be deleted (one who deletes is always left, since nobody deletes themselves).
        const second = await admin('POST', '/api/users', { username: 'admin2', fullName: 'מנהל נוסף', password: PASSWORD, role: 'מנהל מערכת', unitId: '' });
        await admin('DELETE', `/api/users/${second.id}`);
        assert.equal((await admin('GET', '/api/users')).length, 1);
      } finally {
        await site.close();
      }
    });
  });
}
