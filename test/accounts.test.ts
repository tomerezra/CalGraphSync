// The SharePoint version keeps when each user last logged in with a password (shown to
// administrators), and a password an administrator sets for someone else must be replaced at that
// user's next login.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { SETTINGS_FILE } from '../client/src/files/database.ts';
import type { FolderStorage } from '../client/src/files/storage.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused } from './sites.ts';

/** The folder storage behind a visitor of the SharePoint version. */
const storageOf = (api: Api): FolderStorage => (api.backend as any).ctx.database.storage;

async function withEditor() {
  const site = await folderSite();
  const { admin } = site;
  const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
  const user = await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
  const lastLogin = async () => (await admin('GET', '/api/users')).find((one: any) => one.id === user.id).lastLoginAt;
  return { site, admin, ops, user, lastLogin };
}

describe('accounts (no server)', () => {
  test('the last login time is kept on a login with a password, and shown to administrators only', async () => {
    const { site, lastLogin } = await withEditor();
    try {
      // Users who never logged in since it was kept (the new one, and users of older files) have none.
      assert.equal(await lastLogin(), undefined);

      const before = new Date().toISOString();
      const editor = site.visitor();
      const answer = await editor.login('ops');
      const first = await lastLogin();
      assert.ok(first && first >= before && first <= new Date().toISOString(), `an ISO time of now: ${first}`);

      // Not sent to the user themselves.
      assert.equal('lastLoginAt' in (answer as any).user, false);
      assert.equal('lastLoginAt' in (await editor('GET', '/api/auth/me')).user, false);
      // Not to an editor asking for the users list either (administrators only).
      await assert.rejects(editor('GET', '/api/users'), refused(403));

      // The page opened again (F5, a login restored from the session) does not count as a login.
      const again = editor.reopen();
      await again('GET', '/api/auth/me');
      await again('GET', '/api/events');
      assert.equal(await lastLogin(), first);

      // A failed login does not count either.
      await assert.rejects(site.visitor()('POST', '/api/auth/login', { username: 'ops', password: 'wrong-password' }), refused(401));
      assert.equal(await lastLogin(), first);

      // A later login moves it on.
      await new Promise((resolve) => setTimeout(resolve, 5));
      await site.visitor().login('ops');
      assert.ok((await lastLogin()) > first);
    } finally {
      await site.close();
    }
  });

  test('the last login time never moves back, and the stored user has it', async () => {
    const { site, admin, user, lastLogin } = await withEditor();
    try {
      await site.visitor().login('ops');
      const kept = await lastLogin();
      // Kept in the settings file, on the user.
      const stored = JSON.parse((await storageOf(admin).read(SETTINGS_FILE))!.text);
      assert.equal(stored.users.find((one: any) => one.id === user.id).lastLoginAt, kept);

      // A file where a later time is already kept (another browser's login saved first) keeps it.
      const later = new Date(Date.now() + 60_000).toISOString();
      stored.users.find((one: any) => one.id === user.id).lastLoginAt = later;
      await storageOf(admin).write(SETTINGS_FILE, JSON.stringify(stored));
      await site.visitor().login('ops');
      assert.equal(await lastLogin(), later);
    } finally {
      await site.close();
    }
  });

  test('a login goes on when its time cannot be saved, and the problem is on the diagnostics screen only', async () => {
    const { site, lastLogin } = await withEditor();
    try {
      const editor = site.visitor();
      const storage = storageOf(editor);
      storage.write = async () => {
        throw new Error('the folder refused the save');
      };
      const answer: any = await editor.login('ops');
      assert.equal(answer.user.username, 'ops');
      assert.equal((await editor('GET', '/api/auth/me')).user.username, 'ops');
      assert.equal(await lastLogin(), undefined);
      assert.ok(storage.log.some((line) => line.includes('last login time not saved') && line.includes('the folder refused the save')));
    } finally {
      await site.close();
    }
  });

  test('a page older than the files (view only) logs in without saving the time', async () => {
    const { site, admin } = await withEditor();
    try {
      const settings = JSON.parse((await storageOf(admin).read(SETTINGS_FILE))!.text);
      await storageOf(admin).write(SETTINGS_FILE, JSON.stringify({ ...settings, siteVersion: '99.0' }));
      const old = site.visitor();
      await old.login('ops');
      assert.equal((await old('GET', '/api/auth/me')).user.username, 'ops');
      assert.ok(storageOf(old).log.some((line) => line.includes('last login time not saved')));
      // Read as a page of the later version would: nothing was written.
      const after = JSON.parse((await storageOf(admin).read(SETTINGS_FILE))!.text);
      assert.equal(after.users.find((one: any) => one.username === 'ops').lastLoginAt, undefined);
    } finally {
      await site.close();
    }
  });

  test('a password an administrator sets for another user must be replaced at their next login', async () => {
    const { site, admin, ops, user } = await withEditor();
    try {
      // Logged in before the reset: that login ends with the new password.
      const before = site.visitor();
      await before.login('ops');

      const reset = await admin('PUT', `/api/users/${user.id}`, { password: 'set-by-admin' });
      assert.equal(reset.mustChangePassword, true);
      assert.equal((await before.reopen()('GET', '/api/auth/me')).user, null);

      // The old password no longer works; the one set does, but only to choose a password.
      await assert.rejects(site.visitor().login('ops'), refused(401));
      const editor = site.visitor();
      await editor('POST', '/api/auth/login', { username: 'ops', password: 'set-by-admin' });
      assert.equal((await editor('GET', '/api/auth/me')).user.mustChangePassword, true);
      const event = { title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', unitId: ops.id, categoryId: 'C-EVENT' };
      await assert.rejects(editor('POST', '/api/events', event), refused(403));

      // The window does not know the password set, and does not ask for it; the same one is refused.
      await assert.rejects(editor('POST', '/api/auth/password', { currentPassword: '12345678', newPassword: 'set-by-admin' }), refused(400));
      await editor('POST', '/api/auth/password', { currentPassword: '12345678', newPassword: 'my-own-pass' });
      const again = editor.reopen();
      assert.equal((await again('GET', '/api/auth/me')).user.mustChangePassword, false);
      await again('POST', '/api/events', event);
      // From now on the current password is asked for again.
      await assert.rejects(again('POST', '/api/auth/password', { currentPassword: 'wrong-password', newPassword: 'another-pass' }), refused(400));
      await again('POST', '/api/auth/password', { currentPassword: 'my-own-pass', newPassword: 'another-pass' });
    } finally {
      await site.close();
    }
  });

  test("an administrator changing their own password, or another user's details only, forces nothing", async () => {
    const { site, admin, user } = await withEditor();
    try {
      const me = (await admin('GET', '/api/auth/me')).user;
      const own = await admin('PUT', `/api/users/${me.id}`, { password: 'admin-new-pass' });
      assert.notEqual(own.mustChangePassword, true);
      const adminAgain = site.visitor();
      await adminAgain('POST', '/api/auth/login', { username: 'admin', password: 'admin-new-pass' });
      assert.notEqual((await adminAgain('GET', '/api/auth/me')).user.mustChangePassword, true);
      await adminAgain('PUT', '/api/settings', { siteName: 'שם' });

      // Editing another user without a password leaves their own password as it is.
      const renamed = await adminAgain('PUT', `/api/users/${user.id}`, { fullName: 'עורך ראשי', password: '' });
      assert.equal(renamed.mustChangePassword, false);
      const editor = site.visitor();
      await editor.login('ops');
      assert.equal((await editor('GET', '/api/auth/me')).user.mustChangePassword, false);
    } finally {
      await site.close();
    }
  });
});
