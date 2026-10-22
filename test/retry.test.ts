// A save that worked, but whose read-back check missed it, is made again by Database.save - and
// the change function then runs on data that already holds the change. Creating and deleting
// categories, layers, users and statuses, and setting up the site, must still come out once,
// with no false error (SharePoint version only).
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { EDITOR } from '../client/src/files/rules.ts';
import { HOLIDAYS } from '../client/src/types.ts';
import { type Browser, library, PASSWORD, refused, withMissedCheck } from './retry-helpers.ts';

describe('a save made again after its read-back check missed it (SharePoint version)', () => {
  test('setting up an empty folder: done once, the administrator is logged in and can log in again', async () => {
    const lib = await library();
    try {
      const first = lib.browser();
      const result = await withMissedCheck(first, () =>
        first('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD }));
      assert.equal(result.user.username, 'admin');
      assert.equal((await first('GET', '/api/auth/me')).user?.username, 'admin');
      const other = lib.browser();
      await other.login('admin');
      assert.equal((await other('GET', '/api/users')).length, 1);
    } finally {
      await lib.close();
    }
  });

  describe('administrator changes', () => {
    let lib: Awaited<ReturnType<typeof library>>;
    let admin: Browser;

    before(async () => {
      lib = await library();
      admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
    });
    after(() => lib.close());

    test('creating a category leaves exactly one', async () => {
      const created = await withMissedCheck(admin, () => admin('POST', '/api/categories', { name: 'קטגוריה בניסיון חוזר', color: '#123456' }));
      const all = await lib.browser()('GET', '/api/categories');
      assert.equal(all.filter((category: any) => category.name === 'קטגוריה בניסיון חוזר').length, 1);
      assert.equal(all.find((category: any) => category.name === 'קטגוריה בניסיון חוזר').id, created.id);
    });

    test('deleting a category removes it with no false 404', async () => {
      const created = await admin('POST', '/api/categories', { name: 'קטגוריה למחיקה', color: '#654321' });
      await withMissedCheck(admin, () => admin('DELETE', `/api/categories/${created.id}`));
      const all = await lib.browser()('GET', '/api/categories');
      assert.ok(!all.some((category: any) => category.id === created.id));
    });

    test('creating a layer leaves exactly one', async () => {
      const created = await withMissedCheck(admin, () => admin('POST', '/api/layers', { name: 'שכבה בניסיון חוזר', color: '#00aa00', kind: HOLIDAYS }));
      const viewer = lib.browser();
      await viewer.login('admin');
      const all = await viewer('GET', '/api/layers');
      assert.equal(all.filter((layer: any) => layer.name === 'שכבה בניסיון חוזר').length, 1);
      assert.equal(all.find((layer: any) => layer.name === 'שכבה בניסיון חוזר').id, created.id);
    });

    test('deleting a layer removes it with no false 404', async () => {
      const created = await admin('POST', '/api/layers', { name: 'שכבה למחיקה', color: '#00bb00', kind: HOLIDAYS });
      await withMissedCheck(admin, () => admin('DELETE', `/api/layers/${created.id}`));
      const viewer = lib.browser();
      await viewer.login('admin');
      assert.ok(!(await viewer('GET', '/api/layers')).some((layer: any) => layer.id === created.id));
    });

    test('creating a user leaves exactly one, who can log in', async () => {
      const units = await admin('GET', '/api/units');
      const created = await withMissedCheck(admin, () =>
        admin('POST', '/api/users', { username: 'retry.user', fullName: 'משתמש חוזר', password: PASSWORD, role: EDITOR, unitId: units[0].id }));
      const users = await admin('GET', '/api/users');
      assert.equal(users.filter((user: any) => user.username === 'retry.user').length, 1);
      assert.equal(users.find((user: any) => user.username === 'retry.user').id, created.id);
      const other = lib.browser();
      assert.equal((await other.login('retry.user')).user.username, 'retry.user');
    });

    test('creating a status leaves exactly one', async () => {
      const created = await withMissedCheck(admin, () => admin('POST', '/api/statuses', { name: 'סטטוס בניסיון חוזר', strike: false }));
      const all = await lib.browser()('GET', '/api/statuses');
      assert.equal(all.filter((status: any) => status.id === created.id).length, 1);
      assert.equal(all.filter((status: any) => status.name === 'סטטוס בניסיון חוזר').length, 1);
    });

    test('deleting a status removes it with no false 404', async () => {
      const created = await admin('POST', '/api/statuses', { name: 'סטטוס למחיקה', strike: false });
      await withMissedCheck(admin, () => admin('DELETE', `/api/statuses/${created.id}`));
      const all = await lib.browser()('GET', '/api/statuses');
      assert.ok(!all.some((status: any) => status.id === created.id));
    });

    test('without a retry, a real duplicate category name or username is still refused', async () => {
      await admin('POST', '/api/categories', { name: 'כפולה', color: '#111111' });
      await assert.rejects(admin('POST', '/api/categories', { name: 'כפולה', color: '#222222' }), refused(400));
      const units = await admin('GET', '/api/units');
      await admin('POST', '/api/users', { username: 'twin', fullName: 'תאום', password: PASSWORD, role: EDITOR, unitId: units[0].id });
      await assert.rejects(
        admin('POST', '/api/users', { username: 'twin', fullName: 'תאום שני', password: PASSWORD, role: EDITOR, unitId: units[0].id }),
        refused(400),
      );
      const users = await admin('GET', '/api/users');
      assert.equal(users.filter((user: any) => user.username === 'twin').length, 1);
    });

    test('deleting a category, layer or status that is not there is still a 404', async () => {
      await assert.rejects(admin('DELETE', '/api/categories/C-missing'), refused(404));
      await assert.rejects(admin('DELETE', '/api/layers/L-missing'), refused(404));
      await assert.rejects(admin('DELETE', '/api/statuses/S-missing'), refused(404));
    });
  });
});
