// How many requests to the SharePoint folder a save costs (SharePoint version only): one look when
// the request starts, reused by the rest of the request and by the save's first attempt; the write;
// and the read-back check - with no look before the change, nor after it. And what the reuse must
// not cost: someone else's save made between the look and the write is still refused and made
// again on top of it; a delete of a record that is not there is still refused with 404, before any
// permission check; and a delete made again after a cut-short save does not refuse its own work.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database, type SaveState } from '../client/src/files/database.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { folderSite, EDITOR, PASSWORD, refused } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';

/** A browser of the site of its own making, on `folderUrl`, with `fetch` in between. */
function browser(folderUrl: string, doFetch: typeof fetch, waitForSaves: boolean) {
  const memory = new Map<string, string>();
  const session = {
    getItem: (key: string) => memory.get(key) ?? null,
    setItem: (key: string, value: string) => void memory.set(key, value),
    removeItem: (key: string) => void memory.delete(key),
  };
  const database = new Database(new FolderStorage(folderUrl, doFetch));
  const backend = new Backend(database, session, 4, waitForSaves);
  const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
  return Object.assign(api, { database });
}

/** Counts the requests that go through it. */
function counter() {
  const counted = { requests: 0 };
  const doFetch: typeof fetch = (...args) => {
    counted.requests += 1;
    return fetch(...args);
  };
  return { counted, doFetch };
}

const day = (title: string) => ({ title, startDate: '2027-05-03', endDate: '2027-05-03', unitId: 'U-ROOT', categoryId: 'C-EVENT' });

describe('requests per save (SharePoint version)', () => {
  test('a save costs 4 requests: the look, the write and the read-back - also once the last look is older than 5 seconds', async (t) => {
    const site = await folderSite();
    try {
      const { counted, doFetch } = counter();
      const waited = browser(site.folderUrl!, doFetch, true);
      const background = browser(site.folderUrl!, doFetch, false);
      await waited('POST', '/api/auth/login', { username: 'admin', password: PASSWORD });
      await background('POST', '/api/auth/login', { username: 'admin', password: PASSWORD });
      // Once per browser and day: finding out whether SharePoint refuses stale saves, and the day's backup.
      await waited('POST', '/api/events', day('חימום'));
      await background('POST', '/api/events', day('חימום ברקע'));
      await background.database.settled();

      const cost = async (action: () => Promise<unknown>) => {
        counted.requests = 0;
        await action();
        return counted.requests;
      };
      assert.equal(await cost(async () => {
        await background('POST', '/api/events', day('נשמר ברקע'));
        await background.database.settled();
      }), 4, 'add an event, in the background');
      // The waited browser's own saves first bring its look up to date with the files the other one wrote.
      const category = await waited('POST', '/api/categories', { name: 'למחיקה', color: '#1f6feb' });
      const editor = await waited('POST', '/api/users', { username: 'editor1', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const toDelete = await waited('POST', '/api/events', day('למחיקה'));

      assert.equal(await cost(() => waited('POST', '/api/events', day('נשמר בהמתנה'))), 4, 'add an event, waited');
      assert.equal(await cost(() => waited('PUT', '/api/units/U-ROOT', { name: 'הארגון החדש' })), 4, 'edit a מסגרת');
      assert.equal(await cost(() => waited('DELETE', `/api/categories/${category.id}`)), 4, 'delete a category');
      assert.equal(await cost(() => waited('DELETE', `/api/events/${toDelete.id}`)), 4, 'delete an event');
      assert.equal(await cost(() => waited('PUT', `/api/users/${editor.id}`, { fullName: 'עורך ב' })), 4, 'update a user');

      // Six seconds later: the last look is no longer fresh, and still the request looks only once.
      const now = Date.now.bind(Date);
      t.mock.method(Date, 'now', () => now() + 6000);
      const later = await waited('POST', '/api/events', day('מאוחר יותר'));
      assert.equal(await cost(() => waited('POST', '/api/events', day('אחרי 5 שניות'))), 4, 'add an event, after 5 seconds');
      t.mock.method(Date, 'now', () => now() + 12_000);
      assert.equal(await cost(() => waited('DELETE', `/api/events/${later.id}`)), 4, 'delete an event, after 5 seconds');

      const titles = (await site.visitor()('GET', '/api/events')).map((event: any) => event.title).sort();
      assert.deepEqual(titles, ['אחרי 5 שניות', 'חימום', 'חימום ברקע', 'נשמר בהמתנה', 'נשמר ברקע'].sort());
      assert.equal((await site.visitor()('GET', '/api/units')).find((unit: any) => unit.id === 'U-ROOT').name, 'הארגון החדש');
    } finally {
      await site.close();
    }
  });

  for (const waitForSaves of [true, false]) {
    test(`someone else's save between the look and the write is refused, made again, and both are kept (${waitForSaves ? 'waited' : 'background'})`, async () => {
      const site = await folderSite();
      try {
        const other = browser(site.folderUrl!, (...args) => fetch(...args), true);
        await other('POST', '/api/auth/login', { username: 'admin', password: PASSWORD });
        await other('POST', '/api/events', day('חימום של האחר'));

        /** Set: the next write of an events file waits for this first. */
        let before: (() => Promise<unknown>) | null = null;
        let conflicts = 0;
        const doFetch: typeof fetch = async (input, init) => {
          const url = decodeURIComponent(String(input));
          if (before && init?.method === 'POST' && url.includes('calendar-events-')) {
            const run = before;
            before = null;
            await run();
          }
          const response = await fetch(input, init);
          if (response.status === 412) conflicts += 1;
          return response;
        };
        const mine = browser(site.folderUrl!, doFetch, waitForSaves);
        const failures: string[] = [];
        mine.database.onSaveState((state: SaveState) => {
          if (state.failed) failures.push(state.failed);
        });
        await mine('POST', '/api/auth/login', { username: 'admin', password: PASSWORD });
        await mine('POST', '/api/events', day('חימום שלי'));
        await mine.database.settled();
        conflicts = 0;

        before = () => other('POST', '/api/events', day('של האחר'));
        await mine('POST', '/api/events', day('שלי'));
        await mine.database.settled();

        assert.equal(before, null, "the other browser saved between this one's look and its write");
        assert.ok(conflicts >= 1, 'the write on the old look was refused');
        assert.deepEqual(failures, []);
        const titles = (await site.visitor()('GET', '/api/events')).map((event: any) => event.title).sort();
        assert.deepEqual(titles, ['חימום של האחר', 'חימום שלי', 'של האחר', 'שלי'].sort());
        // This browser sees both too.
        assert.equal((await mine('GET', '/api/events')).length, 4);
      } finally {
        await site.close();
      }
    });
  }

  test('deleting a record that is not there is refused with 404 for each kind, for an administrator and an editor alike', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      await admin('POST', '/api/users', { username: 'editor1', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const editor = site.visitor();
      await editor.login('editor1');
      const missing: [string, RegExp][] = [
        ['/api/units/NOPE', /המסגרת לא נמצאה/],
        ['/api/units/NOPE?withEvents=1', /המסגרת לא נמצאה/],
        ['/api/categories/NOPE', /הקטגוריה לא נמצאה/],
        ['/api/statuses/NOPE', /הסטטוס לא נמצא/],
        ['/api/layers/NOPE', /השכבה לא נמצאה/],
        ['/api/locations/NOPE', /המיקום לא נמצא/],
        ['/api/spaces/NOPE', /המרחב לא נמצא/],
        ['/api/stays/NOPE?version=1', /השיבוץ לא נמצא/],
        ['/api/users/NOPE', /המשתמש לא נמצא/],
      ];
      const before = await admin.reopen()('GET', '/api/settings');
      for (const who of [admin, editor]) {
        for (const [url, message] of missing) {
          await assert.rejects(who('DELETE', url), (error: any) => refused(404)(error) && message.test(error.message), `${url} (${who === admin ? 'admin' : 'editor'})`);
        }
      }
      // Nothing was written.
      assert.deepEqual(await admin.reopen()('GET', '/api/settings'), before);
      assert.equal((await admin.reopen()('GET', '/api/users')).length, 2);
    } finally {
      await site.close();
    }
  });

  test('a user delete and a space delete made again after a missed read-back find their own work done, with no 404', async () => {
    const lib = await library();
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const user = await admin('POST', '/api/users', { username: 'editor1', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const space = await admin('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT', classification: 'מקומי', active: true });

      await withMissedCheck(admin, () => admin('DELETE', `/api/users/${user.id}`));
      await withMissedCheck(admin, () => admin('DELETE', `/api/spaces/${space.id}`));

      const fresh = lib.browser();
      await fresh.login('admin');
      assert.deepEqual((await fresh('GET', '/api/users')).map((listed: any) => listed.username), ['admin']);
      assert.deepEqual(await fresh('GET', '/api/spaces'), []);
      // Asked again now: not there, so 404.
      await assert.rejects(admin('DELETE', `/api/users/${user.id}`), refused(404));
      await assert.rejects(admin('DELETE', `/api/spaces/${space.id}`), refused(404));
    } finally {
      await lib.close();
    }
  });
});
