// What a save reports when the folder could not be read after writing (SharePoint version only):
// "approve all" counts right after a retry; a failure to read back, or to look at the folder again,
// after the write is not a failure but "not confirmed yet"; and when the folder stays out of reach,
// the save is said to be unknown - never written twice. Before any write, a failure fails at once.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { Database, SETTINGS_FILE, UNKNOWN_OUTCOME, UnknownOutcomeError } from '../client/src/files/database.ts';
import type { StoredFile } from '../client/src/files/storage.ts';
import { EDITOR } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { library, PASSWORD, withMissedCheck } from './retry-helpers.ts';

const day = { startDate: '2027-04-01', endDate: '2027-04-01', categoryId: 'C-EVENT' };
const eventsFile = (name: string) => name.startsWith('calendar-events-');

async function setUp() {
  const lib = await library();
  const admin = lib.browser();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  return { lib, admin };
}

/** Counts the writes of `file` made through `storage` from now on. */
function countWrites(storage: FolderStorage, file: (name: string) => boolean) {
  const { write } = storage;
  const counter = { count: 0 };
  storage.write = async (name: string, text: string, ifMatch?: string | null) => {
    if (file(name)) counter.count += 1;
    return write.call(storage, name, text, ifMatch ?? null);
  };
  return counter;
}

describe('the outcome of a save whose read-back failed (SharePoint version)', () => {
  test('"approve all" made again after a missed read-back reports what it approved', async () => {
    const { lib, admin } = await setUp();
    try {
      const unit = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT', color: '#cf222e' });
      await admin('POST', '/api/users', { username: 'team', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: unit.id });
      const editor = lib.browser();
      await editor.login('team');
      const locked = await admin('POST', '/api/events', { ...day, title: 'נעול', unitId: unit.id, locked: true });
      const request = await editor('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'אושר' }, note: '' });

      const result = await withMissedCheck(admin, () => admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { file: eventsFile });
      assert.deepEqual(result, { approved: 1, left: 0 });
      assert.equal((await admin('GET', `/api/events/${locked.id}`)).title, 'אושר');
      assert.equal((await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id).status, 'אושרה');
    } finally {
      await lib.close();
    }
  });

  test('a read-back that fails once with a network error: the save is made again and succeeds, exactly once', async () => {
    const { lib, admin } = await setUp();
    try {
      const created = await withMissedCheck(admin, () => admin('POST', '/api/events', { ...day, title: 'בדיקת רשת', unitId: 'U-ROOT' }), {
        file: eventsFile, answers: ['network'],
      });
      const events = (await lib.browser()('GET', '/api/events')).filter((event: any) => event.title === 'בדיקת רשת');
      assert.deepEqual(events.map((event: any) => event.id), [created.id]);
      // Changing it the same way: no false "the same event already exists" from the event itself.
      const changed = await withMissedCheck(admin, () => admin('PUT', `/api/events/${created.id}`, { title: 'בדיקת רשת 2', version: 1 }), {
        file: eventsFile, answers: ['network'],
      });
      assert.equal(changed.version, 2);
      assert.equal((await lib.browser()('GET', `/api/events/${created.id}`)).title, 'בדיקת רשת 2');
    } finally {
      await lib.close();
    }
  });

  test('looking at the folder fails after the write: the save is made again and succeeds, exactly once', async () => {
    const { lib, admin } = await setUp();
    try {
      // The read-back misses, and then reading the folder again at the start of the next attempt fails.
      const created = await withMissedCheck(admin, () => admin('POST', '/api/categories', { name: 'אחרי תקלה', color: '#123456' }), {
        answers: ['missing', 'network'],
      });
      const all = (await lib.browser()('GET', '/api/categories')).filter((category: any) => category.name === 'אחרי תקלה');
      assert.deepEqual(all.map((category: any) => category.id), [created.id]);
    } finally {
      await lib.close();
    }
  });

  test('the folder still out of reach after the write: "the save may have gone through", written once', async () => {
    const { lib, admin } = await setUp();
    try {
      const writes = countWrites(admin.storage, (name) => name === SETTINGS_FILE);
      await assert.rejects(
        withMissedCheck(admin, () => admin('POST', '/api/categories', { name: 'לא ידוע', color: '#654321' }), { answers: 'down' }),
        (error: unknown) => error instanceof UnknownOutcomeError && error.message === UNKNOWN_OUTCOME,
      );
      assert.equal(writes.count, 1, 'never written twice');
      const all = (await lib.browser()('GET', '/api/categories')).filter((category: any) => category.name === 'לא ידוע');
      assert.equal(all.length, 1, 'it did go through');
    } finally {
      await lib.close();
    }
  });

  test('saved in the background: the notice says only that the save may have gone through', async () => {
    const { lib } = await setUp();
    try {
      const storage = new FolderStorage(lib.folderUrl);
      const database = new Database(storage);
      await database.read(true);
      const failures: string[] = [];
      database.onSaveState((state) => state.failed && failures.push(state.failed));
      const { read, write } = storage;
      let written = false;
      storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        const result = await write.call(storage, name, text, ifMatch ?? null);
        if (name === SETTINGS_FILE && result === 'ok') written = true;
        return result;
      };
      storage.read = async (name: string) => {
        if (name === SETTINGS_FILE && written) throw new StorageError('אין תקשורת עם SharePoint.', 0, true);
        return read.call(storage, name);
      };
      await database.mutateInBackground('שמירת ההגדרות נכשלה', (draft) => {
        draft.settings.siteName = 'ברקע';
      }, { draft: { title: 'x' }, userId: 'U1' });
      await database.settled();
      assert.deepEqual(failures, [UNKNOWN_OUTCOME]);
    } finally {
      await lib.close();
    }
  });

  // After the write, only SharePoint not answering at all is "not confirmed yet". A file that cannot
  // be read fails the save as before - at once, not as "unknown"; an answer that refuses stops it at
  // once too, but as "unknown": the change was written.
  for (const [what, answer, unknown] of [
    ['an unreadable file', () => ({ text: '{garbage', etag: 'x' }) as StoredFile, false],
    ['a file not in the expected shape', () => ({ text: '{"format":2}', etag: 'y' }) as StoredFile, false],
    ['a refusal (500)', () => { throw new StorageError('הקריאה מ-SharePoint נכשלה: קוד 500.', 500); }, true],
    ['no permission (403)', () => { throw new StorageError('הקריאה מ-SharePoint נכשלה: אין הרשאה.', 403); }, true],
  ] as const) {
    test(`after the write, ${what} stops the save at once, ${unknown ? 'as "unknown"' : 'not as "unknown"'}`, async () => {
      const { lib } = await setUp();
      try {
        const storage = new FolderStorage(lib.folderUrl);
        const database = new Database(storage);
        await database.read(true);
        const { read, write } = storage;
        let written = false;
        storage.write = async (name: string, text: string, ifMatch?: string | null) => {
          const result = await write.call(storage, name, text, ifMatch ?? null);
          if (name === SETTINGS_FILE && result === 'ok') written = true;
          return result;
        };
        // The read-back misses once (the save is made again), then reading the folder gives the answer.
        let reads = 0;
        storage.read = async (name: string) => {
          if (name !== SETTINGS_FILE || !written) return read.call(storage, name);
          return reads++ === 0 ? null : answer();
        };
        // Every file fetched again, so that the next look at the folder reads the settings file.
        storage.etags = async () => null;
        const started = Date.now();
        await assert.rejects(
          database.mutate((draft) => {
            draft.settings.siteName = 'פגום';
          }),
          (error: unknown) => error instanceof StorageError && (error instanceof UnknownOutcomeError) === unknown && !error.network,
        );
        assert.ok(Date.now() - started < 3000, 'not made again until the attempts ran out');
      } finally {
        await lib.close();
      }
    });
  }

  test('a step of an "אישור" request, approved alone or with "approve all", made again after a missed read-back: applied once', async () => {
    const { lib, admin } = await setUp();
    try {
      const A = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const B = await admin('POST', '/api/units', { name: 'מחלקה', parentId: A.id });
      const editor = async (username: string, unitId: string) => {
        await admin('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId });
        const browser = lib.browser();
        await browser.login(username);
        return browser;
      };
      const root = await editor('root', 'U-ROOT');
      const a = await editor('aaa', A.id);
      const b = await editor('bbb', B.id);
      await admin('PUT', `/api/units/${B.id}/approval`, { needsApproval: true });
      // Dates the top מסגרת blocks for B: B's new event needs two steps - the block (U-ROOT), then A.
      const block = await admin('POST', '/api/events', { ...day, title: 'חסימה', unitId: 'U-ROOT', blockedUnits: [B.id] });
      const ask = (title: string) => b('POST', '/api/requests', {
        subject: 'אישור', action: 'הוספה', changes: { ...day, title, startDate: block.startDate, endDate: block.endDate, unitId: B.id }, note: '',
      });
      // Read fresh, as the asker.
      const requestOf = async (id: string) => {
        const fresh = lib.browser();
        await fresh.login('bbb');
        return (await fresh('GET', '/api/requests')).find((request: any) => request.id === id);
      };
      const madeOnce = async (title: string, expected: number) => {
        const fresh = lib.browser();
        await fresh.login('admin');
        assert.equal((await fresh('GET', '/api/events?internal=1')).filter((event: any) => event.title === title).length, expected);
      };

      // The first step approved alone.
      const first = await ask('שלב');
      assert.deepEqual(first.steps.map((step: any) => step.unitId), ['U-ROOT', A.id]);
      const decided = await withMissedCheck(root, () => root('POST', `/api/requests/${first.id}/approve`), { file: eventsFile });
      assert.deepEqual([decided.step, decided.status], [1, 'ממתינה']);
      let stored = await requestOf(first.id);
      assert.deepEqual([stored.step, stored.status, stored.steps[0].approvedBy, stored.steps[1].approvedBy], [1, 'ממתינה', 'root', undefined]);
      await madeOnce('שלב', 0);

      // The first step approved with "approve all".
      const second = await ask('הכל');
      const result = await withMissedCheck(root, () => root('POST', '/api/requests/approve-all', { ids: [second.id] }), { file: eventsFile });
      assert.deepEqual(result, { approved: 1, left: 0 });
      stored = await requestOf(second.id);
      assert.deepEqual([stored.step, stored.status, stored.steps[0].approvedBy, stored.steps[1].approvedBy], [1, 'ממתינה', 'root', undefined]);
      await madeOnce('הכל', 0);

      // The last step, also made again: the event is made once, and the request approved.
      const done = await withMissedCheck(a, () => a('POST', `/api/requests/${first.id}/approve`), { file: eventsFile });
      assert.equal(done.status, 'אושרה');
      await madeOnce('שלב', 1);
    } finally {
      await lib.close();
    }
  });

  test('a failure before anything was written fails the save at once', async () => {
    const { lib } = await setUp();
    try {
      const storage = new FolderStorage(lib.folderUrl);
      const database = new Database(storage);
      await database.read(true);
      await storage.refusesStaleSaves();
      const writes = countWrites(storage, (name) => name.startsWith('calendar-'));
      const down = async () => {
        throw new StorageError('אין תקשורת עם SharePoint.', 0, true);
      };
      storage.read = down;
      storage.etag = down;
      storage.list = down;
      const started = Date.now();
      await assert.rejects(
        database.mutate((draft) => {
          draft.settings.siteName = 'לא יישמר';
        }),
        (error: unknown) => error instanceof StorageError && !(error instanceof UnknownOutcomeError) && error.status === 0,
      );
      assert.ok(Date.now() - started < 1000, 'no attempts made again');
      assert.equal(writes.count, 0);
    } finally {
      await lib.close();
    }
  });
});
