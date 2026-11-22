// The lost-save watch (SharePoint version only): a slow save by someone else, started before this
// browser's confirmed save, replaces the file afterwards (the stand-in SharePoint is set to ignore
// version marks, as some do). A while later this browser notices that its mark is gone and makes
// its event change again - or, when that cannot be done, says so in an amber notice.
//
// Deterministic: the slow writer's PUT is held until the watching browser's save is confirmed, and
// the watching browser's reads wait until the slow save has ended - so the watch always looks after it.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database, SETTINGS_FILE } from '../client/src/files/database.ts';
import { OVERWRITTEN, OVERWRITTEN_COLOR } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { errorClass } from '../client/src/notices.ts';
import { library, PASSWORD } from './retry-helpers.ts';

const day = { startDate: '2027-05-03', endDate: '2027-05-03', categoryId: 'C-EVENT', unitId: 'U-ROOT' };
const eventsFile = (name: string) => name.startsWith('calendar-events-');
/** Short watch delays for the tests (the page uses 20, 60 and 120 seconds). */
const DELAYS = [30, 60, 90];

type Lib = Awaited<ReturnType<typeof library>>;

/** A browser whose saves are watched with short delays; `background`: event changes saved in the background, as on the page. */
function watchingBrowser(lib: Lib, background: boolean, delays = DELAYS) {
  const memory = new Map<string, string>();
  const session = {
    getItem: (key: string) => memory.get(key) ?? null,
    setItem: (key: string, value: string) => void memory.set(key, value),
    removeItem: (key: string) => void memory.delete(key),
  };
  const storage = new FolderStorage(lib.folderUrl);
  const database = new Database(storage, { watchDelays: delays });
  const backend = new Backend(database, session, 4, !background);
  const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
  const failures: string[] = [];
  database.onSaveState((state) => state.failed && failures.push(state.failed));
  return Object.assign(api, {
    storage, database, failures,
    login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
    /** The lines the watch left on the diagnostics screen. */
    watchLines: () => storage.log.filter((line) => line.includes('lost-save watch')),
  });
}

/** Holds `browser`'s next write of a file (an events file, by default) until `release()`; `reached` resolves when it is waiting. */
function holdWrites(storage: FolderStorage, held: (name: string) => boolean = eventsFile) {
  const { write } = storage;
  let release!: () => void;
  const gate = new Promise<void>((resolve) => (release = resolve));
  let reached!: () => void;
  const waiting = new Promise<void>((resolve) => (reached = resolve));
  storage.write = async (name: string, text: string, ifMatch?: string | null) => {
    if (held(name)) {
      reached();
      await gate;
      storage.write = write;
    }
    return write.call(storage, name, text, ifMatch ?? null);
  };
  return { waiting, release };
}

/**
 * The scenario: `slow` starts its save (`slowSave`), which waits just before writing; meanwhile
 * `watcher` makes and confirms its change (`watchedSave`); then the slow save writes over it.
 */
async function overwritten(
  watcher: ReturnType<typeof watchingBrowser>, slow: { storage: FolderStorage }, slowSave: () => Promise<unknown>, watchedSave: () => Promise<unknown>,
  file?: (name: string) => boolean,
) {
  const held = holdWrites(slow.storage, file);
  const slowDone = slowSave().catch((error) => error);
  await held.waiting;
  await watchedSave();
  await watcher.database.settled();
  // From now on the watcher looks only after the slow save has ended.
  const { read } = watcher.storage;
  watcher.storage.read = async (name: string) => {
    await slowDone;
    return read.call(watcher.storage, name);
  };
  held.release();
  const slowOutcome = await slowDone;
  assert.ok(!(slowOutcome instanceof Error), `the slow save went through: ${slowOutcome}`);
  await watcher.database.watched();
}

async function setUp(background = false, delays = DELAYS) {
  const lib = await library();
  const admin = lib.browser();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  const first = await admin('POST', '/api/events', { ...day, title: 'ראשון' });
  const second = await admin('POST', '/api/events', { ...day, title: 'שני', startDate: '2027-05-04', endDate: '2027-05-04' });
  const watcher = watchingBrowser(lib, background, delays);
  await watcher.login('admin');
  const slow = lib.browser();
  await slow.login('admin');
  const fresh = (id: string) => lib.browser()('GET', `/api/events/${id}`).catch(() => null);
  return { lib, first, second, watcher, slow, fresh };
}

describe('the lost-save watch (SharePoint version)', () => {
  test('a change saved in the background and overwritten later is made again, quietly', async () => {
    const { lib, first, second, watcher, slow, fresh } = await setUp(true);
    try {
      await overwritten(
        watcher, slow,
        () => slow('PUT', `/api/events/${second.id}`, { title: 'שני של האיטי', version: 1 }),
        () => watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 }),
      );
      assert.equal((await fresh(first.id)).title, 'ראשון אחרי שינוי', 'made again');
      assert.equal((await fresh(first.id)).version, 2);
      assert.equal((await fresh(second.id)).title, 'שני של האיטי', 'the slow save is kept too');
      assert.deepEqual(watcher.failures, [], 'no notice');
      assert.ok(watcher.watchLines().some((line) => line.includes('was made again')), 'a line on the diagnostics screen');
    } finally {
      await lib.close();
    }
  });

  test('a new event overwritten later is made again, with the same id, once', async () => {
    const { lib, second, watcher, slow, fresh } = await setUp();
    try {
      let created: any;
      await overwritten(
        watcher, slow,
        () => slow('PUT', `/api/events/${second.id}`, { title: 'שני של האיטי', version: 1 }),
        async () => (created = await watcher('POST', '/api/events', { ...day, title: 'חדש', startDate: '2027-05-05', endDate: '2027-05-05' })),
      );
      const all = (await lib.browser()('GET', '/api/events')).filter((event: any) => event.title === 'חדש');
      assert.deepEqual(all.map((event: any) => event.id), [created.id]);
      assert.equal((await fresh(second.id)).title, 'שני של האיטי');
      assert.deepEqual(watcher.failures, []);
      assert.ok(watcher.watchLines().some((line) => line.includes('was made again')), 'it really was overwritten');
    } finally {
      await lib.close();
    }
  });

  test('a delete overwritten later is made again when the event is still the one deleted', async () => {
    const { lib, first, second, watcher, slow, fresh } = await setUp();
    try {
      await overwritten(
        watcher, slow,
        () => slow('PUT', `/api/events/${second.id}`, { title: 'שני של האיטי', version: 1 }),
        () => watcher('DELETE', `/api/events/${first.id}`),
      );
      assert.equal(await fresh(first.id), null, 'deleted again');
      const bin = (await watcher('GET', '/api/deleted')).filter((record: any) => record.event.id === first.id);
      assert.equal(bin.length, 1, 'in the recycle bin once');
      assert.deepEqual(watcher.failures, []);
      assert.ok(watcher.watchLines().some((line) => line.includes('was made again')), 'it really was overwritten');
    } finally {
      await lib.close();
    }
  });

  test('a restore from the recycle bin overwritten later is made again', async () => {
    const { lib, first, second, watcher, slow, fresh } = await setUp();
    try {
      await watcher('DELETE', `/api/events/${first.id}`);
      await overwritten(
        watcher, slow,
        () => slow('PUT', `/api/events/${second.id}`, { title: 'שני של האיטי', version: 1 }),
        () => watcher('POST', `/api/deleted/${first.id}/restore`, {}),
      );
      assert.equal((await fresh(first.id)).title, 'ראשון', 'restored again');
      assert.deepEqual((await watcher('GET', '/api/deleted')).filter((record: any) => record.event.id === first.id), []);
      assert.equal((await fresh(second.id)).title, 'שני של האיטי');
      assert.deepEqual(watcher.failures, []);
      assert.ok(watcher.watchLines().some((line) => line.includes('was made again')), 'it really was overwritten');
    } finally {
      await lib.close();
    }
  });

  test('a delete is not made again over someone else\'s later edit: an amber notice instead', async () => {
    const { lib, first, watcher, slow, fresh } = await setUp();
    try {
      await overwritten(
        watcher, slow,
        () => slow('PUT', `/api/events/${first.id}`, { title: 'ראשון של האיטי', version: 1 }),
        () => watcher('DELETE', `/api/events/${first.id}`),
      );
      assert.equal((await fresh(first.id)).title, 'ראשון של האיטי', 'the later edit stays');
      assert.deepEqual(watcher.failures, [OVERWRITTEN('ראשון')]);
    } finally {
      await lib.close();
    }
  });

  test('a change to an event deleted meanwhile cannot be made again: an amber notice with the exact text', async () => {
    const { lib, first, watcher, slow, fresh } = await setUp();
    try {
      await overwritten(
        watcher, slow,
        () => slow('DELETE', `/api/events/${first.id}`),
        () => watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 }),
      );
      assert.equal(await fresh(first.id), null, 'not brought back');
      const expected = 'השינוי שלך במופע "ראשון" נדרס בשמירה של מישהו אחר ולא ניתן היה להחזיר אותו. כדאי לפתוח את המופע ולבדוק.';
      assert.deepEqual(watcher.failures, [expected]);
      assert.equal(errorClass(expected), 'error warning', 'amber');
      assert.ok(watcher.watchLines().some((line) => line.includes('could not be made again')));
    } finally {
      await lib.close();
    }
  });

  test("a unit's colour overwritten later is made again; when its unit was deleted meanwhile, a notice about the colour", async () => {
    const { lib, watcher, slow } = await setUp();
    const settingsFile = (name: string) => name === SETTINGS_FILE;
    const red = '#ff4a4b';
    const blue = '#3c95ff';
    try {
      const north = await watcher('POST', '/api/units', { name: 'צפון', parentId: '', color: red });
      await overwritten(
        watcher, slow,
        () => slow('PUT', '/api/settings', { siteName: 'לוח האגף' }),
        () => watcher('PUT', `/api/units/${north.id}/color`, { color: blue }),
        settingsFile,
      );
      const units = await lib.browser()('GET', '/api/units');
      assert.equal(units.find((unit: any) => unit.id === north.id).color, blue, 'made again');
      assert.deepEqual(watcher.failures, []);

      const south = await watcher('POST', '/api/units', { name: 'דרום', parentId: '', color: red });
      await overwritten(
        watcher, slow,
        () => slow('DELETE', `/api/units/${south.id}`),
        () => watcher('PUT', `/api/units/${south.id}/color`, { color: '#00b352' }),
        settingsFile,
      );
      const expected = 'הצבע שבחרת למסגרת "דרום" נדרס בשמירה של מישהו אחר ולא ניתן היה להחזיר אותו. כדאי לבדוק את הצבע שלה.';
      assert.equal(OVERWRITTEN_COLOR('דרום'), expected);
      assert.deepEqual(watcher.failures, [expected]);
      assert.equal(errorClass(expected), 'error warning', 'amber');
    } finally {
      await lib.close();
    }
  });

  test('a change still in the file is left alone: three looks, nothing made again', async () => {
    // The first look well after the save has returned, so that every look is counted.
    const delays = [300, 350, 400];
    const { lib, first, watcher } = await setUp(false, delays);
    try {
      await watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 });
      const { write, read } = watcher.storage;
      let writes = 0;
      let looks = 0;
      watcher.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        writes += 1;
        return write.call(watcher.storage, name, text, ifMatch ?? null);
      };
      watcher.storage.read = async (name: string) => {
        if (eventsFile(name)) looks += 1;
        return read.call(watcher.storage, name);
      };
      await watcher.database.watched();
      assert.equal(looks, delays.length);
      assert.equal(writes, 0);
      assert.deepEqual(watcher.watchLines(), []);
      assert.deepEqual(watcher.failures, []);
    } finally {
      await lib.close();
    }
  });

  test(`a mark gone after 30+ writes since: a diagnostics line only`, async () => {
    const { lib, first, watcher } = await setUp();
    try {
      // Gate the watcher's reads until the file was rewritten as if written 30 more times.
      let rewritten!: () => void;
      const ready = new Promise<void>((resolve) => (rewritten = resolve));
      const { read, write } = watcher.storage;
      await watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 });
      watcher.storage.read = async (name: string) => {
        await ready;
        return read.call(watcher.storage, name);
      };
      let writes = 0;
      watcher.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        writes += 1;
        return write.call(watcher.storage, name, text, ifMatch ?? null);
      };
      const other = new FolderStorage(lib.folderUrl);
      const files = await other.list();
      const name = files!.map((file) => file.name).find(eventsFile)!;
      const file = JSON.parse((await other.read(name))!.text);
      await other.write(name, JSON.stringify({ ...file, revision: file.revision + 30, writes: Array.from({ length: 30 }, (_, i) => `other-${i}`) }));
      rewritten();
      await watcher.database.watched();
      assert.equal(writes, 0, 'nothing made again');
      assert.deepEqual(watcher.failures, []);
      assert.ok(watcher.watchLines().some((line) => line.includes('not checked')));
    } finally {
      await lib.close();
    }
  });

  test('the folder out of reach at every look: a diagnostics line only', async () => {
    const { lib, first, watcher } = await setUp();
    try {
      await watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 });
      watcher.storage.read = async () => {
        throw new StorageError('אין תקשורת עם SharePoint.', 0, true);
      };
      await watcher.database.watched();
      assert.deepEqual(watcher.failures, []);
      assert.deepEqual(watcher.watchLines().length, 1);
      assert.ok(watcher.watchLines()[0].includes('could not be checked'));
    } finally {
      await lib.close();
    }
  });

  for (const meanwhile of ['changed', 'deleted'] as const) {
    test(`after logout the watch ends: nothing made again, no notice (event ${meanwhile} by the slow save)`, async () => {
      const { lib, first, second, watcher, slow, fresh } = await setUp();
      try {
        const held = holdWrites(slow.storage);
        const slowDone = (meanwhile === 'deleted'
          ? slow('DELETE', `/api/events/${first.id}`)
          : slow('PUT', `/api/events/${second.id}`, { title: 'שני של האיטי', version: 1 })
        ).catch((error) => error);
        await held.waiting;
        await watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 });
        // The watcher's looks wait until it has logged out and the slow save has ended.
        let loggedOut!: () => void;
        const out = new Promise<void>((resolve) => (loggedOut = resolve));
        const { read, write } = watcher.storage;
        watcher.storage.read = async (name: string) => {
          await out;
          await slowDone;
          return read.call(watcher.storage, name);
        };
        let writes = 0;
        watcher.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
          writes += 1;
          return write.call(watcher.storage, name, text, ifMatch ?? null);
        };
        held.release();
        assert.ok(!((await slowDone) instanceof Error));
        await watcher('POST', '/api/auth/logout');
        loggedOut();
        await watcher.database.watched();
        await new Promise((resolve) => setTimeout(resolve, DELAYS[DELAYS.length - 1] + 50));
        assert.equal(writes, 0, 'nothing made again');
        assert.deepEqual(watcher.failures, [], 'no notice');
        assert.deepEqual(watcher.watchLines(), []);
        if (meanwhile === 'deleted') assert.equal(await fresh(first.id), null);
        else assert.equal((await fresh(first.id)).title, 'ראשון', 'the overwritten change stays lost');
      } finally {
        await lib.close();
      }
    });
  }

  test('a change saved in the background, still pending at logout, is not watched once confirmed', async () => {
    const { lib, first, watcher } = await setUp(true);
    try {
      // The save is held until logout has begun, so it is confirmed only during logout's wait.
      const held = holdWrites(watcher.storage);
      await watcher('PUT', `/api/events/${first.id}`, { title: 'ראשון אחרי שינוי', version: 1 });
      await held.waiting;
      assert.equal(watcher.database.pendingCount, 1, 'still pending');
      const logout = watcher('POST', '/api/auth/logout');
      held.release();
      await logout;
      assert.equal(watcher.database.pendingCount, 0, 'saved before the logout ended');
      const { read } = watcher.storage;
      let looks = 0;
      watcher.storage.read = async (name: string) => {
        looks += 1;
        return read.call(watcher.storage, name);
      };
      await watcher.database.watched();
      await new Promise((resolve) => setTimeout(resolve, DELAYS[DELAYS.length - 1] + 50));
      assert.equal(looks, 0, 'no look after logout');
      assert.equal((await lib.browser()('GET', `/api/events/${first.id}`)).title, 'ראשון אחרי שינוי');
    } finally {
      await lib.close();
    }
  });

  test('settings and other changes are not watched', async () => {
    const { lib, watcher } = await setUp();
    try {
      await watcher('POST', '/api/categories', { name: 'לא נצפה', color: '#123456' });
      const { read } = watcher.storage;
      let looks = 0;
      watcher.storage.read = async (name: string) => {
        if (name === SETTINGS_FILE) looks += 1;
        return read.call(watcher.storage, name);
      };
      await watcher.database.watched();
      await new Promise((resolve) => setTimeout(resolve, DELAYS[DELAYS.length - 1] + 50));
      assert.equal(looks, 0);
    } finally {
      await lib.close();
    }
  });
});
