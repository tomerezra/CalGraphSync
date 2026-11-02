// A save that fails part-way through its writes (SharePoint version only): once anything was (or may
// have been) written, it is never reported as a plain failure. SharePoint not answering is looked at
// again (and the save made again on what is there); a refusal stops it as "the save may have gone
// through". A failure before any write - a refused first write included - fails as before.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { Database, SETTINGS_FILE, UnknownOutcomeError } from '../client/src/files/database.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import type { CalendarEvent } from '../client/src/types.ts';
import { library, PASSWORD } from './retry-helpers.ts';

const eventsFile = (name: string) => name.startsWith('calendar-events-');
const network = () => new StorageError('אין תקשורת עם SharePoint.', 0, true);
const refused = () => new StorageError('השמירה ל-SharePoint נכשלה: קוד 500.', 500);
const locked = () => new StorageError('קובץ הנתונים נעול כרגע.', 423);

const event = (id: string): CalendarEvent => ({
  id, title: 'שני קבצים', startDate: '2027-05-01', endDate: '2027-05-01', startTime: '', endTime: '', unitId: 'U-ROOT', layerId: '',
  categoryId: 'C-EVENT', location: '', description: '', status: 'מתוכנן', showInGraph: false, blockedUnits: '', locked: false,
  internal: false, createdBy: 'admin', createdAt: '2027-01-01T00:00:00.000Z', updatedBy: 'admin', updatedAt: '2027-01-01T00:00:00.000Z', version: 1,
} as CalendarEvent);

async function setUp() {
  const lib = await library();
  const admin = lib.browser();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  const storage = new FolderStorage(lib.folderUrl);
  const database = new Database(storage);
  await database.read(true);
  await storage.refusesStaleSaves();
  return { lib, storage, database };
}

/** A change written to two files: an events file first, then the settings file. */
const twoFiles = (id: string, name: string) => (draft: any) => {
  draft.settings.siteName = name;
  if (!draft.events.some((existing: CalendarEvent) => existing.id === id)) draft.events.push(event(id));
};

/** What the folder holds now, read afresh. */
async function folder(lib: Awaited<ReturnType<typeof library>>) {
  const fresh = new Database(new FolderStorage(lib.folderUrl));
  return (await fresh.read(true))!;
}

/**
 * Makes `storage.write` of the files that `which` picks fail as `how` says, `times` times (then as
 * usual). 'lost' - written, but no answer came back; 'network' - no answer, nothing written.
 */
function failWrites(storage: FolderStorage, which: (name: string) => boolean, how: 'lost' | 'network' | 'refused' | 'locked', times = Infinity) {
  const { write } = storage;
  const counter = { writes: 0, failed: 0 };
  storage.write = async (name: string, text: string, ifMatch?: string | null) => {
    if (!which(name) || counter.failed >= times) {
      if (which(name)) counter.writes += 1;
      return write.call(storage, name, text, ifMatch ?? null);
    }
    counter.failed += 1;
    if (how === 'lost') {
      counter.writes += 1;
      await write.call(storage, name, text, ifMatch ?? null);
      throw network();
    }
    throw how === 'network' ? network() : how === 'refused' ? refused() : locked();
  };
  return counter;
}

describe('a save that fails part-way through its writes (SharePoint version)', () => {
  test('the second file gets no answer once: looked at again, saved once, nothing lost', async () => {
    const { lib, storage, database } = await setUp();
    try {
      const settings = failWrites(storage, (name) => name === SETTINGS_FILE, 'network', 1);
      await database.mutate(twoFiles('E-TWO-1', 'אחרי תקלה'));
      const data = await folder(lib);
      assert.equal(data.settings.siteName, 'אחרי תקלה');
      assert.equal(data.events.filter((candidate) => candidate.id === 'E-TWO-1').length, 1, 'the event is there once');
      assert.equal(settings.failed, 1);
    } finally {
      await lib.close();
    }
  });

  test('the second file never answers: "the save may have gone through", not a failure', async () => {
    const { lib, storage, database } = await setUp();
    try {
      failWrites(storage, (name) => name === SETTINGS_FILE, 'network');
      await assert.rejects(database.mutate(twoFiles('E-TWO-2', 'לא ענה')), (error: unknown) => error instanceof UnknownOutcomeError);
      // The events file did go through.
      assert.ok((await folder(lib)).events.some((candidate) => candidate.id === 'E-TWO-2'));
    } finally {
      await lib.close();
    }
  });

  for (const [what, how] of [['refused (500)', 'refused'], ['locked (423)', 'locked']] as const) {
    test(`the second file ${what}: stopped at once as "the save may have gone through"`, async () => {
      const { lib, storage, database } = await setUp();
      try {
        const events = failWrites(storage, eventsFile, 'refused', 0);
        failWrites(storage, (name) => name === SETTINGS_FILE, how);
        const started = Date.now();
        await assert.rejects(database.mutate(twoFiles('E-TWO-3', 'סורב')), (error: unknown) => error instanceof UnknownOutcomeError);
        assert.ok(Date.now() - started < 3000, 'not made again');
        assert.equal(events.writes, 1, 'the first file written once');
        assert.ok((await folder(lib)).events.some((candidate) => candidate.id === 'E-TWO-3'));
      } finally {
        await lib.close();
      }
    });
  }

  test('looking at the second file before writing it gets no answer: looked at again, saved once', async () => {
    const { lib, storage, database } = await setUp();
    try {
      const { etag } = storage;
      let wroteEvents = false;
      let failed = 0;
      const { write } = storage;
      storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        const result = await write.call(storage, name, text, ifMatch ?? null);
        if (eventsFile(name)) wroteEvents = true;
        return result;
      };
      storage.etag = async (name: string) => {
        if (name === SETTINGS_FILE && wroteEvents && failed++ === 0) throw network();
        return etag.call(storage, name);
      };
      await database.mutate(twoFiles('E-TWO-4', 'אחרי בדיקה'));
      const data = await folder(lib);
      assert.equal(data.settings.siteName, 'אחרי בדיקה');
      assert.equal(data.events.filter((candidate) => candidate.id === 'E-TWO-4').length, 1);
      assert.equal(failed > 0, true, 'the look did fail');
    } finally {
      await lib.close();
    }
  });

  test('the first write is sent but its answer is lost: looked at again, done once', async () => {
    const { lib, storage, database } = await setUp();
    try {
      const settings = failWrites(storage, (name) => name === SETTINGS_FILE, 'lost', 1);
      await database.mutate((draft) => {
        draft.settings.siteName = 'נשלח';
      });
      assert.equal((await folder(lib)).settings.siteName, 'נשלח');
      assert.equal(settings.writes, 1, 'found done, not written again');
    } finally {
      await lib.close();
    }
  });

  test('the first write never gets an answer: "the save may have gone through", not a failure', async () => {
    const { lib, storage, database } = await setUp();
    try {
      failWrites(storage, (name) => name === SETTINGS_FILE, 'network');
      await assert.rejects(
        database.mutate((draft) => {
          draft.settings.siteName = 'אולי';
        }),
        (error: unknown) => error instanceof UnknownOutcomeError,
      );
    } finally {
      await lib.close();
    }
  });

  test('the first write refused: nothing was written, so it fails as before', async () => {
    const { lib, storage, database } = await setUp();
    try {
      failWrites(storage, (name) => name === SETTINGS_FILE, 'refused');
      const started = Date.now();
      await assert.rejects(
        database.mutate((draft) => {
          draft.settings.siteName = 'סורב';
        }),
        (error: unknown) => error instanceof StorageError && !(error instanceof UnknownOutcomeError) && error.status === 500,
      );
      assert.ok(Date.now() - started < 3000);
      assert.notEqual((await folder(lib)).settings.siteName, 'סורב');
    } finally {
      await lib.close();
    }
  });

  test('the daily backup refused on the save made again after a write: "the save may have gone through"', async () => {
    const { lib, storage, database } = await setUp();
    try {
      // The first attempt cannot tell whether today's backup is there (so it writes none), writes
      // the events file and gets no answer for the settings; the second attempt's backup is refused.
      const { exists, write } = storage;
      let looks = 0;
      storage.exists = async (name: string) => (looks++ === 0 ? null : exists.call(storage, name));
      let settingsTries = 0;
      storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        if (name.startsWith('calendar-backup-')) throw refused();
        if (name === SETTINGS_FILE && settingsTries++ === 0) throw network();
        return write.call(storage, name, text, ifMatch ?? null);
      };
      // Today's backup is not there yet (a fresh library), so the second attempt writes it.
      await assert.rejects(database.mutate(twoFiles('E-TWO-5', 'גיבוי')), (error: unknown) => error instanceof UnknownOutcomeError);
      assert.ok(looks >= 2, 'the backup was looked for again');
    } finally {
      await lib.close();
    }
  });

  test('a failure before anything was written still fails as before (the daily backup refused)', async () => {
    const { lib, storage, database } = await setUp();
    try {
      const { write } = storage;
      storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        if (name.startsWith('calendar-backup-')) throw refused();
        return write.call(storage, name, text, ifMatch ?? null);
      };
      await assert.rejects(
        database.mutate((draft) => {
          draft.settings.siteName = 'לפני';
        }),
        (error: unknown) => error instanceof StorageError && !(error instanceof UnknownOutcomeError),
      );
    } finally {
      await lib.close();
    }
  });
});
