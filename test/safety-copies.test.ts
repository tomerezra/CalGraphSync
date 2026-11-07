// SharePoint version only: a copy of all the data is kept before deleting a unit or layer with its
// events, before a bulk delete and before an Excel import (only when it will really add something),
// and by hand ("גיבוי עכשיו"). They are listed with the backups under their label, the newest 20 are
// kept (together with the copies kept before a restore), a copy that cannot be saved stops the
// action, and a save made again writes the copy only once.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import { Backend } from '../client/src/files/backend.ts';
import { COPY_FAILED, Database, KEPT_COPIES, SETTINGS_FILE } from '../client/src/files/database.ts';
import { EDITOR } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';
import { type Browser, withMissedCheck } from './retry-helpers.ts';

const PASSWORD = 'test-password-1';
const COPY = /^calendar-copy-.*\.txt$/;

async function library(options: Record<string, unknown> = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-safety-copies-'));
  const server = createFakeSharePoint({ dataDir, options: { delayMs: 5, ifMatch: false, ...options } });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const folderUrl = `http://127.0.0.1:${(server.address() as any).port}${encodeURI(FOLDER)}`;

  function browser() {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const storage = new FolderStorage(folderUrl);
    const backend = new Backend(new Database(storage), session, 4, true);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    /** Names of the copies this browser wrote (each write counted). */
    const copiesWritten: string[] = [];
    const { write } = storage;
    storage.write = async (name: string, text: string, ifMatch?: string | null) => {
      if (COPY.test(name) || name.startsWith('calendar-before-restore-')) copiesWritten.push(name);
      return write.call(storage, name, text, ifMatch ?? null);
    };
    return Object.assign(api, {
      storage, backend, copiesWritten,
      login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
    });
  }

  const admin = browser();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  const files = async () => (await fs.readdir(dataDir)).sort();
  const readFile = async (name: string) => JSON.parse(await fs.readFile(path.join(dataDir, name), 'utf8'));
  return {
    admin, browser, files, readFile, dataDir, folderUrl,
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

type Lib = Awaited<ReturnType<typeof library>>;

const sample = (overrides = {}) => ({
  title: 'כנס', startDate: '2027-03-03', endDate: '2027-03-03', unitId: 'U-ROOT', categoryId: 'C-EVENT', ...overrides,
});

/** The copies listed for the administrator (not the daily backups), newest first. */
const copies = async (api: (method: string, url: string) => Promise<any>) =>
  (await api('GET', '/api/backups')).filter((backup: any) => backup.beforeRestore);

const statusOf = (expected: number) => (error: any) => error.status === expected;

describe('safety copies before risky actions (SharePoint version)', () => {
  test('deleting a unit with its events keeps a copy first, which brings the unit and its events back', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const unit = await admin('POST', '/api/units', { name: 'צוות א', parentId: 'U-ROOT', color: '#123456' });
      await admin('POST', '/api/events', sample({ title: 'של הצוות', unitId: unit.id }));
      // Without its events (none), or asked to delete with events when there are none: no copy.
      const empty = await admin('POST', '/api/units', { name: 'צוות ריק', parentId: 'U-ROOT', color: '#123456' });
      await admin('DELETE', `/api/units/${empty.id}?withEvents=1`);
      assert.deepEqual(await copies(admin), [], 'nothing of value was deleted, so no copy');
      // Refused (has events, not asked to delete them): no copy either.
      await assert.rejects(admin('DELETE', `/api/units/${unit.id}`), statusOf(400));
      assert.deepEqual(admin.copiesWritten, []);

      await admin('DELETE', `/api/units/${unit.id}?withEvents=1`);
      const listed = await copies(admin);
      assert.equal(listed.length, 1);
      assert.equal(listed[0].label, 'לפני מחיקת מסגרת צוות א');
      assert.match(listed[0].name, COPY);
      assert.ok((await lib.files()).includes(listed[0].name), 'the copy is in the folder');
      const held = await lib.readFile(listed[0].name);
      assert.ok(held.events.some((event: any) => event.title === 'של הצוות'), 'it holds the data as it was before');

      // Restoring it works like any restore.
      await admin('POST', `/api/backups/${encodeURIComponent(listed[0].name)}/restore`);
      assert.ok((await admin('GET', '/api/units')).some((candidate: any) => candidate.id === unit.id));
      assert.ok((await admin('GET', '/api/events')).some((event: any) => event.title === 'של הצוות'));
      const after = await copies(admin);
      assert.deepEqual(after.map((backup: any) => backup.label), ['המצב שלפני שחזור', 'לפני מחיקת מסגרת צוות א']);
    } finally {
      await lib.close();
    }
  });

  test('deleting a layer with its events keeps a copy first; only when it has events', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const layer = await admin('POST', '/api/layers', { name: 'גוף חיצוני', color: '#00aa00', kind: 'מופעים' });
      const bare = await admin('POST', '/api/layers', { name: 'שכבה ריקה', color: '#00aa00', kind: 'מופעים' });
      await admin('POST', '/api/events', sample({ title: 'של השכבה', unitId: '', layerId: layer.id }));
      await admin('DELETE', `/api/layers/${bare.id}?withEvents=1`);
      assert.deepEqual(await copies(admin), []);
      await admin('DELETE', `/api/layers/${layer.id}?withEvents=1`);
      assert.deepEqual((await copies(admin)).map((backup: any) => backup.label), ['לפני מחיקת שכבה גוף חיצוני']);
    } finally {
      await lib.close();
    }
  });

  test('a bulk delete keeps a copy first, labelled with the count; nothing to delete keeps none', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const ids = [];
      for (const title of ['א', 'ב', 'ג']) ids.push((await admin('POST', '/api/events', sample({ title }))).id);
      assert.equal((await admin('POST', '/api/events/delete-many', { ids: ['E-none'] })).deleted, 0);
      assert.deepEqual(await copies(admin), [], 'nothing deleted, no copy');
      assert.equal((await admin('POST', '/api/events/delete-many', { ids: ids.slice(0, 2) })).deleted, 2);
      assert.equal((await admin('POST', '/api/events/delete-many', { ids: [...ids, 'E-none'] })).deleted, 1);
      assert.deepEqual((await copies(admin)).map((backup: any) => backup.label), ['לפני מחיקה מרובה (מופע אחד)', 'לפני מחיקה מרובה (2 מופעים)']);
      // An editor may not bulk delete: refused, and no copy.
      await admin('POST', '/api/users', { username: 'editor', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const editor = lib.browser();
      await editor.login('editor');
      await assert.rejects(editor('POST', '/api/events/delete-many', { ids }), statusOf(403));
      assert.deepEqual(editor.copiesWritten, []);
    } finally {
      await lib.close();
    }
  });

  test('an Excel import keeps a copy only when it really adds something; a trial run never', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/events', sample({ title: 'קיים' }));
      const exported = await admin.backend.exportFile(new URLSearchParams());
      // The same file back: nothing changes.
      assert.equal((await admin.backend.importFile(exported, false)).applied, false);
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(exported);
      const sheet = workbook.getWorksheet('מופעים')!;
      const header = sheet.getRow(1);
      const at = (name: string) => (header.values as string[]).indexOf(name);
      const row = sheet.addRow([]);
      row.getCell(at('כותרת')).value = 'חדש מאקסל';
      row.getCell(at('תאריך התחלה')).value = '05/03/2027';
      row.getCell(at('מזהה מסגרת')).value = 'U-ROOT';
      row.getCell(at('תאריך סיום')).value = '05/03/2027';
      row.getCell(at('קטגוריה')).value = 'C-EVENT';
      const edited = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
      assert.equal((await admin.backend.importFile(edited, true)).added, 1);
      assert.deepEqual(await copies(admin), [], 'a trial run keeps no copy');
      assert.deepEqual(admin.copiesWritten, []);

      const report = await admin.backend.importFile(edited, false);
      assert.deepEqual([report.added, report.applied], [1, true]);
      const listed = await copies(admin);
      assert.deepEqual(listed.map((backup: any) => backup.label), ['לפני ייבוא מאקסל']);
      const held = await lib.readFile(listed[0].name);
      assert.ok(!held.events.some((event: any) => event.title === 'חדש מאקסל'), 'the copy is from before the import');
    } finally {
      await lib.close();
    }
  });

  test('"גיבוי עכשיו": an administrator keeps a manual copy; others may not', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/backups');
      const listed = await copies(admin);
      assert.deepEqual(listed.map((backup: any) => backup.label), ['גיבוי ידני']);
      assert.ok((await lib.files()).includes(listed[0].name));

      await admin('POST', '/api/users', { username: 'editor', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const editor = lib.browser();
      await editor.login('editor');
      await assert.rejects(editor('POST', '/api/backups'), statusOf(403));
      await assert.rejects(lib.browser()('POST', '/api/backups'), statusOf(401));
      await assert.rejects(lib.browser()('GET', '/api/backups'), statusOf(401));
      assert.equal((await copies(admin)).length, 1);
    } finally {
      await lib.close();
    }
  });

  test('a copy from before labels were kept is listed as "המצב שלפני שחזור"', async () => {
    const lib = await library();
    try {
      const settings = await lib.readFile(SETTINGS_FILE);
      settings.backups = [{ name: 'calendar-before-restore-old.txt', savedAt: '2026-01-01T10:00:00.000Z', beforeRestore: true }];
      await fs.writeFile(path.join(lib.dataDir, SETTINGS_FILE), JSON.stringify(settings));
      const fresh = lib.browser();
      await fresh.login('admin');
      assert.deepEqual((await copies(fresh)).map((backup: any) => backup.label), ['המצב שלפני שחזור']);
    } finally {
      await lib.close();
    }
  });
});

describe('the newest 20 copies are kept (SharePoint version)', () => {
  /** Puts `count` old copies in the folder and in the settings, the oldest first. */
  async function seed(lib: Lib, count: number) {
    const settings = await lib.readFile(SETTINGS_FILE);
    const old = Array.from({ length: count }, (_, index) => ({
      name: `calendar-copy-old-${String(index).padStart(2, '0')}.txt`,
      savedAt: new Date(Date.UTC(2026, 0, 1 + index)).toISOString(),
      beforeRestore: true,
      ...(index === 0 ? {} : { label: 'גיבוי ידני' }),
    }));
    for (const copy of old) await fs.writeFile(path.join(lib.dataDir, copy.name), '{}');
    settings.backups = old;
    await fs.writeFile(path.join(lib.dataDir, SETTINGS_FILE), JSON.stringify(settings));
    const fresh = lib.browser();
    await fresh.login('admin');
    return { fresh, old };
  }

  for (const rest of [true, false]) {
    test(`saving the 21st deletes the oldest (${rest ? 'REST: its file too' : 'without REST: its file stays in the folder'})`, async () => {
      const lib = await library(rest ? {} : { rest: false });
      try {
        const { fresh, old } = await seed(lib, KEPT_COPIES);
        assert.equal((await copies(fresh)).length, KEPT_COPIES);
        await fresh('POST', '/api/backups');
        const listed = await copies(fresh);
        assert.equal(listed.length, KEPT_COPIES);
        assert.ok(!listed.some((backup: any) => backup.name === old[0].name), 'the oldest left the list');
        assert.ok(listed.some((backup: any) => backup.name === old[1].name), 'the next one stays');
        assert.equal(listed[0].label, 'גיבוי ידני', 'the new one is first');
        const files = await lib.files();
        assert.equal(files.includes(old[0].name), !rest);
        assert.ok(files.includes(old[1].name));
      } finally {
        await lib.close();
      }
    });
  }

  test('copies kept before a restore count with the others', async () => {
    const lib = await library();
    try {
      const { fresh, old } = await seed(lib, KEPT_COPIES);
      // The seeded files hold no data: restore from a manual copy made now.
      await fresh('POST', '/api/backups');
      const manual = (await copies(fresh))[0];
      await fresh('POST', `/api/backups/${encodeURIComponent(manual.name)}/restore`);
      const listed = await copies(fresh);
      assert.equal(listed.length, KEPT_COPIES);
      assert.equal(listed[0].label, 'המצב שלפני שחזור');
      assert.ok(!listed.some((backup: any) => backup.name === old[0].name || backup.name === old[1].name), 'the two oldest left');
    } finally {
      await lib.close();
    }
  });
});

describe('a copy that cannot be saved stops the action (SharePoint version)', () => {
  const failCopies = (browser: Awaited<ReturnType<Lib['browser']>>, how: 'error' | 'network' | 'conflict') => {
    const { write } = browser.storage;
    browser.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
      if (COPY.test(name) || name.startsWith('calendar-before-restore-')) {
        if (how === 'conflict') return 'conflict';
        throw new StorageError('נכשל', how === 'error' ? 500 : 0, how === 'network');
      }
      return write.call(browser.storage, name, text, ifMatch ?? null);
    };
  };
  const failed = (error: any) => error.status === 503 && error.message === COPY_FAILED;

  for (const how of ['error', 'network', 'conflict'] as const) {
    test(`nothing changes, and the message says so (${how})`, async () => {
      const lib = await library();
      try {
        const { admin } = lib;
        const unit = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT', color: '#123456' });
        const layer = await admin('POST', '/api/layers', { name: 'שכבה', color: '#00aa00', kind: 'מופעים' });
        const ours = await admin('POST', '/api/events', sample({ title: 'של הצוות', unitId: unit.id }));
        await admin('POST', '/api/events', sample({ title: 'של השכבה', unitId: '', layerId: layer.id }));
        const backup = (await admin('GET', '/api/backups'))[0];
        const before = await lib.readFile(SETTINGS_FILE);
        const eventsBefore = (await admin('GET', '/api/events')).length;

        failCopies(admin, how);
        await assert.rejects(admin('DELETE', `/api/units/${unit.id}?withEvents=1`), failed);
        await assert.rejects(admin('DELETE', `/api/layers/${layer.id}?withEvents=1`), failed);
        await assert.rejects(admin('POST', '/api/events/delete-many', { ids: [ours.id] }), failed);
        await assert.rejects(admin('POST', '/api/backups'), failed);
        await assert.rejects(admin('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`), failed);

        const fresh = lib.browser();
        await fresh.login('admin');
        assert.equal((await fresh('GET', '/api/events')).length, eventsBefore);
        assert.ok((await fresh('GET', '/api/units')).some((candidate: any) => candidate.id === unit.id));
        assert.ok((await fresh('GET', '/api/layers')).some((candidate: any) => candidate.id === layer.id));
        assert.deepEqual((await lib.readFile(SETTINGS_FILE)).backups, before.backups);
        assert.deepEqual(await copies(fresh), []);
      } finally {
        await lib.close();
      }
    });
  }

  test('an import whose copy cannot be saved imports nothing', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/events', sample({ title: 'קיים' }));
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(await admin.backend.exportFile(new URLSearchParams()));
      const sheet = workbook.getWorksheet('מופעים')!;
      const at = (name: string) => (sheet.getRow(1).values as string[]).indexOf(name);
      const row = sheet.addRow([]);
      row.getCell(at('כותרת')).value = 'חדש מאקסל';
      row.getCell(at('תאריך התחלה')).value = '05/03/2027';
      row.getCell(at('מזהה מסגרת')).value = 'U-ROOT';
      row.getCell(at('קטגוריה')).value = 'C-EVENT';
      const edited = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
      failCopies(admin, 'error');
      await assert.rejects(admin.backend.importFile(edited, false), failed);
      assert.deepEqual((await lib.browser()('GET', '/api/events')).map((event: any) => event.title), ['קיים']);
    } finally {
      await lib.close();
    }
  });

  test('a copy written for a change that then fails is not left in the folder', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/events', sample({ title: 'קיים' }));
      const { write } = admin.storage;
      admin.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        if (name === SETTINGS_FILE) throw new StorageError('נכשל', 500, false);
        return write.call(admin.storage, name, text, ifMatch ?? null);
      };
      await assert.rejects(admin('POST', '/api/backups'), (error: any) => error.status === 500);
      admin.storage.write = write;
      assert.equal(admin.copiesWritten.length, 1, 'the copy was written');
      assert.ok(!(await lib.files()).some((name) => COPY.test(name)), 'and removed again');
      assert.deepEqual(await copies(admin), []);
    } finally {
      await lib.close();
    }
  });
});

describe('a save made again writes the copy once, and still makes the change (SharePoint version)', () => {
  test('an Excel import: the events it added are counted once and not added twice', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/events', sample({ title: 'קיים' }));
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(await admin.backend.exportFile(new URLSearchParams()));
      const sheet = workbook.getWorksheet('מופעים')!;
      const at = (name: string) => (sheet.getRow(1).values as string[]).indexOf(name);
      for (const [title, id] of [['בלי מזהה', ''], ['מזהה לא מוכר', 'E-FROM-ELSEWHERE']]) {
        const row = sheet.addRow([]);
        row.getCell(at('מזהה')).value = id;
        row.getCell(at('כותרת')).value = title;
        row.getCell(at('תאריך התחלה')).value = '05/03/2027';
        row.getCell(at('מזהה מסגרת')).value = 'U-ROOT';
        row.getCell(at('קטגוריה')).value = 'C-EVENT';
      }
      const edited = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
      const report = await withMissedCheck(admin as unknown as Browser, () => admin.backend.importFile(edited, false));
      assert.deepEqual([report.added, report.invalid.length, report.applied], [2, 1, true]);
      assert.equal(admin.copiesWritten.length, 1, 'the copy was written once');
      const fresh = lib.browser();
      await fresh.login('admin');
      const titles = (await fresh('GET', '/api/events')).map((event: any) => event.title).sort();
      assert.deepEqual(titles, ['בלי מזהה', 'מזהה לא מוכר', 'קיים'].sort());
    } finally {
      await lib.close();
    }
  });

  test('deleting a unit with its events', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const unit = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT', color: '#123456' });
      await admin('POST', '/api/events', sample({ title: 'של הצוות', unitId: unit.id }));
      await withMissedCheck(admin as unknown as Browser, () => admin('DELETE', `/api/units/${unit.id}?withEvents=1`));
      assert.equal(admin.copiesWritten.length, 1, 'the copy was written once');
      const listed = await copies(admin);
      assert.equal(listed.length, 1);
      assert.ok(!(await admin('GET', '/api/units')).some((candidate: any) => candidate.id === unit.id));
      const held = await lib.readFile(listed[0].name);
      assert.ok(held.events.some((event: any) => event.title === 'של הצוות'), 'the copy is still the data from before');
    } finally {
      await lib.close();
    }
  });

  test('a restore cut short after its events file was overwritten by someone else: made again in full, one copy', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/backups');
      const manual = (await copies(admin))[0];
      await admin('POST', '/api/events', sample({ title: 'אחרי הגיבוי' }));
      // Right after the restore writes the events file, another browser's save puts back what was
      // there: the settings (with the copy recorded) go through, the events do not - so the save is
      // made again on data where the copy is already recorded.
      const other = new FolderStorage(lib.folderUrl);
      const eventsFile = 'calendar-events-U-ROOT.txt';
      const was = (await other.read(eventsFile))!.text;
      const { write } = admin.storage;
      let overwritten = false;
      admin.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
        const result = await write.call(admin.storage, name, text, ifMatch ?? null);
        if (name === eventsFile && !overwritten) {
          overwritten = true;
          await other.write(eventsFile, was);
        }
        return result;
      };
      await admin('POST', `/api/backups/${encodeURIComponent(manual.name)}/restore`);
      assert.ok(overwritten);
      assert.equal(admin.copiesWritten.filter((name) => name.startsWith('calendar-before-restore-')).length, 1, 'the copy was written once');
      const fresh = lib.browser();
      await fresh.login('admin');
      assert.deepEqual(await fresh('GET', '/api/events'), [], 'the restore went through in full');
      assert.deepEqual((await copies(fresh)).map((backup: any) => backup.label), ['המצב שלפני שחזור', 'גיבוי ידני']);
      const held = await lib.readFile((await copies(fresh))[0].name);
      assert.ok(held.events.some((event: any) => event.title === 'אחרי הגיבוי'), 'the copy is the data from before the restore');
    } finally {
      await lib.close();
    }
  });
});
