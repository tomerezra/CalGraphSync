// SharePoint version only: the change log kept 90 days, the daily backup told by
// its file (not recorded in the settings), full names instead of usernames, and "new since your
// last visit" in the recent-changes list.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { describe, mock, test } from 'node:test';
import { Backend, namesOf, splitApproval } from '../client/src/files/backend.ts';
import { Database, dailyBackupName, emptyData, LAYERS_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import { EDITOR } from '../client/src/files/rules.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { filterPeople, filterPerson, keptPerson } from '../client/src/changePeople.ts';
import { advancedMarker, countNewChanges, effectiveMarker, isNewChange, markerToStore, readMarker, writeMarker } from '../client/src/newChanges.ts';
import { CHANGE_RANGES, changesWithin, rangeTitle, RECENT_DAYS, RECENT_LIMIT, recentWeek } from '../client/src/recentRange.ts';
import type { Change } from '../client/src/types.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';

const PASSWORD = 'test-password-1';
const DAY = 24 * 60 * 60 * 1000;

/** A local date as YYYY-MM-DD, `back` days before today (as the site names its daily backups). */
function localDay(back = 0) {
  const now = new Date();
  const date = new Date(now.getFullYear(), now.getMonth(), now.getDate() - back);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

async function library(options: Record<string, unknown> = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-changes-backups-'));
  const server = createFakeSharePoint({ dataDir, options });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const folderUrl = `http://127.0.0.1:${(server.address() as any).port}${encodeURI(FOLDER)}`;
  /** Every save request any browser made, as "METHOD address". */
  const saves: string[] = [];
  /** Every request any browser made, as "METHOD address". */
  const requests: string[] = [];

  /**
   * `fail`: requests it picks fail - with a server error, or (when it says 'network') with no
   * answer at all - to try what happens when SharePoint cannot be asked.
   */
  function browser({ fail }: { fail?: (method: string, url: string) => false | 'error' | 'network' } = {}) {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const spy: typeof fetch = (input, init) => {
      const method = init?.method ?? 'GET';
      const address = decodeURIComponent(String(input));
      requests.push(`${method} ${address}`);
      if (method === 'PUT' || (method === 'POST' && !address.endsWith('/contextinfo'))) saves.push(`${method} ${address}`);
      const failure = fail?.(method, address);
      if (failure === 'network') return Promise.reject(new TypeError('fetch failed'));
      if (failure === 'error') return Promise.resolve(new Response('Internal Server Error', { status: 500 }));
      return fetch(input, init);
    };
    const storage = new FolderStorage(folderUrl, spy);
    const backend = new Backend(new Database(storage), session, 4, true);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, { storage, login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }) });
  }

  const storage = new FolderStorage(folderUrl);
  const readFile = async (name: string) => {
    const file = await storage.read(name);
    return file ? JSON.parse(file.text) : null;
  };
  const writeFile = (name: string, content: unknown) => storage.write(name, JSON.stringify(content));
  const admin = browser();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });

  return {
    dataDir, browser, admin, readFile, writeFile, saves, requests,
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

const sample = (overrides = {}) => ({
  title: 'כנס', startDate: '2026-11-03', endDate: '2026-11-03', unitId: 'U-ROOT', categoryId: 'C-EVENT', ...overrides,
});
const settingsSaves = (saves: string[]) => saves.filter((line) => line.includes(SETTINGS_FILE));

// ---------- 1. the change log is kept 90 days ----------

describe('the change log is kept 90 days, and trimmed only in files saved anyway (SharePoint version)', () => {
  test('a saved file drops entries older than 90 days; a file not saved keeps them', async () => {
    const lib = await library();
    try {
      const layer = await lib.admin('POST', '/api/layers', { name: 'גוף חיצוני', color: '#123456', kind: 'מופעים' });
      const ours = await lib.admin('POST', '/api/events', sample({ title: 'שלנו' }));
      const theirs = await lib.admin('POST', '/api/events', sample({ title: 'שלהם', unitId: '', layerId: layer.id }));
      const rootFile = 'calendar-events-U-ROOT.txt';
      const entry = (event: any, ageDays: number, title: string) => ({
        time: new Date(Date.now() - ageDays * DAY).toISOString(), user: 'admin', userName: 'מנהל', action: 'עדכון', eventId: event.id,
        title, unitId: event.unitId, layerId: event.layerId, startDate: event.startDate, endDate: event.endDate, changed: [], previousDates: null,
      });
      for (const [name, event] of [[rootFile, ours], [LAYERS_FILE, theirs]] as const) {
        const file = await lib.readFile(name);
        file.changes = [entry(event, 100, 'ישן'), entry(event, 89, 'בתוך 90 יום'), ...file.changes];
        await lib.writeFile(name, file);
      }

      // A change to the organisation's event saves its file only.
      await lib.admin('PUT', `/api/events/${ours.id}`, { ...ours, title: 'שלנו, מעודכן' });
      const titles = async (name: string) => (await lib.readFile(name)).changes.map((change: any) => change.title);
      assert.ok(!(await titles(rootFile)).includes('ישן'), 'older than 90 days: dropped from the file saved');
      assert.ok((await titles(rootFile)).includes('בתוך 90 יום'), 'within 90 days: kept');
      assert.ok((await titles(LAYERS_FILE)).includes('ישן'), 'a file nobody saved is not rewritten just to drop old entries');

      // Once the layers file is saved too, it drops them as well.
      await lib.admin('PUT', `/api/events/${theirs.id}`, { ...theirs, title: 'שלהם, מעודכן' });
      assert.ok(!(await titles(LAYERS_FILE)).includes('ישן'));
      assert.ok((await titles(LAYERS_FILE)).includes('בתוך 90 יום'));
    } finally {
      await lib.close();
    }
  });
});

// ---------- 3. the daily backup ----------

describe('the daily backup is told by its file, not recorded in the settings (SharePoint version)', () => {
  for (const rest of [true, false]) {
    test(`the first save of the day writes the backup but not the settings file (${rest ? 'REST' : 'without REST'})`, async () => {
      const lib = await library(rest ? {} : { rest: false });
      try {
        lib.saves.length = 0;
        await lib.admin('POST', '/api/events', sample({ title: 'ראשון היום' }));
        const name = dailyBackupName(localDay());
        assert.ok((await fs.readdir(lib.dataDir)).includes(name), "the day's backup is in the folder");
        assert.deepEqual(settingsSaves(lib.saves), [], 'the settings file was not written');
        assert.ok(!(await lib.readFile(SETTINGS_FILE)).backups.some((backup: any) => backup.name === name), 'nor recorded there');
        assert.equal((await lib.readFile(name)).events.length, 0, 'the data as it was before the save');

        // Another browser's first save of the day finds the backup there, and leaves it as it was.
        const other = lib.browser();
        await other.login('admin');
        lib.saves.length = 0;
        await other('POST', '/api/events', sample({ title: 'שני היום' }));
        assert.ok(!lib.saves.some((line) => line.includes(name)), 'the backup was not written again');
        assert.equal((await lib.readFile(name)).events.length, 0);

        // The administrator sees it, and can restore it.
        const listed = await lib.admin('GET', '/api/backups');
        assert.deepEqual(listed.map((backup: any) => backup.name), [name]);
        assert.equal(listed[0].beforeRestore, false);
        assert.ok(listed[0].size > 0);
        assert.ok(!Number.isNaN(Date.parse(listed[0].savedAt)));
        await lib.admin('POST', `/api/backups/${encodeURIComponent(name)}/restore`);
        assert.deepEqual(await lib.admin('GET', '/api/events'), []);
        // The copy kept before the restore is still recorded in the settings, as before.
        const after = await lib.admin('GET', '/api/backups');
        assert.equal(after.length, 2);
        assert.ok(after.some((backup: any) => backup.beforeRestore));
      } finally {
        await lib.close();
      }
    });
  }

  /** A daily backup put straight into the folder, saved by SharePoint `savedDaysAgo` days ago. */
  async function putBackup(lib: Awaited<ReturnType<typeof library>>, name: string, savedDaysAgo: number) {
    await fs.writeFile(path.join(lib.dataDir, name), JSON.stringify({ ...emptyData(), events: [] }));
    const time = new Date(Date.now() - savedDaysAgo * DAY);
    await fs.utimes(path.join(lib.dataDir, name), time, time);
  }

  test('the backup list comes from the folder, with the time and size of each file', async () => {
    const lib = await library();
    try {
      const recent = dailyBackupName(localDay(3));
      const old = dailyBackupName(localDay(45));
      await putBackup(lib, recent, 3);
      await putBackup(lib, old, 45);
      // A daily backup recorded in the settings by an earlier version, whose file is gone, is not offered.
      const settings = await lib.readFile(SETTINGS_FILE);
      const gone = dailyBackupName(localDay(5));
      settings.backups = [
        { name: gone, savedAt: new Date(Date.now() - 5 * DAY).toISOString(), beforeRestore: false },
        { name: 'calendar-before-restore-x.txt', savedAt: new Date(Date.now() - 6 * DAY).toISOString(), beforeRestore: true },
      ];
      await lib.writeFile(SETTINGS_FILE, settings);

      const fresh = lib.browser();
      await fresh.login('admin');
      // The login saved its time (see recordLogin in auth.ts), and with it the day's backup.
      const all = await fresh('GET', '/api/backups');
      assert.equal(all[0].name, dailyBackupName(localDay()));
      const listed = all.slice(1);
      assert.deepEqual(listed.map((backup: any) => backup.name), [recent, 'calendar-before-restore-x.txt', old], 'newest first');
      assert.equal(listed[0].savedAt, new Date(Date.parse(listed[0].savedAt)).toISOString());
      assert.ok(Math.abs(Date.parse(listed[0].savedAt) - (Date.now() - 3 * DAY)) < 5000, 'the time the file was saved');
      assert.equal(listed[0].size, (await fs.stat(path.join(lib.dataDir, recent))).size);
      await assert.rejects(fresh('POST', `/api/backups/${encodeURIComponent(gone)}/restore`), (error: any) => error.status === 404);
      await assert.rejects(fresh('POST', '/api/backups/calendar-events-U-ROOT.txt/restore'), (error: any) => error.status === 404);

      // Saving the settings anyway drops the daily entries recorded by earlier versions, and keeps the before-restore ones.
      await fresh('PUT', '/api/settings', { siteName: 'לוח' });
      assert.deepEqual((await lib.readFile(SETTINGS_FILE)).backups.map((backup: any) => backup.name), ['calendar-before-restore-x.txt']);
    } finally {
      await lib.close();
    }
  });

  test('old daily backups go only past the newest 30, and only when SharePoint saved them more than 30 days ago', async () => {
    const lib = await library();
    try {
      for (let back = 1; back <= 29; back++) await putBackup(lib, dailyBackupName(localDay(back)), back);
      const [d30, d31, d32] = [30, 31, 32].map((back) => dailyBackupName(localDay(back)));
      await putBackup(lib, d30, 40);
      await putBackup(lib, d31, 40);
      // Past the newest 30 by its name, but saved recently (by a computer whose clock was behind): kept.
      await putBackup(lib, d32, 1);
      await lib.admin('POST', '/api/events', sample());
      const files = await fs.readdir(lib.dataDir);
      assert.ok(files.includes(dailyBackupName(localDay())));
      for (let back = 1; back <= 29; back++) assert.ok(files.includes(dailyBackupName(localDay(back))));
      assert.ok(!files.includes(d30) && !files.includes(d31), 'past the newest 30 and saved long ago: deleted');
      assert.ok(files.includes(d32));
    } finally {
      await lib.close();
    }
  });

  test('a browser whose clock is far ahead deletes none of the real backups', async () => {
    const lib = await library();
    try {
      for (let back = 0; back <= 29; back++) await putBackup(lib, dailyBackupName(localDay(back)), back);
      const ahead = 90 * DAY;
      mock.timers.enable({ apis: ['Date'], now: Date.now() + ahead });
      try {
        const fast = lib.browser();
        await fast.login('admin');
        await fast('POST', '/api/events', sample());
      } finally {
        mock.timers.reset();
      }
      const files = await fs.readdir(lib.dataDir);
      for (let back = 0; back <= 29; back++) assert.ok(files.includes(dailyBackupName(localDay(back))), `day -${back} kept`);
      assert.equal(files.filter((name) => name.startsWith('calendar-backup-')).length, 31, "plus the fast browser's own");
    } finally {
      await lib.close();
    }
  });

  for (const rest of [true, false]) {
    for (const failure of ['error', 'network'] as const) {
      test(`when it cannot be told whether today's backup is there, it is not written, and the next save looks again (${rest ? 'REST' : 'without REST'}, ${failure})`, async () => {
        const lib = await library(rest ? {} : { rest: false });
        try {
          const name = dailyBackupName(localDay());
          let failing = true;
          const asksAboutBackup = (method: string, url: string) => (method === 'GET' || method === 'HEAD') && url.includes('calendar-backup-') && !url.includes('$value');
          const fail = (method: string, url: string) => (failing && asksAboutBackup(method, url) ? failure : false) as false | 'error' | 'network';

          // Today's backup is there: a failed look must not overwrite it.
          await fs.writeFile(path.join(lib.dataDir, name), JSON.stringify({ ...emptyData(), events: [], note: 'מהבוקר' }));
          const editor = lib.browser({ fail });
          await editor.login('admin');
          await editor('POST', '/api/events', sample({ title: 'אחד' }));
          assert.equal((await lib.readFile(name)).note, 'מהבוקר', 'not overwritten');
          assert.ok(!lib.saves.some((line) => line.includes(name)));

          // Not there: still not written while it cannot be told...
          await fs.rm(path.join(lib.dataDir, name));
          const other = lib.browser({ fail });
          await other.login('admin');
          await other('POST', '/api/events', sample({ title: 'שניים' }));
          assert.ok(!(await fs.readdir(lib.dataDir)).includes(name));
          // ...and written by the same browser's next save, once it can.
          failing = false;
          await other('POST', '/api/events', sample({ title: 'שלושה' }));
          assert.ok((await fs.readdir(lib.dataDir)).includes(name));
          assert.equal((await lib.readFile(name)).events.length, 2, 'the data as it was before that save');
        } finally {
          await lib.close();
        }
      });
    }
  }

  test('without REST, the list asks about the last 30 days by name (quietly), a restore about its one file, and nothing is deleted', async () => {
    const lib = await library({ rest: false });
    try {
      const recent = dailyBackupName(localDay(3));
      const tooOld = dailyBackupName(localDay(30));
      await putBackup(lib, recent, 3);
      await putBackup(lib, tooOld, 40);
      await lib.admin('POST', '/api/events', sample());
      const fresh = lib.browser();
      await fresh.login('admin');
      const listed = await fresh('GET', '/api/backups');
      assert.deepEqual(listed.map((backup: any) => backup.name), [dailyBackupName(localDay()), recent]);
      assert.ok(listed.every((backup: any) => !Number.isNaN(Date.parse(backup.savedAt))));
      assert.ok((await fs.readdir(lib.dataDir)).includes(tooOld), 'files cannot be deleted without REST');
      // The diagnostics log: no line for each day without a backup, one line summing them up.
      assert.ok(!fresh.storage.log.some((line) => line.includes('calendar-backup-') && line.includes('-> 404')));
      assert.ok(fresh.storage.log.some((line) => line.includes('2 of 30 found')));

      lib.requests.length = 0;
      await fresh('POST', `/api/backups/${encodeURIComponent(recent)}/restore`);
      // (Besides today's backup, which this browser's first save of the day looks for.)
      const today = dailyBackupName(localDay());
      const asked = lib.requests.filter((line) => line.startsWith('HEAD') && line.includes('calendar-backup-') && !line.includes(today));
      assert.deepEqual(asked.map((line) => line.includes(recent)), [true], 'only the file being restored is asked about');
    } finally {
      await lib.close();
    }
  });

  test('a folder listed in pages is read in full', async () => {
    const lib = await library({ pageSize: 2 });
    try {
      for (let back = 1; back <= 5; back++) await putBackup(lib, dailyBackupName(localDay(back)), back);
      await lib.admin('POST', '/api/events', sample());
      const fresh = lib.browser();
      await fresh.login('admin');
      const files = await fresh.storage.list();
      assert.deepEqual(files!.map((file) => file.name).sort(), (await fs.readdir(lib.dataDir)).sort());
      assert.equal((await fresh('GET', '/api/backups')).length, 6);
    } finally {
      await lib.close();
    }
  });
});

// ---------- 9. full names ----------

describe('full names instead of usernames (SharePoint version)', () => {
  test('the current full name; for a deleted user, the name in the change log; then the username', () => {
    const data = emptyData();
    data.users = [{ id: 'u1', username: 'dana', fullName: 'דנה לוי', role: EDITOR, unitId: 'U-ROOT', active: true, passwordHash: 'x' }];
    const change = (user: string, userName: string | undefined, time: string) =>
      ({ time, user, userName, action: 'עדכון', eventId: 'E1', title: 't', unitId: 'U-ROOT', layerId: '', startDate: '', endDate: '', changed: [], previousDates: null, exists: true }) as Change;
    data.changes = [change('dana', 'דנה כהן', '2026-01-01'), change('gone', 'יוסי ישן', '2026-01-01'), change('gone', 'יוסי חדש', '2026-02-01'), change('old', undefined, '2026-01-01')];
    const nameOf = namesOf(data);
    assert.equal(nameOf('dana'), 'דנה לוי', 'the current name, not the one in the log');
    assert.equal(nameOf('gone'), 'יוסי חדש', 'a deleted user: the latest name in the log');
    assert.equal(nameOf('old'), 'old', 'no name anywhere: the username');
    assert.equal(nameOf('nobody'), 'nobody');
  });

  test('events and requests as read carry the full name, which follows renames and outlives the user', async () => {
    const lib = await library();
    try {
      const unit = await lib.admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT', color: '#cf222e' });
      const dana = await lib.admin('POST', '/api/users', { username: 'dana', fullName: 'דנה לוי', password: PASSWORD, role: EDITOR, unitId: unit.id });
      const editor = lib.browser();
      await editor.login('dana');
      const event = await editor('POST', '/api/events', sample({ unitId: unit.id }));
      const read = async () => (await lib.admin('GET', `/api/events/${event.id}`)).updatedByName;
      assert.equal(await read(), 'דנה לוי');
      assert.equal((await lib.admin('GET', '/api/events')).find((e: any) => e.id === event.id).updatedByName, 'דנה לוי');
      // Never saved with the event.
      assert.ok((await lib.readFile('calendar-events-U-ROOT.txt')).events.every((e: any) => !('updatedByName' in e)));

      await lib.admin('PUT', `/api/users/${dana.id}`, { ...dana, fullName: 'דנה כהן', password: '' });
      assert.equal(await read(), 'דנה כהן', 'the current name');
      await lib.admin('DELETE', `/api/users/${dana.id}`);
      // (A rename is written into the change log too, so the log keeps the latest name.)
      assert.equal(await read(), 'דנה כהן', 'deleted: the name kept in the change log');

      // Who decided a request.
      await lib.admin('POST', '/api/users', { username: 'yossi', fullName: 'יוסי', password: PASSWORD, role: EDITOR, unitId: unit.id });
      const yossi = lib.browser();
      await yossi.login('yossi');
      const locked = await lib.admin('POST', '/api/events', sample({ title: 'כנס נעול', unitId: unit.id, locked: true }));
      const request = await yossi('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'אחר' } });
      await lib.admin('POST', `/api/requests/${request.id}/approve`);
      const [decided] = await yossi('GET', '/api/requests');
      assert.equal(decided.decidedBy, 'admin');
      assert.equal(decided.decidedByName, 'מנהל');
    } finally {
      await lib.close();
    }
  });
});

// ---------- who approved a request, in the change log ----------

describe('a change made by approving a request: the approver is its user (SharePoint version)', () => {
  test('the approver and who asked are kept apart, by full name; the approver\'s own approval is not new for them', async () => {
    const lib = await library();
    try {
      const unit = await lib.admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT', color: '#cf222e' });
      const yossi = await lib.admin('POST', '/api/users', { username: 'yossi', fullName: 'יוסי לוי', password: PASSWORD, role: EDITOR, unitId: unit.id });
      const editor = lib.browser();
      await editor.login('yossi');
      const locked = await lib.admin('POST', '/api/events', sample({ unitId: unit.id, locked: true }));
      const request = await editor('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'אחר' } });
      await lib.admin('POST', `/api/requests/${request.id}/approve`);

      const [entry] = await lib.admin('GET', '/api/changes');
      assert.equal(entry.user, 'admin');
      assert.equal(entry.userName, 'מנהל');
      assert.equal(entry.approvedFor, 'yossi');
      assert.equal(entry.approvedForName, 'יוסי לוי');
      // The "by user" filter lists it under the editor who asked, by full name - not under the approver.
      assert.deepEqual(filterPerson(entry), { username: 'yossi', name: 'יוסי לוי' });
      const listedUnder = filterPeople(await lib.admin('GET', '/api/changes'));
      assert.deepEqual(listedUnder.find(([username]) => username === 'yossi'), ['yossi', 'יוסי לוי']);
      // Own for the approver; new for anyone else.
      assert.equal(isNewChange(entry, null, 'admin'), false);
      assert.equal(isNewChange(entry, null, 'yossi'), true);

      // Renaming who asked follows into the entry.
      await lib.admin('PUT', `/api/users/${yossi.id}`, { ...yossi, username: 'yossi2', fullName: 'יוסי כהן', password: '' });
      const [renamed] = await lib.admin('GET', '/api/changes');
      assert.equal(renamed.approvedFor, 'yossi2');
      assert.equal(renamed.approvedForName, 'יוסי כהן');
    } finally {
      await lib.close();
    }
  });

  test('entries written before, as "approver (אישור בקשה של asker)", are read the same way', async () => {
    const old = {
      time: '2026-10-20T08:00:00.000Z', user: 'boss (אישור בקשה של yossi)', userName: '', action: 'עדכון', eventId: 'E1', title: 't',
      unitId: 'U-ROOT', layerId: '', startDate: '', endDate: '', changed: [], previousDates: null, exists: true,
    } as Change;
    const split = splitApproval(old);
    assert.equal(split.user, 'boss');
    assert.equal(split.approvedFor, 'yossi');
    assert.equal(isNewChange(split, null, 'boss'), false, 'own for the approver');
    // The "by user" filter lists it under the editor who asked, not the approver.
    assert.equal(filterPerson(split).username, 'yossi');
    const plain = { ...old, user: 'dana' };
    assert.equal(splitApproval(plain), plain, 'other entries as they are');

    // Through the API: shown with today's full names.
    const lib = await library();
    try {
      await lib.admin('POST', '/api/users', { username: 'yossi', fullName: 'יוסי לוי', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const event = await lib.admin('POST', '/api/events', sample());
      const name = 'calendar-events-U-ROOT.txt';
      const file = await lib.readFile(name);
      file.changes.push({ ...old, user: 'admin (אישור בקשה של yossi)', eventId: event.id, time: new Date().toISOString() });
      await lib.writeFile(name, file);
      // A new visitor reads afresh (the administrator's page may reuse what it read a moment ago).
      const fresh = lib.browser();
      await fresh.login('admin');
      const [entry] = await fresh('GET', '/api/changes');
      assert.equal(entry.user, 'admin');
      assert.equal(entry.userName, 'מנהל');
      assert.equal(entry.approvedFor, 'yossi');
      assert.equal(entry.approvedForName, 'יוסי לוי');
    } finally {
      await lib.close();
    }
  });
});

// ---------- 10. new since the last visit ----------

describe('"new since your last visit" in the recent-changes list', () => {
  const change = (user: string, time: string, action = 'עדכון') =>
    ({ time, user, action, eventId: 'E1', title: 't', unitId: 'U-ROOT', layerId: '', startDate: '', endDate: '', changed: [], previousDates: null, exists: true }) as Change;
  // Newest first, as the list comes.
  const changes = [
    change('dana', '2026-10-22T10:00:00.000Z', 'מחיקה'),
    change('me', '2026-10-22T09:00:00.000Z'),
    change('yossi', '2026-10-21T08:00:00.000Z', 'שחזור'),
    change('dana', '2026-10-20T08:00:00.000Z', 'יצירה'),
  ];

  test('first time on this computer: everything listed (the last 7 days) counts, except one\'s own', () => {
    assert.equal(countNewChanges(changes, null, 'me'), 3);
    assert.equal(isNewChange(changes[1], null, 'me'), false);
  });

  test('after the marker only, every action alike, never one\'s own', () => {
    assert.equal(countNewChanges(changes, '2026-10-21T08:00:00.000Z', 'me'), 1);
    assert.equal(countNewChanges(changes, '2026-10-20T12:00:00.000Z', 'me'), 2);
    assert.equal(countNewChanges(changes, '2026-10-22T10:00:00.000Z', 'me'), 0);
    assert.equal(isNewChange(changes[0], '2026-10-21T08:00:00.000Z', 'me'), true);
  });

  test('the marker moves to the newest change seen (its time, not the clock), and never back', () => {
    assert.equal(advancedMarker(changes, null), '2026-10-22T10:00:00.000Z');
    assert.equal(advancedMarker(changes, '2026-10-23T00:00:00.000Z'), '2026-10-23T00:00:00.000Z');
    assert.equal(advancedMarker([], null), null);
    assert.equal(countNewChanges(changes, advancedMarker(changes, null), 'me'), 0, 'nothing new right after opening the list');
  });

  test('what is stored: never later than this computer\'s clock, never earlier than what is stored already', () => {
    const now = '2026-10-22T12:00:00.000Z';
    assert.equal(markerToStore(changes, null, now), '2026-10-22T10:00:00.000Z');
    // Another tab stored a later marker meanwhile: nothing older is written over it.
    assert.equal(markerToStore(changes, '2026-10-22T11:00:00.000Z', now), null);
    // A change saved from a computer whose clock is ahead does not push the marker past now...
    const ahead = [change('dana', '2026-10-25T00:00:00.000Z'), ...changes];
    assert.equal(markerToStore(ahead, null, now), now);
    // ...nor does a marker stored that way hide what comes after now.
    assert.equal(effectiveMarker('2026-10-25T00:00:00.000Z', now), now);
    assert.equal(effectiveMarker('2026-10-21T00:00:00.000Z', now), '2026-10-21T00:00:00.000Z');
    assert.equal(effectiveMarker(null, now), null);
    assert.equal(countNewChanges([change('dana', '2026-10-22T12:30:00.000Z')], effectiveMarker('2026-10-25T00:00:00.000Z', now), 'me'), 1);
  });

  test('the marker is kept per user id, and blocked storage does no harm', () => {
    const memory = new Map<string, string>();
    const store = () => ({ getItem: (key: string) => memory.get(key) ?? null, setItem: (key: string, value: string) => void memory.set(key, value) });
    assert.equal(readMarker('USR-1', store), null);
    writeMarker('USR-1', '2026-10-22T10:00:00.000Z', store);
    assert.equal(readMarker('USR-1', store), '2026-10-22T10:00:00.000Z');
    assert.equal(readMarker('USR-2', store), null, 'another user on the same computer has their own');
    const blocked = () => {
      throw new Error('SecurityError');
    };
    assert.equal(readMarker('USR-1', blocked), null);
    assert.doesNotThrow(() => writeMarker('USR-1', 'x', blocked));
  });
});

// ---------- 11. recent changes over a chosen range ----------

describe('recent changes: the window looks back as chosen, the button counts the last week (SharePoint version)', () => {
  test('the list holds every change kept (90 days), newest first', async () => {
    const lib = await library();
    try {
      const event = await lib.admin('POST', '/api/events', sample({ title: 'כנס' }));
      const rootFile = 'calendar-events-U-ROOT.txt';
      const entry = (ageDays: number) => ({
        time: new Date(Date.now() - ageDays * DAY).toISOString(), user: 'dana', userName: 'דנה', action: 'עדכון', eventId: event.id,
        title: `לפני ${ageDays}`, unitId: event.unitId, layerId: '', startDate: event.startDate, endDate: event.endDate, changed: [], previousDates: null,
      });
      const file = await lib.readFile(rootFile);
      // Oldest first, as the log is kept.
      file.changes = [entry(100), entry(89), entry(45), entry(20), entry(5), entry(2), entry(0.5), ...file.changes];
      await lib.writeFile(rootFile, file);

      const listed: Change[] = await lib.browser()('GET', '/api/changes');
      const titles = listed.map((change) => change.title);
      assert.deepEqual(titles.filter((title) => title.startsWith('לפני')), ['לפני 0.5', 'לפני 2', 'לפני 5', 'לפני 20', 'לפני 45', 'לפני 89']);
      assert.ok(!titles.includes('לפני 100'), 'older than the 90 days kept: not listed even while still in a file');

      const shownFor = (days: number) => changesWithin(listed, days).map((change) => change.title).filter((title) => title.startsWith('לפני'));
      assert.deepEqual(shownFor(1), ['לפני 0.5'], 'יום: the last 24 hours');
      assert.deepEqual(shownFor(3), ['לפני 0.5', 'לפני 2']);
      assert.deepEqual(shownFor(7), ['לפני 0.5', 'לפני 2', 'לפני 5']);
      assert.deepEqual(shownFor(30), ['לפני 0.5', 'לפני 2', 'לפני 5', 'לפני 20']);
      assert.deepEqual(shownFor(90), ['לפני 0.5', 'לפני 2', 'לפני 5', 'לפני 20', 'לפני 45', 'לפני 89']);

      // The button and "new since your last visit" stay on the last week.
      const week = recentWeek(listed);
      assert.ok(week.every((change) => Date.now() - Date.parse(change.time) < RECENT_DAYS * DAY));
      assert.equal(countNewChanges(week, null, 'admin'), 3, 'the three changes of the last week by someone else; older ones do not count');
      assert.equal(countNewChanges(listed, null, 'admin'), 6, '(the whole list would have counted 6)');
      assert.equal(markerToStore(week, null), week[0].time);
    } finally {
      await lib.close();
    }
  });

  test('the ranges offered, the default week and the title', () => {
    assert.deepEqual(CHANGE_RANGES.map((range) => range.label), ['יום', '3 ימים', 'שבוע', 'חודש', '90 ימים']);
    assert.deepEqual(CHANGE_RANGES.map((range) => range.days), [1, 3, 7, 30, 90]);
    assert.equal(RECENT_DAYS, 7);
    assert.equal(rangeTitle(1), 'שינויים ב-24 השעות האחרונות');
    assert.equal(rangeTitle(7), 'שינויים ב-7 הימים האחרונים', 'the week keeps today\'s title');
    assert.equal(rangeTitle(90), 'שינויים ב-90 הימים האחרונים');
  });

  test('the button counts at most 200 of the last week, as before', () => {
    const now = Date.parse('2026-11-09T12:00:00.000Z');
    const many = Array.from({ length: 250 }, (_, index) => ({ time: new Date(now - (index + 1) * 60_000).toISOString() }));
    const old = { time: new Date(now - 8 * DAY).toISOString() };
    assert.equal(recentWeek([...many, old], now).length, RECENT_LIMIT);
    assert.equal(changesWithin([...many, old], 30, now).length, 251, 'the window itself is not cut to 200');
  });

  test('a new range keeps the "מי ביצע" choice only while that person still has changes in it', () => {
    const now = Date.parse('2026-11-09T12:00:00.000Z');
    const change = (ageDays: number, extra: Partial<Change>) => ({
      time: new Date(now - ageDays * DAY).toISOString(), user: 'dana', userName: 'דנה', action: 'עדכון', eventId: 'E1', title: 'כנס',
      unitId: 'U-ROOT', layerId: '', startDate: '2026-11-20', endDate: '2026-11-20', changed: [], previousDates: null, exists: true, ...extra,
    }) as Change;
    const all = [
      change(0.5, { user: 'dana', userName: 'דנה' }),
      change(20, { user: 'yossi', userName: 'יוסי' }),
      change(40, { user: 'admin', userName: 'מנהל', approvedFor: 'rina', approvedForName: 'רינה' }),
    ];
    // Yossi picked on "חודש", then "שבוע": he has no change in the week, so the choice is cleared.
    assert.equal(keptPerson('yossi', changesWithin(all, 30, now)), 'yossi');
    assert.equal(keptPerson('yossi', changesWithin(all, 7, now)), '');
    // Dana still has a change in the shorter range: kept.
    assert.equal(keptPerson('dana', changesWithin(all, 1, now)), 'dana');
    // An approved request counts under the editor who asked, as in the filter.
    assert.equal(keptPerson('rina', changesWithin(all, 90, now)), 'rina');
    assert.equal(keptPerson('rina', changesWithin(all, 30, now)), '');
    assert.equal(keptPerson('admin', changesWithin(all, 90, now)), '', 'the approver is not in the filter list');
    // No choice stays no choice.
    assert.equal(keptPerson('', changesWithin(all, 90, now)), '');
  });
});
