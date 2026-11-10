// SharePoint version only: a damaged events file (not JSON, or the wrong shape) - while the settings
// file reads fine - does not stop the site. It loads without that file, everyone is told whose
// events could not be read, saving into that branch is refused (in the background too, while the
// form is still open), administrators' changes that must reach every events file are refused, and
// nothing writes to the file but a full restore from a backup. A damaged settings file still stops
// the site, and a network failure is still "no connection". No daily backup is kept that day, and
// a safety copy says what it lacks. Once the file reads again, everything is back by itself.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import path from 'node:path';
import { describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { dailyBackupName, Database, LAYERS_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import {
  DAMAGED_ACTION, DAMAGED_ACTION_EDITOR, DAMAGED_NOTICE, DAMAGED_SAVE, DamagedSaveError, EDITOR, filePhrase, REPAIR_TITLE, isEditConflict, PARTIAL_COPY, restoreDamagedNote,
} from '../client/src/files/rules.ts';
import { namesOfFile } from '../client/src/files/dataFiles.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { HOLIDAYS, LAYER_EVENTS } from '../client/src/types.ts';
import { folderSite, PASSWORD } from './sites.ts';

const ROOT_FILE = 'calendar-events-U-ROOT.txt';
const day = { startDate: '2027-03-01', endDate: '2027-03-01', categoryId: 'C-EVENT' };

const today = () => {
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
};

/** Whether `error` is a refusal with exactly `message`. */
const refusedWith = (message: string) => (error: any) => error?.message === message && error?.status === 409;

/**
 * הארגון (U-ROOT) with צוות beneath it - their events in calendar-events-U-ROOT.txt - and a second
 * top unit, אחרת, with a file of its own; an events layer and a holidays layer; an event in each.
 */
async function setUp() {
  const site = await folderSite();
  const { admin } = site;
  const team = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT' });
  const other = await admin('POST', '/api/units', { name: 'אחרת', parentId: '' });
  const layer = await admin('POST', '/api/layers', { name: 'אירועים', color: '', kind: LAYER_EVENTS });
  const holidays = await admin('POST', '/api/layers', { name: 'חגים', color: '', kind: HOLIDAYS });
  const inTeam = await admin('POST', '/api/events', { ...day, title: 'בצוות', unitId: team.id });
  const inOther = await admin('POST', '/api/events', { ...day, title: 'באחרת', unitId: other.id });
  const inLayer = await admin('POST', '/api/events', { ...day, title: 'בשכבה', unitId: '', layerId: layer.id });
  const otherFile = `calendar-events-${other.id.replace(/[^A-Za-z0-9_-]/g, '_')}.txt`;
  const storage = new FolderStorage(site.folderUrl!);
  /** Writes a file through the stand-in SharePoint, as a real save would (its version mark changes). */
  const put = (name: string, text: string) => storage.write(name, text);
  const raw = (name: string) => fs.readFile(path.join(site.dataDir!, name), 'utf8');
  /** A browser of its own, with its database at hand; saves in the background unless `wait`. */
  function browser(wait = true) {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const folder = new FolderStorage(site.folderUrl!);
    const database = new Database(folder);
    const backend = new Backend(database, session, 4, wait);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, {
      database, storage: folder, backend,
      login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
    });
  }
  return { site, admin, team, other, layer, holidays, inTeam, inOther, inLayer, otherFile, put, raw, browser };
}

const titles = (events: any[]) => events.map((event) => event.title).sort();

describe('a damaged events file (SharePoint version)', () => {
  for (const [kind, text] of [['not JSON (starts with "<", served as the file)', '<html>שגיאה'], ['the wrong shape', JSON.stringify({ items: [] })]] as const) {
    test(`${kind}: the site loads without it, and everyone is told`, async () => {
      const s = await setUp();
      try {
        await s.put(ROOT_FILE, text);
        const visitor = s.site.visitor();
        // Not signed in: the notice, and the events of the other files.
        const state = await visitor('GET', '/api/health');
        assert.deepEqual(state.damaged, [{ file: ROOT_FILE, unit: 'הארגון', units: ['הארגון', 'צוות'] }]);
        assert.equal(
          DAMAGED_NOTICE(state.damaged[0].units),
          'לא ניתן היה לקרוא את המופעים של מסגרת הארגון ומסגרת צוות. יש לפנות למנהל המערכת.',
        );
        assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת', 'בשכבה']);
        assert.equal((await visitor('GET', '/api/units')).length, 3);
        // Signed in too.
        const admin = s.admin.reopen();
        assert.deepEqual((await admin('GET', '/api/health')).damaged, [{ file: ROOT_FILE, unit: 'הארגון', units: ['הארגון', 'צוות'] }]);
        // The diagnostics panel shows it as damaged, not missing.
        const panel = await admin('GET', '/api/diagnostics/files');
        const row = panel.files.find((file: any) => file.name === ROOT_FILE);
        assert.equal(row.state, 'damaged');
        assert.equal(row.events, null);
        assert.equal(panel.files.find((file: any) => file.name === s.otherFile).state, 'ok');
      } finally {
        await s.site.close();
      }
    });
  }

  test('a file that is fine: no `damaged` in the site state', async () => {
    const s = await setUp();
    try {
      assert.equal('damaged' in (await s.site.visitor()('GET', '/api/health')), false);
    } finally {
      await s.site.close();
    }
  });

  test('saving into its branch is refused, with the message; other branches save, and the file is never written', async () => {
    const s = await setUp();
    try {
      await s.put(ROOT_FILE, '{not json');
      const admin = s.admin.reopen();
      const message = DAMAGED_SAVE('הארגון');
      assert.equal(message, 'לא ניתן לשמור כרגע מופעים במסגרת הארגון כי קובץ המופעים שלה פגום. יש לפנות למנהל המערכת.');
      // Into the unit the file is named for, and into a unit beneath it.
      await assert.rejects(admin('POST', '/api/events', { ...day, title: 'חדש', unitId: 'U-ROOT' }), refusedWith(message));
      await assert.rejects(admin('POST', '/api/events', { ...day, title: 'חדש', unitId: s.team.id }), refusedWith(message));
      // Moved into it from another branch: refused too (it would be written into the damaged file).
      await assert.rejects(
        admin('PUT', `/api/events/${s.inOther.id}`, { unitId: s.team.id, version: s.inOther.version }), refusedWith(message),
      );
      // The event form tells it from an edit conflict: it shows the message and keeps what was typed.
      const moved = await admin('PUT', `/api/events/${s.inOther.id}`, { unitId: s.team.id, version: s.inOther.version }).catch((error: unknown) => error);
      assert.ok(moved instanceof DamagedSaveError);
      assert.equal(isEditConflict(moved), false);
      const stale = await admin('PUT', `/api/events/${s.inOther.id}`, { title: 'ישן', version: s.inOther.version + 5 }).catch((error: unknown) => error);
      assert.equal(isEditConflict(stale), true);
      // Another branch: saved as usual.
      await admin('POST', '/api/events', { ...day, title: 'עוד באחרת', unitId: s.other.id });
      assert.deepEqual(titles(await admin('GET', '/api/events')), ['באחרת', 'בשכבה', 'עוד באחרת']);
      assert.equal(await s.raw(ROOT_FILE), '{not json');
    } finally {
      await s.site.close();
    }
  });

  test('saved in the background: refused at once, so the form keeps what was typed, and nothing is queued', async () => {
    const s = await setUp();
    try {
      await s.put(ROOT_FILE, JSON.stringify({ wrong: true }));
      const admin = s.browser(false);
      await admin.login('admin');
      await assert.rejects(admin('POST', '/api/events', { ...day, title: 'ברקע', unitId: s.team.id }), refusedWith(DAMAGED_SAVE('הארגון')));
      assert.equal(admin.database.pendingCount, 0);
      await admin.database.settled();
      assert.equal(await s.raw(ROOT_FILE), JSON.stringify({ wrong: true }));
    } finally {
      await s.site.close();
    }
  });

  test('administrators\' changes that reach every events file, or the units tree, are refused until repaired', async () => {
    const s = await setUp();
    try {
      await tryAdminChanges(s);
    } finally {
      await s.site.close();
    }
  });

  async function tryAdminChanges(s: Awaited<ReturnType<typeof setUp>>) {
    const first = s.admin;
    // Things to try on, made while all is well.
    const status = await first('POST', '/api/statuses', { name: 'זמני' });
    const category = await first('POST', '/api/categories', { name: 'זמנית', color: '#123456' });
    const empty = await first('POST', '/api/units', { name: 'ריקה', parentId: s.other.id });
    const spare = await first('POST', '/api/layers', { name: 'ריקה', color: '', kind: LAYER_EVENTS });
    await first('POST', '/api/users', { username: 'dana', fullName: 'דנה', password: PASSWORD, role: EDITOR, unitId: s.other.id });
    const editor = s.site.visitor();
    await editor.login('dana');
    const asked = await editor('POST', '/api/requests', { subject: 'מסגרת', note: '', action: 'הוספה', changes: { name: 'חדשה', parentId: s.other.id } });
    const workbook = await s.admin.backend!.templateFile();

    await s.put(ROOT_FILE, '{not json');
    const admin = s.admin.reopen();
    const users = await admin('GET', '/api/users');
    const dana = users.find((user: any) => user.username === 'dana');
    const no = refusedWith(DAMAGED_ACTION);
    assert.equal(DAMAGED_ACTION, 'לא ניתן לבצע את הפעולה כרגע כי קובץ מופעים פגום. יש לתקן אותו קודם (ייבוא וגיבוי).');
    await assert.rejects(admin('PUT', `/api/statuses/${status.id}`, { name: 'זמני 2' }), no);
    await assert.rejects(admin('DELETE', `/api/statuses/${status.id}`), no);
    await assert.rejects(admin('DELETE', `/api/categories/${category.id}`), no);
    await assert.rejects(admin('DELETE', `/api/units/${empty.id}`), no);
    await assert.rejects(admin('POST', '/api/units', { name: 'עוד', parentId: s.other.id }), no);
    await assert.rejects(admin('PUT', `/api/units/${empty.id}`, { parentId: 'U-ROOT' }), no);
    await assert.rejects(admin('PUT', `/api/users/${dana.id}`, { fullName: 'דנה כהן' }), no);
    await assert.rejects(admin('PUT', `/api/users/${dana.id}`, { username: 'dana2' }), no);
    await assert.rejects(admin('DELETE', `/api/layers/${spare.id}`), no);
    await assert.rejects(admin('POST', '/api/events/delete-many', { ids: [s.inOther.id] }), no);
    await assert.rejects(admin.backend!.importFile(workbook, true), no);
    await assert.rejects(admin.backend!.importFile(workbook, false), no);
    // An editor's import too (SharePoint version: editors import into their own מסגרות).
    assert.equal(DAMAGED_ACTION_EDITOR, 'לא ניתן לבצע את הפעולה כרגע כי קובץ מופעים פגום. יש לפנות למנהל המערכת.');
    await assert.rejects(editor.reopen().backend!.importFile(workbook, true), refusedWith(DAMAGED_ACTION_EDITOR));
    // An editor's request to add a unit: approving it changes the tree.
    await assert.rejects(admin('POST', `/api/requests/${asked.id}/approve`), no);
    assert.deepEqual(await admin('POST', '/api/requests/approve-all', {}), { approved: 0, left: 1 });

    // What does not touch the events files still works: renaming a unit, a new category or status,
    // a user's role or password.
    await admin('PUT', `/api/units/${empty.id}`, { name: 'ריקה 2' });
    await admin('POST', '/api/categories', { name: 'חדשה', color: '#654321' });
    await admin('POST', '/api/statuses', { name: 'חדש' });
    await admin('PUT', `/api/users/${dana.id}`, { active: true });
    assert.equal(await s.raw(ROOT_FILE), '{not json');

    // Repaired: the same changes go through.
    await s.put(ROOT_FILE, JSON.stringify({ events: [] }));
    const later = s.admin.reopen();
    await later('PUT', `/api/statuses/${status.id}`, { name: 'זמני 2' });
    await later('DELETE', `/api/units/${empty.id}`);
  }

  test('an editor is told to turn to an administrator, never sent to "ייבוא וגיבוי"; an administrator still is', async () => {
    const s = await setUp();
    try {
      // "אחרת" is a top מסגרת: its editor manages its places.
      await s.admin('POST', '/api/users', { username: 'dana', fullName: 'דנה', password: PASSWORD, role: EDITOR, unitId: s.other.id });
      const place = await s.admin('POST', '/api/locations', { name: 'אולם', unitId: s.other.id });
      const second = await s.admin('POST', '/api/locations', { name: 'חדר', unitId: s.other.id });
      const editor = s.site.visitor();
      await editor.login('dana');
      await s.put(ROOT_FILE, '{not json');
      const toAdmin = refusedWith(DAMAGED_ACTION_EDITOR);
      // Renaming a place (its name is in events of every file) and deleting one.
      await assert.rejects(editor.reopen()('PUT', `/api/locations/${place.id}`, { name: 'אולם גדול' }), toAdmin);
      await assert.rejects(editor.reopen()('DELETE', `/api/locations/${second.id}`), toAdmin);
      // The Excel import.
      await assert.rejects(editor.reopen().backend!.importFile(await s.admin.reopen().backend!.templateFile(), true), toAdmin);
      // An administrator: the same changes, with the pointer to the tab that repairs.
      await assert.rejects(s.admin.reopen()('PUT', `/api/locations/${place.id}`, { name: 'אולם גדול' }), refusedWith(DAMAGED_ACTION));
      await assert.rejects(s.admin.reopen()('DELETE', `/api/locations/${second.id}`), refusedWith(DAMAGED_ACTION));
      assert.ok(!DAMAGED_ACTION_EDITOR.includes('ייבוא וגיבוי'));
      // Every other refusal an editor can meet already says to turn to an administrator.
      assert.match(DAMAGED_NOTICE(['אחרת']), /יש לפנות למנהל המערכת\.$/);
      assert.match(DAMAGED_SAVE('אחרת'), /יש לפנות למנהל המערכת\.$/);
      assert.match(DAMAGED_SAVE(null), /יש לפנות למנהל המערכת\.$/);
    } finally {
      await s.site.close();
    }
  });

  test('every check for a damaged file that does not require an administrator passes the user\'s role', () => {
    const dir = new URL('../client/src/files/', import.meta.url);
    for (const name of fsSync.readdirSync(dir).filter((file) => file.endsWith('.ts'))) {
      const source = fsSync.readFileSync(new URL(name, dir), 'utf8');
      for (const match of source.matchAll(/ctx\.database\.requireIntact\(\)/g)) {
        const start = Math.max(source.lastIndexOf('export function', match.index), source.lastIndexOf('export async function', match.index));
        const body = source.slice(start, match.index);
        assert.match(body, /requireAdmin\(|requireUnitAdmin\(/, `${name}: requireIntact() at ${match.index} without a role, in a change an editor may make`);
      }
    }
  });

  test('the layers file: its own notice and message, the same refusals', async () => {
    const s = await setUp();
    try {
      await s.put(LAYERS_FILE, 'garbage');
      const visitor = s.site.visitor();
      const state = await visitor('GET', '/api/health');
      assert.deepEqual(state.damaged, [{ file: LAYERS_FILE, unit: null, units: null }]);
      assert.equal(DAMAGED_NOTICE(null), 'לא ניתן היה לקרוא את המופעים של השכבות. יש לפנות למנהל המערכת.');
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת', 'בצוות']);
      const admin = s.admin.reopen();
      const message = DAMAGED_SAVE(null);
      assert.equal(message, 'לא ניתן לשמור כרגע מופעים בשכבות כי קובץ המופעים שלהן פגום. יש לפנות למנהל המערכת.');
      await assert.rejects(admin('POST', '/api/events', { ...day, title: 'בשכבה 2', unitId: '', layerId: s.layer.id }), refusedWith(message));
      await assert.rejects(
        admin('POST', `/api/layers/${s.holidays.id}/holidays`, { holidays: [{ title: 'חג', startDate: '2027-04-01', endDate: '2027-04-01' }] }),
        refusedWith(message),
      );
      await assert.rejects(admin('DELETE', `/api/layers/${s.layer.id}?withEvents=1`), refusedWith(DAMAGED_ACTION));
      // Units' events: saved as usual.
      await admin('POST', '/api/events', { ...day, title: 'עוד בצוות', unitId: s.team.id });
      assert.equal(await s.raw(LAYERS_FILE), 'garbage');
    } finally {
      await s.site.close();
    }
  });

  test('a damaged settings file still stops the site', async () => {
    const s = await setUp();
    try {
      await s.put(SETTINGS_FILE, '<html>');
      const visitor = s.browser();
      const states: boolean[] = [];
      visitor.database.onReadState((ok) => states.push(ok));
      await assert.rejects(visitor('GET', '/api/events'), (error: any) => error instanceof StorageError);
      await assert.rejects(visitor('GET', '/api/health'), (error: any) => error instanceof StorageError);
      // As today: the page says it cannot read the folder.
      assert.deepEqual(states, [false]);
    } finally {
      await s.site.close();
    }
  });

  test('an events file that cannot be reached is still "no connection", not damaged', async () => {
    const s = await setUp();
    try {
      const visitor = s.browser();
      const states: boolean[] = [];
      visitor.database.onReadState((ok) => states.push(ok));
      const { read } = visitor.storage;
      visitor.storage.read = async (name: string) => {
        if (name === ROOT_FILE) throw new StorageError('no answer', 0, true);
        return read.call(visitor.storage, name);
      };
      // No version marks either, so that the file is fetched.
      visitor.storage.etags = async () => null;
      await assert.rejects(visitor('GET', '/api/events'), (error: any) => error instanceof StorageError && error.network);
      assert.deepEqual(states, [false]);
      visitor.storage.read = read;
      assert.equal('damaged' in (await visitor('GET', '/api/health')), false);
      assert.deepEqual(states, [false, true]);
    } finally {
      await s.site.close();
    }
  });

  test('once the file reads again, the notice goes by itself and the page hears of it', async () => {
    const s = await setUp();
    try {
      const good = await s.raw(ROOT_FILE);
      const visitor = s.browser();
      await visitor('GET', '/api/events');
      let heard = 0;
      visitor.database.onChange(() => (heard += 1));
      await s.put(ROOT_FILE, '{not json');
      await visitor.database.refresh();
      assert.equal(heard, 1);
      assert.equal((await visitor('GET', '/api/health')).damaged.length, 1);
      // Read again with every look - nothing kept of it.
      await visitor.database.refresh();
      assert.equal(heard, 1);
      await s.put(ROOT_FILE, good);
      await visitor.database.refresh();
      assert.equal(heard, 2);
      assert.equal('damaged' in (await visitor('GET', '/api/health')), false);
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת', 'בצוות', 'בשכבה']);
    } finally {
      await s.site.close();
    }
  });

  test('no daily backup on a day a file is damaged (a line in the diagnostics); the first save after the repair keeps it', async () => {
    const s = await setUp();
    try {
      const backup = path.join(s.site.dataDir!, dailyBackupName(today()));
      await fs.rm(backup, { force: true });
      await s.put(ROOT_FILE, '{not json');
      const admin = s.browser();
      await admin.login('admin');
      await admin('POST', '/api/events', { ...day, title: 'עוד באחרת', unitId: s.other.id });
      await assert.rejects(fs.access(backup));
      assert.ok(admin.storage.log.some((line) => line.includes('daily backup not kept') && line.includes(ROOT_FILE)));

      await s.put(ROOT_FILE, JSON.stringify({ events: [] }));
      await admin('POST', '/api/events', { ...day, title: 'אחרי התיקון', unitId: s.other.id });
      await fs.access(backup);
    } finally {
      await s.site.close();
    }
  });

  test('a safety copy kept meanwhile says what it lacks', async () => {
    const s = await setUp();
    try {
      await s.put(ROOT_FILE, '{not json');
      const admin = s.admin.reopen();
      await admin('POST', '/api/backups');
      const copy = (await admin('GET', '/api/backups')).find((backup: any) => backup.beforeRestore);
      assert.equal(copy.label, `גיבוי ידני${PARTIAL_COPY([['הארגון', 'צוות']])}`);
      assert.equal(copy.label, 'גיבוי ידני (חלקי: בלי המופעים של מסגרת הארגון ומסגרת צוות)');
      assert.equal(PARTIAL_COPY([null]), ' (חלקי: בלי המופעים של השכבות)');
      const settings = JSON.parse(await s.raw(SETTINGS_FILE));
      assert.deepEqual(settings.backups.find((backup: any) => backup.name === copy.name).partial, [ROOT_FILE]);
      // A copy kept while all is well: no mark.
      await s.put(ROOT_FILE, JSON.stringify({ events: [] }));
      await s.admin.reopen()('POST', '/api/backups');
      const settingsAfter = JSON.parse(await s.raw(SETTINGS_FILE));
      const plain = settingsAfter.backups.find((backup: any) => backup.name !== copy.name);
      assert.equal(plain.label, 'גיבוי ידני');
      assert.equal('partial' in plain, false);
    } finally {
      await s.site.close();
    }
  });

  test('a full restore from a backup is allowed, and writes the damaged file from it', async () => {
    const s = await setUp();
    try {
      await s.admin('POST', '/api/backups');
      const copy = (await s.admin('GET', '/api/backups')).find((backup: any) => backup.beforeRestore);
      await s.put(ROOT_FILE, '{not json');
      const admin = s.admin.reopen();
      await admin('POST', `/api/backups/${encodeURIComponent(copy.name)}/restore`);
      const visitor = s.site.visitor();
      assert.equal('damaged' in (await visitor('GET', '/api/health')), false);
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת', 'בצוות', 'בשכבה']);
      assert.deepEqual(JSON.parse(await s.raw(ROOT_FILE)).events.map((event: any) => event.title), ['בצוות']);
      // The copy kept before the restore lacks the damaged file, and says so.
      const before = (await admin.reopen()('GET', '/api/backups')).find((backup: any) => backup.label?.startsWith('המצב שלפני שחזור'));
      assert.equal(before.label, `המצב שלפני שחזור${PARTIAL_COPY([['הארגון', 'צוות']])}`);
    } finally {
      await s.site.close();
    }
  });

  test('a restore from a backup whose part of the damaged file is empty still replaces it', async () => {
    const s = await setUp();
    try {
      // A backup with no events in הארגון's file.
      await s.admin('DELETE', `/api/events/${s.inTeam.id}`);
      await s.admin('POST', '/api/backups');
      const copy = (await s.admin('GET', '/api/backups')).find((backup: any) => backup.beforeRestore);
      await s.put(ROOT_FILE, '{not json');
      await s.admin.reopen()('POST', `/api/backups/${encodeURIComponent(copy.name)}/restore`);
      assert.equal('damaged' in (await s.site.visitor()('GET', '/api/health')), false);
      assert.deepEqual(JSON.parse(await s.raw(ROOT_FILE)).events, []);
    } finally {
      await s.site.close();
    }
  });

  test('a partial copy restored once all files read: the files it lacks keep their events', async () => {
    const s = await setUp();
    try {
      await s.put(ROOT_FILE, '{not json');
      await s.admin.reopen()('POST', '/api/backups');
      const copy = (await s.admin.reopen()('GET', '/api/backups')).find((backup: any) => backup.partial);
      assert.deepEqual(copy.partial, [ROOT_FILE]);
      // Repaired by hand, then more saved in both branches.
      await s.put(ROOT_FILE, JSON.stringify({ events: [] }));
      const admin = s.admin.reopen();
      await admin('POST', '/api/events', { ...day, title: 'אחרי התיקון', unitId: s.team.id });
      await admin('POST', '/api/events', { ...day, title: 'עוד באחרת', unitId: s.other.id });
      await admin('POST', `/api/backups/${encodeURIComponent(copy.name)}/restore`);
      // הארגון's file stays as it is now; אחרת and the layers come back from the copy.
      assert.deepEqual(titles(await s.site.visitor()('GET', '/api/events')), ['אחרי התיקון', 'באחרת', 'בשכבה']);
      assert.deepEqual(JSON.parse(await s.raw(ROOT_FILE)).events.map((event: any) => event.title), ['אחרי התיקון']);
    } finally {
      await s.site.close();
    }
  });

  test('a restore from a copy that lacks the damaged file leaves it untouched (still damaged); the rest is restored', async () => {
    const s = await setUp();
    try {
      await s.put(ROOT_FILE, '{not json');
      const admin = s.admin.reopen();
      await admin('POST', '/api/backups');
      const copy = (await admin('GET', '/api/backups')).find((backup: any) => backup.partial);
      await admin('POST', '/api/events', { ...day, title: 'עוד באחרת', unitId: s.other.id });
      await admin('POST', `/api/backups/${encodeURIComponent(copy.name)}/restore`);
      assert.equal(await s.raw(ROOT_FILE), '{not json');
      const visitor = s.site.visitor();
      assert.deepEqual((await visitor('GET', '/api/health')).damaged, [{ file: ROOT_FILE, unit: 'הארגון', units: ['הארגון', 'צוות'] }]);
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת', 'בשכבה']);
    } finally {
      await s.site.close();
    }
  });

  test('the restore confirmation tells which damaged files the backup restores', () => {
    assert.equal(restoreDamagedNote([], []), '');
    assert.equal(restoreDamagedNote([['הארגון']], []), 'גם קובץ המופעים הפגום ישוחזר מהגיבוי.');
    assert.equal(restoreDamagedNote([['הארגון'], null], []), 'גם קובצי המופעים הפגומים ישוחזרו מהגיבוי.');
    assert.equal(restoreDamagedNote([], [['הארגון']]), 'קובץ המופעים הפגום לא ישוחזר, כי הגיבוי הזה נשמר בלי המופעים שלו.');
    assert.equal(restoreDamagedNote([], [['הארגון'], null]), 'קובצי המופעים הפגומים לא ישוחזרו, כי הגיבוי הזה נשמר בלי המופעים שלהם.');
    assert.equal(
      restoreDamagedNote([null], [['הארגון']]),
      'קובץ המופעים הפגום של השכבות ישוחזר מהגיבוי. קובץ המופעים הפגום של מסגרת הארגון לא ישוחזר, כי הגיבוי הזה נשמר בלי המופעים שלו.',
    );
    // A file the copy lacks that reads fine now keeps its events - alone, or beside a damaged one.
    assert.equal(
      restoreDamagedNote([], [], [['הארגון']]),
      'המופעים של מסגרת הארגון יישארו כמו שהם עכשיו, כי הגיבוי הזה נשמר בלי המופעים שלה.',
    );
    assert.equal(
      restoreDamagedNote([], [], [['הארגון', 'צוות']]),
      'המופעים של מסגרת הארגון ומסגרת צוות יישארו כמו שהם עכשיו, כי הגיבוי הזה נשמר בלי המופעים שלהן.',
    );
    assert.equal(restoreDamagedNote([], [], [null]), 'המופעים של השכבות יישארו כמו שהם עכשיו, כי הגיבוי הזה נשמר בלי המופעים שלהן.');
    assert.equal(
      restoreDamagedNote([null], [], [['הארגון']]),
      'גם קובץ המופעים הפגום ישוחזר מהגיבוי. המופעים של מסגרת הארגון יישארו כמו שהם עכשיו, כי הגיבוי הזה נשמר בלי המופעים שלה.',
    );
  });
});

describe('whose events a damaged file holds, in words (SharePoint version)', () => {
  test('one מסגרת, two or three, four or more; the layers', () => {
    assert.equal(filePhrase(null), 'השכבות');
    assert.equal(filePhrase(['X']), 'מסגרת X');
    assert.equal(filePhrase(['X', 'A']), 'מסגרת X ומסגרת A');
    assert.equal(filePhrase(['X', 'A', 'B']), 'מסגרת X, מסגרת A ומסגרת B');
    assert.equal(filePhrase(['X', 'A', 'B', 'C', 'D', 'E']), 'מסגרת X ושל 5 מסגרות שמתחתיה');
    assert.equal(DAMAGED_NOTICE(['X']), 'לא ניתן היה לקרוא את המופעים של מסגרת X. יש לפנות למנהל המערכת.');
    assert.equal(DAMAGED_NOTICE(['X', 'A', 'B']), 'לא ניתן היה לקרוא את המופעים של מסגרת X, מסגרת A ומסגרת B. יש לפנות למנהל המערכת.');
    assert.equal(
      DAMAGED_NOTICE(['X', 'A', 'B', 'C', 'D', 'E']),
      'לא ניתן היה לקרוא את המופעים של מסגרת X ושל 5 מסגרות שמתחתיה. יש לפנות למנהל המערכת.',
    );
    assert.equal(PARTIAL_COPY([['X'], ['X2', 'A'], null]), ' (חלקי: בלי המופעים של מסגרת X ובלי המופעים של מסגרת X2 ומסגרת A ובלי המופעים של השכבות)');
    // Saving keeps to the מסגרת the file is named for.
    assert.equal(DAMAGED_SAVE('X'), 'לא ניתן לשמור כרגע מופעים במסגרת X כי קובץ המופעים שלה פגום. יש לפנות למנהל המערכת.');
  });

  test('a deep tree: each file names the מסגרת it is named for and the ones beneath it with none beneath them', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      // הארגון > א, ב > ב1: הארגון's file holds הארגון and א; ב's file holds ב and ב1.
      const a = await admin('POST', '/api/units', { name: 'א', parentId: 'U-ROOT', order: 1 });
      const b = await admin('POST', '/api/units', { name: 'ב', parentId: 'U-ROOT', order: 2 });
      const b1 = await admin('POST', '/api/units', { name: 'ב1', parentId: b.id });
      await admin('POST', '/api/events', { ...day, title: 'בב1', unitId: b1.id });
      const bFile = `calendar-events-${b.id.replace(/[^A-Za-z0-9_-]/g, '_')}.txt`;
      const units = await admin('GET', '/api/units');
      assert.deepEqual(namesOfFile(ROOT_FILE, units), ['הארגון', 'א']);
      assert.deepEqual(namesOfFile(bFile, units), ['ב', 'ב1']);
      assert.equal(namesOfFile(LAYERS_FILE, units), null);
      // A file named for a מסגרת deleted since: no names, said as "מסגרת שנמחקה" - never the file name.
      assert.deepEqual(namesOfFile('calendar-events-U-570f1.txt', units), []);
      assert.equal(filePhrase([]), 'מסגרת שנמחקה');
      assert.equal(DAMAGED_NOTICE([]), 'לא ניתן היה לקרוא את המופעים של מסגרת שנמחקה. יש לפנות למנהל המערכת.');
      assert.equal(REPAIR_TITLE([]), 'שחזור המופעים של מסגרת שנמחקה בלבד מגיבוי');
      assert.equal(restoreDamagedNote([], [], [[]]), 'המופעים של מסגרת שנמחקה יישארו כמו שהם עכשיו, כי הגיבוי הזה נשמר בלי המופעים שלה.');
      const storage = new FolderStorage(site.folderUrl!);
      await storage.write(bFile, '{not json');
      await storage.write(ROOT_FILE, '{not json');
      const state = await site.visitor()('GET', '/api/health');
      const notices = state.damaged.map((file: any) => DAMAGED_NOTICE(file.units)).sort();
      assert.deepEqual(notices, [
        'לא ניתן היה לקרוא את המופעים של מסגרת הארגון ומסגרת א. יש לפנות למנהל המערכת.',
        'לא ניתן היה לקרוא את המופעים של מסגרת ב ומסגרת ב1. יש לפנות למנהל המערכת.',
      ].sort());
      // Four or more: הארגון with א, ג, ד beneath it (ב has a file of its own).
      await storage.write(ROOT_FILE, JSON.stringify({ events: [] }));
      await storage.write(bFile, JSON.stringify({ events: [] }));
      await admin.reopen()('POST', '/api/units', { name: 'ג', parentId: 'U-ROOT', order: 3 });
      await admin.reopen()('POST', '/api/units', { name: 'ד', parentId: 'U-ROOT', order: 4 });
      assert.deepEqual(namesOfFile(ROOT_FILE, await admin.reopen()('GET', '/api/units')), ['הארגון', 'א', 'ג', 'ד']);
      await storage.write(ROOT_FILE, '{not json');
      const root = (await site.visitor()('GET', '/api/health')).damaged.find((file: any) => file.file === ROOT_FILE);
      assert.equal(DAMAGED_NOTICE(root.units), 'לא ניתן היה לקרוא את המופעים של מסגרת הארגון ושל 3 מסגרות שמתחתיה. יש לפנות למנהל המערכת.');
    } finally {
      await site.close();
    }
  });
});
