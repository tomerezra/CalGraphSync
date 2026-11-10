// The file-only version of the site: its in-browser API, run here against a stand-in SharePoint
// library over real HTTP. Each `browser()` is one person's browser with its own login.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database, SETTINGS_FILE } from '../client/src/files/database.ts';
import { ApiError, EDITOR } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';

const PASSWORD = 'test-password-1';

async function library(options = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-files-'));
  const server = createFakeSharePoint({ dataDir, options });
  await new Promise((resolve) => server.listen(0, resolve));
  const folderUrl = `http://127.0.0.1:${server.address().port}${encodeURI(FOLDER)}`;

  // `background`: event changes return at once and are saved behind the scenes, as on the real
  // site. Off by default here, so a test can assert on what was saved right after each call.
  function browser({ background = false } = {}) {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const storage = new FolderStorage(folderUrl);
    const database = new Database(storage);
    const backend = new Backend(database, session, 4, !background);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, {
      storage,
      backend,
      database,
      login: (username: string, password = PASSWORD) => api('POST', '/api/auth/login', { username, password }),
    });
  }

  return {
    dataDir,
    browser,
    close: async () => {
      await new Promise((resolve) => server.close(resolve));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

const status = (expected: number) => (error: unknown) => error instanceof ApiError && error.status === expected;
const sample = (overrides = {}) => ({
  title: 'כנס שנתי', startDate: '2026-11-03', endDate: '2026-11-05', unitId: 'U-ROOT', categoryId: 'C-EVENT', ...overrides,
});

describe('the site without a server', () => {
  let lib: Awaited<ReturnType<typeof library>>;
  let admin: ReturnType<typeof lib.browser>;

  before(async () => {
    lib = await library();
    admin = lib.browser();
  });
  after(() => lib.close());

  test('an empty folder asks to be set up, and the first administrator creates the data file', async () => {
    assert.deepEqual(await admin('GET', '/api/health'), { ok: true, demo: false, setup: true, split: false });
    await assert.rejects(admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'short' }), status(400));

    const { user } = await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל ראשי', password: PASSWORD });
    assert.equal(user.role, 'מנהל מערכת');
    assert.ok(!('passwordHash' in user));
    assert.equal((await admin('GET', '/api/auth/me')).user.username, 'admin', 'setting up also logs in');
    assert.equal((await admin('GET', '/api/health')).setup, false);

    const file = JSON.parse(await fs.readFile(path.join(lib.dataDir, SETTINGS_FILE), 'utf8'));
    assert.equal(file.users.length, 1);
    assert.match(file.users[0].passwordHash, /^\$2/);
    // Nobody can take over an existing site by "setting it up" again.
    await assert.rejects(lib.browser()('POST', '/api/setup', { username: 'other', fullName: 'אחר', password: PASSWORD }), status(409));
  });

  test("what one person saves, another person's browser sees", async () => {
    const created = await admin('POST', '/api/events', sample());
    assert.equal(created.createdBy, 'admin');
    assert.equal(created.showInGraph, true);

    const viewer = lib.browser();
    const events = await viewer('GET', '/api/events?from=2026-11-01&to=2026-11-30');
    assert.deepEqual(events.map((event: any) => event.title), ['כנס שנתי']);
    assert.deepEqual(await viewer('GET', '/api/events?from=2026-12-01&to=2026-12-31'), []);
    assert.equal((await viewer('GET', '/api/auth/me')).user, null);
  });

  test('viewing is open; editing needs a login, and an editor is kept to their unit', async () => {
    const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    const north = await admin('POST', '/api/units', { name: 'צפון', parentId: ops.id, color: '#e16f24' });
    const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
    await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
    const hrEvent = await admin('POST', '/api/events', sample({ unitId: hr.id, title: 'של משאבי אנוש' }));

    const guest = lib.browser();
    await assert.rejects(guest('POST', '/api/events', sample()), status(401));
    await assert.rejects(guest('GET', '/api/users'), status(401));

    const editor = lib.browser();
    await assert.rejects(editor.login('ops', 'wrong-password'), status(401));
    await editor.login('ops');
    const own = await editor('POST', '/api/events', sample({ unitId: north.id, title: 'של צפון' }));
    assert.equal((await editor('PUT', `/api/events/${own.id}`, { title: 'עודכן', version: 1 })).version, 2);

    await assert.rejects(editor('POST', '/api/events', sample({ unitId: hr.id })), status(403));
    await assert.rejects(editor('POST', '/api/events', sample({ unitId: 'U-ROOT' })), status(403));
    await assert.rejects(editor('PUT', `/api/events/${hrEvent.id}`, { title: 'x', version: 1 }), status(403));
    await assert.rejects(editor('DELETE', `/api/events/${hrEvent.id}`), status(403));
    await assert.rejects(editor('PUT', `/api/events/${own.id}`, { unitId: hr.id, version: 2 }), status(403));
    await assert.rejects(editor('GET', '/api/users'), status(403));
    await assert.rejects(editor('POST', '/api/units', { name: 'x', color: '#112233' }), status(403));

    const users = await admin('GET', '/api/users');
    assert.ok(users.every((user: any) => !('passwordHash' in user)));
  });

  test('an edit based on an old copy of an event is refused', async () => {
    const event = await admin('POST', '/api/events', sample({ title: 'ישיבה' }));
    const other = lib.browser();
    await other.login('admin');
    await other('PUT', `/api/events/${event.id}`, { location: 'חדר 3', version: 1 });
    await assert.rejects(admin('PUT', `/api/events/${event.id}`, { title: 'ישיבה ב', version: 1 }), status(409));
    const latest = await admin('GET', `/api/events/${event.id}`);
    assert.deepEqual([latest.title, latest.location, latest.version], ['ישיבה', 'חדר 3', 2]);
  });

  test('recent changes say what happened, including the previous dates', async () => {
    const event = await admin('POST', '/api/events', sample({ title: 'לשינויים' }));
    await admin('PUT', `/api/events/${event.id}`, { startDate: '2026-11-04', location: 'אולם', version: 1 });
    await admin('DELETE', `/api/events/${event.id}`);

    const changes = await lib.browser()('GET', '/api/changes');
    assert.deepEqual(changes.slice(0, 3).map((c: any) => [c.action, c.title, c.exists]), [
      ['מחיקה', 'לשינויים', false], ['עדכון', 'לשינויים', false], ['יצירה', 'לשינויים', false],
    ]);
    assert.deepEqual(changes[1].changed, ['תאריך התחלה', 'מיקום']);
    assert.deepEqual(changes[1].previousDates, { startDate: '2026-11-03', endDate: '2026-11-05' });
  });

  test('units and categories in use cannot be deleted; settings are validated', async () => {
    const units = await admin('GET', '/api/units');
    const ops = units.find((unit: any) => unit.name === 'מבצעים');
    const north = units.find((unit: any) => unit.name === 'צפון');
    await assert.rejects(admin('DELETE', `/api/units/${ops.id}`), status(400));
    await assert.rejects(admin('PUT', `/api/units/${ops.id}`, { parentId: north.id }), status(400));
    await assert.rejects(admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#112233' }), status(400));
    await assert.rejects(admin('POST', '/api/categories', { name: 'חדשה', color: 'red' }), status(400));

    const category = await admin('POST', '/api/categories', { name: 'ביקור', color: '#8250df' });
    assert.equal((await admin('PUT', `/api/categories/${category.id}`, { color: '#0969da' })).color, '#0969da');
    await admin('DELETE', `/api/categories/${category.id}`);
    await assert.rejects(admin('DELETE', '/api/categories/C-EVENT'), status(400));
  });

  test('changing a password ends the other logins of that user; disabling ends them too', async () => {
    const first = lib.browser();
    const second = lib.browser();
    await first.login('ops');
    await second.login('ops');
    await first('POST', '/api/auth/password', { currentPassword: PASSWORD, newPassword: 'new-password-2' });
    assert.ok((await first('GET', '/api/auth/me')).user);
    // The other browser learns of it the next time it looks at the folder.
    await assert.rejects(second('POST', '/api/events', sample({ title: 'x' })), status(401));
    await assert.rejects(lib.browser().login('ops', PASSWORD), status(401));

    const ops = (await admin('GET', '/api/users')).find((user: any) => user.username === 'ops');
    await admin('PUT', `/api/users/${ops.id}`, { active: false });
    await assert.rejects(first('POST', '/api/events', sample({ title: 'x' })), status(401));
    await assert.rejects(lib.browser().login('ops', 'new-password-2'), status(401));

    const me = (await admin('GET', '/api/auth/me')).user;
    await assert.rejects(admin('PUT', `/api/users/${me.id}`, { active: false }), status(400));
  });

  test('Excel: an export imported back changes nothing; an edited one only adds, and reports existing and bad rows', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const before = await admin('GET', '/api/events?internal=1');
    const units = (await admin('GET', '/api/units')).map((unit: any) => unit.id);
    const exported = await admin.backend.exportFile({ from: '2000-01-01', to: '2099-12-31', units, layers: [] });
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported);
    const rows = workbook.getWorksheet('מופעים')!.rowCount - 1;
    assert.ok(rows > 0);

    const same = await admin.backend.importFile(exported, false);
    assert.deepEqual([same.added, same.invalid.length, same.applied], [0, rows, false]);
    assert.ok(same.invalid.every((row: any) => row.error === 'המופע כבר קיים, הייבוא מוסיף רק מופעים חדשים'));

    assert.deepEqual(workbook.worksheets.map((sheet) => sheet.name), ['מופעים', 'רשימות'], 'events only, and the hidden lists');
    const sheet = workbook.getWorksheet('מופעים')!;
    // An exported row changed in the file is still the same event: skipped, and left as it is.
    sheet.getRow(2).getCell(7).value = 'ישיבה';
    // A מסגרת by its name alone, when no other has it.
    sheet.addRow(['נוסף מאקסל', '15/12/2026', '', '', '', 'משאבי אנוש', 'ישיבה', '']);
    sheet.addRow(['מסגרת לא קיימת', '2026-12-20', '', '', '', 'אין כזו', 'ישיבה', '']);
    const edited = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;

    const preview = await admin.backend.importFile(edited, true);
    assert.deepEqual([preview.added, preview.invalid.length, preview.applied], [1, rows + 1, false]);
    assert.deepEqual(preview.invalid.at(-1), { row: rows + 3, title: 'מסגרת לא קיימת', error: 'המסגרת לא נמצאה' });
    assert.equal((await admin('GET', '/api/events?internal=1')).length, before.length, 'a dry run changes nothing');

    const report = await admin.backend.importFile(edited, false);
    assert.equal(report.applied, true);
    const now = await admin('GET', '/api/events?internal=1');
    const fromExcel = now.find((event: any) => event.title === 'נוסף מאקסל');
    assert.deepEqual([fromExcel.startDate, fromExcel.endDate, fromExcel.categoryId, fromExcel.showInGraph], ['2026-12-15', '2026-12-15', 'C-MEETING', false]);
    assert.equal(now.length, before.length + 1);
    const shape = (event: any) => [event.id, event.version, event.location, event.updatedAt];
    assert.deepEqual(before.map(shape), now.filter((event: any) => event !== fromExcel).map(shape), 'an existing event is never changed');

    // Administrators and editors import and export; a visitor who is not logged in does neither.
    await assert.rejects(lib.browser().backend.importFile(exported, true), status(401));
    await assert.rejects(lib.browser().backend.exportFile({ from: '2000-01-01', to: '2099-12-31', units, layers: [] }), status(401));
  });

  test('blocking events, start/end-only categories and the site settings work without a server too', async () => {
    const units = await admin('GET', '/api/units');
    const hr = units.find((unit: any) => unit.name === 'משאבי אנוש');
    await admin('POST', '/api/users', { username: 'hr-editor', fullName: 'עורכת', password: PASSWORD, role: EDITOR, unitId: hr.id });
    const editor = lib.browser();
    await editor.login('hr-editor');

    const second = await admin('POST', '/api/units', { name: 'ארגון שני', parentId: '', color: '#445566' });
    await admin('POST', '/api/users', { username: 'second-editor', fullName: 'עורך שני', password: PASSWORD, role: EDITOR, unitId: second.id });
    const outsider = lib.browser();
    await outsider.login('second-editor');
    const dates = { startDate: '2027-02-10', endDate: '2027-02-12' };

    // An administrator blocks chosen units - here, the whole of the first organisation.
    const blocker = await admin('POST', '/api/events', sample({ title: 'תרגיל כללי', ...dates, blockedUnits: ['U-ROOT', hr.id] }));
    assert.equal(blocker.blockedUnits, 'U-ROOT', 'a unit beneath a chosen unit is covered by it');
    await assert.rejects(
      editor('POST', '/api/events', sample({ unitId: hr.id, startDate: '2027-02-12', endDate: '2027-02-13' })),
      (error: any) => error.status === 403 && /חסומים.*תרגיל כללי/.test(error.message),
    );
    // The other organisation was not chosen, and an administrator is never blocked.
    await outsider('POST', '/api/events', sample({ unitId: second.id, startDate: '2027-02-10', endDate: '2027-02-10' }));
    await admin('POST', '/api/events', sample({ unitId: hr.id, startDate: '2027-02-11', endDate: '2027-02-11' }));

    const outside = await editor('POST', '/api/events', sample({ title: 'מחוץ לחסימה', unitId: hr.id, startDate: '2027-02-13', endDate: '2027-02-13' }));
    await assert.rejects(editor('PUT', `/api/events/${outside.id}`, { startDate: '2027-02-11', endDate: '2027-02-11', version: 1 }), status(403));
    assert.equal((await editor('PUT', `/api/events/${outside.id}`, { title: 'שם חדש', version: 1 })).title, 'שם חדש');

    // An editor may block only units beneath their own - not their own unit, not another branch.
    await assert.rejects(editor('POST', '/api/events', sample({ unitId: hr.id, startDate: '2027-03-01', endDate: '2027-03-01', blockedUnits: [hr.id] })), status(403));
    await assert.rejects(editor('PUT', `/api/events/${outside.id}`, { blockedUnits: [second.id], version: 2 }), status(403));
    const team = await admin('POST', '/api/units', { name: 'צוות גיוס', parentId: hr.id, color: '#778899' });
    const own = await editor('PUT', `/api/events/${outside.id}`, { blockedUnits: [team.id], version: 2 });
    assert.equal(own.blockedUnits, team.id);

    const blockers = await editor('GET', '/api/events?blocking=1&from=2027-02-01&to=2027-02-28');
    assert.deepEqual(blockers.map((event: any) => event.title).sort(), ['שם חדש', 'תרגיל כללי']);

    const categories = await editor('GET', '/api/categories');
    assert.deepEqual(
      categories.map((c: any) => [c.name, c.edgesOnly, c.colorsDay]),
      [['אירוע', false, false], ['הכשרה', true, false], ['ישיבה', false, false], ['חג/מועד', false, true]],
    );
    assert.equal((await admin('PUT', '/api/categories/C-MEETING', { edgesOnly: true })).edgesOnly, true);
    await admin('PUT', '/api/categories/C-MEETING', { edgesOnly: false });

    assert.deepEqual(await lib.browser()('GET', '/api/settings'), { siteName: '', siteLogo: '' });
    await assert.rejects(editor('PUT', '/api/settings', { siteName: 'שלי' }), status(403));
    // Freezing the top units is no longer a site setting (each user freezes rows in the graph): ignored.
    assert.deepEqual(await admin('PUT', '/api/settings', { pinTopUnits: true }), { siteName: '', siteLogo: '' });
    assert.deepEqual(await lib.browser()('GET', '/api/settings'), { siteName: '', siteLogo: '' });
  });

  test('statuses, unit icons, editor-managed units and the exact unit filter work without a server too', async () => {
    const units = await admin('GET', '/api/units');
    const hr = units.find((unit: any) => unit.name === 'משאבי אנוש');
    const editor = lib.browser();
    await editor.login('hr-editor');

    // Statuses
    assert.deepEqual((await lib.browser()('GET', '/api/statuses')).map((s: any) => s.name), ['מתוכנן', 'מאושר', 'בוצע', 'בוטל']);
    await assert.rejects(editor('POST', '/api/statuses', { name: 'x' }), status(403));
    const postponed = await admin('POST', '/api/statuses', { name: 'נדחה', strike: true });
    const event = await admin('POST', '/api/events', sample({ title: 'בסטטוס חדש', startDate: '2028-03-01', endDate: '2028-03-01', status: 'נדחה' }));
    await assert.rejects(admin('POST', '/api/events', sample({ status: 'לא קיים' })), status(400));
    await admin('PUT', `/api/statuses/${postponed.id}`, { name: 'נדחה למועד אחר' });
    assert.equal((await admin('GET', `/api/events/${event.id}`)).status, 'נדחה למועד אחר');
    await assert.rejects(admin('DELETE', `/api/statuses/${postponed.id}`), status(400));
    await admin('DELETE', `/api/events/${event.id}`);
    await admin('DELETE', `/api/statuses/${postponed.id}`);

    // An editor's changes to units go through a request (see requests.test.ts), never directly.
    await assert.rejects(editor('POST', '/api/units', { name: 'צוות רווחה', parentId: hr.id, color: '#334455' }), status(403));
    const team = await admin('POST', '/api/units', { name: 'צוות רווחה', parentId: hr.id, color: '#334455' });
    await assert.rejects(editor('PUT', `/api/units/${team.id}`, { name: 'x' }), status(403));
    await assert.rejects(lib.browser()('POST', '/api/units', { name: 'x', parentId: hr.id, color: '#334455' }), status(401));

    // Icons
    const icon = `data:image/png;base64,${Buffer.from('shaped like a picture').toString('base64')}`;
    assert.equal((await admin('PUT', `/api/units/${team.id}`, { icon })).icon, icon);
    await assert.rejects(admin('PUT', `/api/units/${team.id}`, { icon: 'http://example.com/a.png' }), status(400));

    // The exact unit filter
    await admin('POST', '/api/events', sample({ title: 'של האגף', unitId: hr.id, startDate: '2029-05-05', endDate: '2029-05-05' }));
    await admin('POST', '/api/events', sample({ title: 'של הצוות', unitId: team.id, startDate: '2029-05-05', endDate: '2029-05-05' }));
    const titles = async (query: string) =>
      (await admin('GET', `/api/events?from=2029-05-01&to=2029-05-31&${query}`)).map((e: any) => e.title).sort();
    assert.deepEqual(await titles(`units=${hr.id}`), ['של האגף', 'של הצוות']);
    assert.deepEqual(await titles(`units=${hr.id}&exact=1`), ['של האגף']);
  });

  test('the first save of a day keeps a backup, which an administrator can restore and undo', async () => {
    // Only the daily ones: the safety copies kept before risky actions earlier in this suite are left aside.
    const backups = (await admin('GET', '/api/backups')).filter((backup: any) => !backup.beforeRestore);
    assert.equal(backups.length, 1);
    assert.match(backups[0].name, /^calendar-backup-\d{4}-\d{2}-\d{2}\.txt$/);
    assert.ok((await fs.readdir(lib.dataDir)).includes(backups[0].name));

    const before = await admin('GET', '/api/events');
    assert.ok(before.length > 1);
    await admin('POST', `/api/backups/${encodeURIComponent(backups[0].name)}/restore`);
    // The backup was taken before the day's second save: it holds no events yet.
    assert.deepEqual(await admin('GET', '/api/events'), []);
    assert.ok((await admin('GET', '/api/auth/me')).user, 'users are not touched by a restore');

    const undo = (await admin('GET', '/api/backups')).find((backup: any) => backup.label === 'המצב שלפני שחזור');
    await admin('POST', `/api/backups/${encodeURIComponent(undo.name)}/restore`);
    assert.deepEqual(await admin('GET', '/api/events'), before);
    await assert.rejects(admin('POST', '/api/backups/nope.txt/restore'), status(404));
  });
});

describe('event changes saved in the background', () => {
  let lib: Awaited<ReturnType<typeof library>>;

  before(async () => {
    lib = await library({ delayMs: 15, ifMatch: false });
    await lib.browser()('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  });
  after(() => lib.close());

  async function person() {
    const browser = lib.browser({ background: true });
    await browser.login('admin');
    const states: { pending: number; failed?: string }[] = [];
    browser.database.onSaveState((state) => states.push(state));
    return Object.assign(browser, { states });
  }

  test('a change is shown at once to the one who made it, and reaches others once saved', async () => {
    const me = await person();
    const event = await me('POST', '/api/events', sample({ title: 'מיידי' }));
    assert.equal(me.database.pendingCount, 1, 'still on its way to the folder');
    assert.ok((await me('GET', '/api/events')).some((e: any) => e.id === event.id), 'shown right away');

    const moved = await me('PUT', `/api/events/${event.id}`, { startDate: '2026-11-04', version: event.version });
    assert.equal(moved.version, 2);
    assert.equal((await me('GET', `/api/events/${event.id}`)).startDate, '2026-11-04');

    await me.database.settled();
    const counts = me.states.map((state) => state.pending);
    assert.equal(counts[0], 1);
    assert.equal(counts.at(-1), 0);
    assert.equal(counts.length, 4, 'two saves started and two ended');
    assert.ok(me.states.every((state) => !state.failed));
    const seen = await lib.browser()('GET', `/api/events/${event.id}`);
    assert.deepEqual([seen.startDate, seen.version], ['2026-11-04', 2]);
    // Shown once, not once from the file and once more as "pending".
    assert.equal((await me('GET', '/api/events')).filter((e: any) => e.id === event.id).length, 1);
  });

  test('what can be refused at once is refused at once, with nothing left pending', async () => {
    const me = await person();
    await assert.rejects(me('POST', '/api/events', sample({ title: '' })), status(400));
    const event = await me('POST', '/api/events', sample({ title: 'גרסה' }));
    await me.database.settled();
    const other = await person();
    await other('PUT', `/api/events/${event.id}`, { location: 'חדר 3', version: 1 });
    await other.database.settled();
    // Based on version 1, which someone else has already replaced.
    await assert.rejects(me('PUT', `/api/events/${event.id}`, { title: 'גרסה ב', version: 1 }), status(409));
    assert.equal(me.database.pendingCount, 0);
  });

  test('a save that fails in the background is reported, and the change is no longer shown', async () => {
    const me = await person();
    const write = me.storage.write;
    me.storage.write = async () => {
      throw new StorageError('השמירה ל-SharePoint נכשלה: קוד 500.', 500);
    };
    try {
      const event = await me('POST', '/api/events', sample({ title: 'ייכשל' }));
      assert.ok((await me('GET', '/api/events')).some((e: any) => e.id === event.id));
      await me.database.settled();
      assert.equal(me.states.at(-1)?.pending, 0);
      assert.match(me.states.at(-1)?.failed ?? '', /שמירת המופע "ייכשל" נכשלה: השמירה ל-SharePoint נכשלה/);
      assert.ok(!(await me('GET', '/api/events')).some((e: any) => e.id === event.id));
    } finally {
      me.storage.write = write;
    }
  });
});

// Real SharePoint installations differ in what they support. Whatever the variant, people saving
// at the same moment must not lose each other's work.
for (const [name, options] of Object.entries({
  'a SharePoint that refuses stale saves': { delayMs: 15 },
  'a SharePoint that does not refuse stale saves': { delayMs: 15, ifMatch: false },
  'a SharePoint without the REST interface': { delayMs: 15, rest: false },
  'a SharePoint without REST that does not refuse stale saves': { delayMs: 15, rest: false, ifMatch: false },
})) {
  for (const background of [false, true]) {
  test(`eight people saving at the same moment lose nothing - ${name}${background ? ', saving in the background' : ''}`, async () => {
    const lib = await library(options);
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const people = await Promise.all(
        Array.from({ length: 8 }, async () => {
          const person = lib.browser({ background });
          await person.login('admin');
          return person;
        }),
      );

      const saved = await Promise.all(
        people.map(async (person, index) => {
          let event = await person('POST', '/api/events', sample({ title: `אדם ${index} שמירה 1` }));
          event = await person('PUT', `/api/events/${event.id}`, { title: `אדם ${index} שמירה 2`, version: event.version });
          await person.database.settled();
          return event;
        }),
      );

      const titles = (await lib.browser()('GET', '/api/events')).map((event: any) => event.title).sort();
      assert.deepEqual(titles, saved.map((event) => event.title).sort());
      assert.equal(titles.length, 8);
    } finally {
      await lib.close();
    }
  });
  }
}

// Two people adding the first events of a unit at the same moment, on a SharePoint that refuses
// stale saves: both create the unit's events file, with no version mark to refuse by, so the later
// create replaces the earlier one. The earlier saver must not confirm before that can happen.
// Deterministic: B's write of the events file is held until A's write of it has ended, and then
// lands 100ms later - well before the pause A takes before its read-back (at least 400ms).
for (const [name, options] of Object.entries({
  'a SharePoint that refuses stale saves': { delayMs: 5 },
  'a SharePoint without REST that refuses stale saves': { delayMs: 5, rest: false },
})) {
  test(`two people creating a new events file at the same moment lose nothing - ${name}`, async () => {
    const lib = await library(options);
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const a = lib.browser();
      const b = lib.browser();
      await a.login('admin');
      await b.login('admin');
      assert.equal(await a.storage.refusesStaleSaves(), true);
      assert.ok(!(await fs.readdir(lib.dataDir)).some((file) => file.startsWith('calendar-events-')), 'no events file yet');

      const isEvents = (file: string) => file.startsWith('calendar-events-');
      let released!: () => void;
      const aWrote = new Promise<void>((resolve) => (released = resolve));
      let bHeld!: () => void;
      const bWaiting = new Promise<void>((resolve) => (bHeld = resolve));
      const bWrite = b.storage.write;
      b.storage.write = async (file: string, text: string, ifMatch?: string | null) => {
        if (isEvents(file) && !ifMatch) {
          b.storage.write = bWrite;
          bHeld();
          await aWrote;
          await new Promise((resolve) => setTimeout(resolve, 100));
        }
        return bWrite.call(b.storage, file, text, ifMatch ?? null);
      };
      const aWrite = a.storage.write;
      a.storage.write = async (file: string, text: string, ifMatch?: string | null) => {
        const outcome = await aWrite.call(a.storage, file, text, ifMatch ?? null);
        if (isEvents(file)) {
          a.storage.write = aWrite;
          released();
        }
        return outcome;
      };

      const fromB = b('POST', '/api/events', sample({ title: 'של ב' }));
      await bWaiting;
      const fromA = await a('POST', '/api/events', sample({ title: 'של א' }));
      await fromB;

      const titles = (await lib.browser()('GET', '/api/events')).map((event: any) => event.title).sort();
      assert.deepEqual(titles, ['של א', 'של ב']);
      assert.ok(fromA.id);
    } finally {
      await lib.close();
    }
  });
}
