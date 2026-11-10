// The reliability pack (SharePoint version only): logging out while saving, long ids, a failed
// save that can be opened again, a page older than the files, the recycle bin, restoring statuses
// from a backup, the "internal" field in the change log, and closing forms.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import { confirmClose, DISCARD_QUESTION } from '../client/src/closing.ts';
import { Backend } from '../client/src/files/backend.ts';
import { Database, fileOf, isNewerVersion, SETTINGS_FILE } from '../client/src/files/database.ts';
import { ApiError, EDITOR, newId, recordChange } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { VERSION } from '../client/src/version.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';

const PASSWORD = 'test-password-1';
const DAY = 24 * 60 * 60 * 1000;

async function library(options = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-reliability-'));
  const server = createFakeSharePoint({ dataDir, options });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const folderUrl = `http://127.0.0.1:${(server.address() as any).port}${encodeURI(FOLDER)}`;

  // `background`: event changes return at once and are saved behind the scenes, as on the real site.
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
    const states: { pending: number; failed?: string; about?: any }[] = [];
    database.onSaveState((state) => states.push(state));
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, {
      memory, storage, database, states,
      login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
    });
  }

  // Files are changed through the library (not on disk), so that their version marks change too.
  const storage = new FolderStorage(folderUrl);
  const readFile = async (name: string) => {
    const file = await storage.read(name);
    return file ? JSON.parse(file.text) : null;
  };
  const writeFile = (name: string, content: unknown) => storage.write(name, JSON.stringify(content));

  return {
    dataDir, browser, readFile, writeFile,
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

const status = (expected: number, pattern?: RegExp) => (error: unknown) =>
  (error instanceof ApiError || error instanceof StorageError) && error.status === expected && (!pattern || pattern.test(error.message));
const sample = (overrides = {}) => ({
  title: 'כנס', startDate: '2026-11-03', endDate: '2026-11-03', unitId: 'U-ROOT', categoryId: 'C-EVENT', ...overrides,
});

describe('reliability (SharePoint version)', () => {
  let lib: Awaited<ReturnType<typeof library>>;
  let admin: ReturnType<typeof lib.browser>;

  before(async () => {
    lib = await library({ delayMs: 10, ifMatch: false });
    admin = lib.browser();
    await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  });
  after(() => lib.close());

  // ---------- 1. logging out while saving ----------

  test('logging out waits for the changes still being saved, which are saved as their maker', async () => {
    const me = lib.browser({ background: true });
    await me.login('admin');
    const event = await me('POST', '/api/events', sample({ title: 'לפני התנתקות' }));
    assert.equal(me.database.pendingCount, 1, 'still on its way when logging out');
    await me('POST', '/api/auth/logout');
    assert.equal(me.database.pendingCount, 0);
    assert.equal((await me('GET', '/api/auth/me')).user, null);
    assert.ok(me.states.every((state) => !state.failed), 'nothing failed');
    const seen = await lib.browser()('GET', `/api/events/${event.id}`);
    assert.equal(seen.createdBy, 'admin');
  });

  test('a save made again after the login ended (logged out elsewhere, or expired) still saves', async () => {
    const me = lib.browser({ background: true });
    await me.login('admin');
    const first = await me('POST', '/api/events', sample({ title: 'הסשן נמחק' }));
    // The login is gone before the save reaches the folder.
    me.memory.clear();
    await me.database.settled();
    assert.ok(me.states.every((state) => !state.failed));
    assert.ok(await lib.browser()('GET', `/api/events/${first.id}`));

    await me.login('admin');
    const second = await me('POST', '/api/events', sample({ title: 'הסשן פג' }));
    // The 12-hour login runs out while saving.
    const [key] = [...me.memory.keys()];
    me.memory.set(key, JSON.stringify({ ...JSON.parse(me.memory.get(key)!), until: Date.now() - 1 }));
    await me.database.settled();
    assert.ok(me.states.every((state) => !state.failed));
    assert.ok(await lib.browser()('GET', `/api/events/${second.id}`));
    // A new change needs a login again.
    await assert.rejects(me('POST', '/api/events', sample()), status(401));
  });

  // ---------- 2. ids ----------

  test('new ids carry 128 random bits, with or without randomUUID; existing ids stay as they are', async () => {
    const ids = new Set(Array.from({ length: 2000 }, () => newId('E')));
    assert.equal(ids.size, 2000);
    for (const id of [...ids].slice(0, 20)) assert.match(id, /^E-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/);
    Object.defineProperty(crypto, 'randomUUID', { value: undefined, configurable: true });
    try {
      const fallback = newId('E');
      assert.match(fallback, /^E-[0-9a-f]{32}$/);
      assert.notEqual(fallback, newId('E'));
    } finally {
      delete (crypto as any).randomUUID;
    }
    assert.equal(typeof crypto.randomUUID, 'function');

    // An event with an old, short id still works.
    const event = await admin('POST', '/api/events', sample({ title: 'מזהה ישן' }));
    const name = fileOf(event, (await admin('GET', '/api/units')));
    const file = await lib.readFile(name);
    file.events = file.events.map((candidate: any) => (candidate.id === event.id ? { ...candidate, id: 'E-1a2b3c4d' } : candidate));
    await lib.writeFile(name, file);
    const reader = lib.browser();
    await reader.login('admin');
    const updated = await reader('PUT', '/api/events/E-1a2b3c4d', { title: 'מזהה ישן שעודכן', version: 1 });
    assert.equal(updated.id, 'E-1a2b3c4d');
  });

  // ---------- 3. a failed save can be opened again ----------

  test('a background save that fails reports the form as filled in, to open it again', async () => {
    const me = lib.browser({ background: true });
    await me.login('admin');
    const saved = await me('POST', '/api/events', sample({ title: 'קיים', location: 'אולם' }));
    await me.database.settled();
    const write = me.storage.write;
    me.storage.write = async () => {
      throw new StorageError('השמירה ל-SharePoint נכשלה: קוד 500.', 500);
    };
    try {
      const form = { ...sample({ title: 'חדש שייכשל', description: 'טקסט שהוקלד' }), internal: true, showInGraph: true };
      await me('POST', '/api/events', form);
      await me.database.settled();
      const failed = me.states.at(-1)!;
      assert.match(failed.failed ?? '', /שמירת המופע "חדש שייכשל" נכשלה/);
      assert.deepEqual(failed.about.draft, form);
      // Who filled it in: only they may open it again.
      const self = (await me('GET', '/api/auth/me')).user;
      assert.equal(failed.about.userId, self.id);

      // A change of an existing event (a drag, say): the whole event, the change, and the version it was based on.
      await me('PUT', `/api/events/${saved.id}`, { startDate: '2026-11-10', endDate: '2026-11-10', version: saved.version });
      await me.database.settled();
      const draft = me.states.at(-1)!.about.draft;
      assert.equal(draft.id, saved.id);
      assert.equal(draft.version, saved.version);
      assert.equal(draft.startDate, '2026-11-10');
      assert.equal(draft.location, 'אולם');
      assert.equal(draft.title, 'קיים');
      assert.equal(me.states.at(-1)!.about.userId, self.id);
    } finally {
      me.storage.write = write;
    }
  });

  // ---------- 4. a page older than the files ----------

  test('every file says which version wrote it; a page older than that saves nothing', async () => {
    assert.equal(isNewerVersion('1.10', '1.9'), true);
    assert.equal(isNewerVersion('2', '1.9.9'), true);
    assert.equal(isNewerVersion('1.1', '1.1.0'), false);
    assert.equal(isNewerVersion('1.0.5', '1.1'), false);
    assert.equal(isNewerVersion(undefined, '1.1'), false);
    // Files stamped '1.2' (before VERSION took the full x.y.z form) and pages at '1.2.0' are the same version.
    assert.equal(isNewerVersion('1.2', '1.2.0'), false);
    assert.equal(isNewerVersion('1.2.0', '1.2'), false);
    assert.equal(isNewerVersion('1.2.1', '1.2'), true);
    assert.equal(isNewerVersion('1.2', VERSION), false);

    await admin('POST', '/api/events', sample({ title: 'גרסה' }));
    assert.equal((await lib.readFile(SETTINGS_FILE)).siteVersion ?? VERSION, VERSION);
    const eventsFile = fileOf({ unitId: 'U-ROOT' }, await admin('GET', '/api/units'));
    assert.equal((await lib.readFile(eventsFile)).siteVersion, VERSION);

    // A later version wrote the settings.
    const settings = await lib.readFile(SETTINGS_FILE);
    await lib.writeFile(SETTINGS_FILE, { ...settings, siteVersion: '99.0', somethingNew: [1, 2] });
    const old = lib.browser();
    await old.login('admin');
    assert.equal((await old('GET', '/api/health')).newVersion, true);
    assert.ok((await old('GET', '/api/events')).length > 0, 'viewing goes on');
    await assert.rejects(old('POST', '/api/events', sample({ title: 'לא יישמר' })), status(409, /^הועלתה גרסה חדשה – יש לרענן/));
    await assert.rejects(old('PUT', '/api/settings', { siteName: 'שם' }), status(409, /^הועלתה גרסה חדשה/));
    const background = lib.browser({ background: true });
    await background.login('admin');
    await assert.rejects(background('POST', '/api/events', sample({ title: 'גם לא ברקע' })), status(409, /^הועלתה גרסה חדשה/));
    assert.deepEqual((await lib.readFile(SETTINGS_FILE)).somethingNew, [1, 2], 'what the later version added is still there');

    // Files from before the version was kept load and save as always.
    const { siteVersion, somethingNew, ...before } = await lib.readFile(SETTINGS_FILE);
    await lib.writeFile(SETTINGS_FILE, before);
    const events = await lib.readFile(eventsFile);
    delete events.siteVersion;
    await lib.writeFile(eventsFile, events);
    const page = lib.browser();
    await page.login('admin');
    assert.equal((await page('GET', '/api/health')).newVersion, undefined);
    await page('POST', '/api/events', sample({ title: 'אחרי' }));
    assert.equal((await lib.readFile(eventsFile)).siteVersion, VERSION);
  });

  // ---------- 5. the recycle bin ----------

  test('a deleted event goes to the recycle bin of whoever deleted it, and only they see and restore it', async () => {
    const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
    const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
    await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
    await admin('POST', '/api/users', { username: 'team', fullName: 'עורך צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
    await admin('POST', '/api/users', { username: 'hr-editor', fullName: 'עורכת משאבי אנוש', password: PASSWORD, role: EDITOR, unitId: hr.id });
    const login = async (username: string, background = false) => {
      const visitor = lib.browser({ background });
      await visitor.login(username);
      return visitor;
    };
    const opsEditor = await login('ops');
    const teamEditor = await login('team');
    const hrEditor = await login('hr-editor');
    const binOf = async (api: any) => (await api('GET', '/api/deleted')).map((record: any) => record.event.title).sort();

    const event = await teamEditor('POST', '/api/events', sample({ title: 'של הצוות', unitId: team.id, location: 'חדר 4', internal: true }));
    // Deleted by the editor of the unit above.
    await opsEditor('DELETE', `/api/events/${event.id}`);
    assert.deepEqual(await binOf(opsEditor), ['של הצוות']);
    const [record] = await opsEditor('GET', '/api/deleted');
    assert.equal(record.deletedBy, 'ops');
    assert.deepEqual(record.event, event, 'the whole event, as it was');
    // Nobody else sees it: not the unit beneath (whose event it was), another branch, an administrator, or a visitor.
    assert.deepEqual(await binOf(teamEditor), []);
    assert.deepEqual(await binOf(hrEditor), []);
    assert.deepEqual(await binOf(admin), []);
    await assert.rejects(lib.browser()('GET', '/api/deleted'), status(401));
    for (const other of [teamEditor, hrEditor, admin]) {
      await assert.rejects(other('POST', `/api/deleted/${event.id}/restore`), status(404));
    }
    await assert.rejects(lib.browser()('POST', `/api/deleted/${event.id}/restore`), status(401));

    // Restored as it was, with the same id; the change log says so.
    const restored = await opsEditor('POST', `/api/deleted/${event.id}/restore`);
    assert.deepEqual(restored, event);
    // (An event as read carries its updater's full name too - never saved; see namesOf.)
    assert.deepEqual(await admin('GET', `/api/events/${event.id}`), { ...event, updatedByName: 'עורך צוות', createdByName: 'עורך צוות' });
    assert.deepEqual(await binOf(opsEditor), []);
    const changes = await admin('GET', '/api/changes?internal=1');
    assert.equal(changes[0].action, 'שחזור');
    assert.equal(changes[0].eventId, event.id);
    // Restoring again (as a save cut short and made again would) adds nothing.
    await opsEditor('POST', `/api/deleted/${event.id}/restore`);
    assert.equal((await admin('GET', '/api/events?internal=1')).filter((e: any) => e.id === event.id).length, 1);

    // In the background too: shown at once, saved as its maker.
    const quick = await login('ops', true);
    await quick('DELETE', `/api/events/${event.id}`);
    await quick.database.settled();
    await quick('POST', `/api/deleted/${event.id}/restore`);
    await quick.database.settled();
    assert.ok(quick.states.every((state) => !state.failed));
    assert.ok(await admin('GET', `/api/events/${event.id}`));

    // An administrator's bulk deletion goes to the administrator's bin.
    const a = await admin('POST', '/api/events', sample({ title: 'א', unitId: hr.id }));
    const b = await admin('POST', '/api/events', sample({ title: 'ב', unitId: hr.id }));
    await admin('POST', '/api/events/delete-many', { ids: [a.id, b.id] });
    assert.deepEqual(await binOf(admin), ['א', 'ב']);
    assert.deepEqual(await binOf(hrEditor), []);

    // An event deleted, then its unit: it cannot come back without the unit.
    const gone = await admin('POST', '/api/units', { name: 'זמנית', parentId: 'U-ROOT', color: '#123456' });
    const orphan = await admin('POST', '/api/events', sample({ title: 'של הזמנית', unitId: gone.id }));
    await admin('DELETE', `/api/events/${orphan.id}`);
    await admin('DELETE', `/api/units/${gone.id}`);
    assert.ok((await binOf(admin)).includes('של הזמנית'));
    await assert.rejects(admin('POST', `/api/deleted/${orphan.id}/restore`), status(400, /המסגרת של המופע נמחקה/));
    assert.ok((await binOf(admin)).includes('של הזמנית'), 'still in the bin');

    // A category deleted since: a clear refusal. A status deleted since: the first status instead.
    const category = await admin('POST', '/api/categories', { name: 'זמנית', color: '#654321' });
    const byCategory = await admin('POST', '/api/events', sample({ title: 'בקטגוריה', categoryId: category.id }));
    await admin('DELETE', `/api/events/${byCategory.id}`);
    await admin('DELETE', `/api/categories/${category.id}`);
    await assert.rejects(admin('POST', `/api/deleted/${byCategory.id}/restore`), status(400, /הקטגוריה של המופע נמחקה/));
    const temporary = await admin('POST', '/api/statuses', { name: 'זמני', strike: false, order: 9 });
    const byStatus = await admin('POST', '/api/events', sample({ title: 'בסטטוס', status: 'זמני' }));
    await admin('DELETE', `/api/events/${byStatus.id}`);
    await admin('DELETE', `/api/statuses/${temporary.id}`);
    assert.equal((await admin('POST', `/api/deleted/${byStatus.id}/restore`)).status, 'מתוכנן');

    // An editor whose reach no longer covers the event cannot restore it.
    const moved = await opsEditor('POST', '/api/events', sample({ title: 'הועבר', unitId: ops.id }));
    await opsEditor('DELETE', `/api/events/${moved.id}`);
    const opsUser = (await admin('GET', '/api/users')).find((user: any) => user.username === 'ops');
    await admin('PUT', `/api/users/${opsUser.id}`, { unitId: hr.id });
    await assert.rejects(opsEditor('POST', `/api/deleted/${moved.id}/restore`), status(403));
    await admin('PUT', `/api/users/${opsUser.id}`, { unitId: ops.id });

    // A new username takes the bin along.
    await admin('PUT', `/api/users/${opsUser.id}`, { username: 'ops2' });
    const renamed = await login('ops2');
    assert.deepEqual(await binOf(renamed), ['הועבר']);
  });

  test('events deleted with their unit or layer skip the bin; nothing goes to a new file named for a deleted unit', async () => {
    const parent = await admin('POST', '/api/units', { name: 'אגף ניסוי', parentId: 'U-ROOT', color: '#123456' });
    const leaf = await admin('POST', '/api/units', { name: 'מדור ניסוי', parentId: parent.id, color: '#123456' });
    const top = await admin('POST', '/api/units', { name: 'עליונה בודדת', parentId: 'U-ROOT', color: '#123456' });
    const layer = await admin('POST', '/api/layers', { name: 'שכבת ניסוי', color: '#8250df', kind: 'מופעים' });
    const inLeaf = await admin('POST', '/api/events', sample({ title: 'של המדור', unitId: leaf.id }));
    const inTop = await admin('POST', '/api/events', sample({ title: 'של העליונה', unitId: top.id }));
    const inLayer = await admin('POST', '/api/events', sample({ title: 'של השכבה', unitId: '', layerId: layer.id }));
    // Deleted on its own first: in the bin, and stays there once its unit is gone.
    const alone = await admin('POST', '/api/events', sample({ title: 'נמחק לבד', unitId: leaf.id }));
    await admin('DELETE', `/api/events/${alone.id}`);
    const filesBefore = new Set(await fs.readdir(lib.dataDir));
    await admin('DELETE', `/api/units/${leaf.id}?withEvents=1`);
    await admin('DELETE', `/api/units/${top.id}?withEvents=1`);
    await admin('DELETE', `/api/layers/${layer.id}?withEvents=1`);
    const created = (await fs.readdir(lib.dataDir)).filter((name) => !filesBefore.has(name) && name.startsWith('calendar-events-'));
    assert.deepEqual(created, []);
    const settings = await lib.readFile(SETTINGS_FILE);
    assert.ok(!settings.eventFiles.some((name: string) => name.includes(leaf.id)));
    const binIds = (await admin('GET', '/api/deleted')).map((record: any) => record.event.id);
    for (const event of [inLeaf, inTop, inLayer]) assert.ok(!binIds.includes(event.id), `${event.title} is not in the bin`);
    assert.ok(binIds.includes(alone.id));
    // Still written to the change log.
    const deletions = (await admin('GET', '/api/changes')).filter((change: any) => change.action === 'מחיקה').map((change: any) => change.eventId);
    for (const event of [inLeaf, inTop, inLayer]) assert.ok(deletions.includes(event.id));
  });

  test('a deletion approved on request goes to the bin of the editor who asked for it, who may restore it', async () => {
    const unit = await admin('POST', '/api/units', { name: 'נעולים', parentId: 'U-ROOT', color: '#111111' });
    await admin('POST', '/api/users', { username: 'locked-editor', fullName: 'עורך נעולים', password: PASSWORD, role: EDITOR, unitId: unit.id });
    const editor = lib.browser();
    await editor.login('locked-editor');
    const event = await admin('POST', '/api/events', sample({ title: 'נעול', unitId: unit.id, locked: true }));
    const request = await editor('POST', '/api/requests', { targetId: event.id, action: 'מחיקה', note: '' });
    await admin('POST', `/api/requests/${request.id}/approve`, {});
    const [record] = await editor('GET', '/api/deleted');
    assert.equal(record.event.id, event.id);
    assert.equal(record.deletedBy, 'locked-editor');
    assert.ok(!(await admin('GET', '/api/deleted')).some((candidate: any) => candidate.event.id === event.id), 'not in the approver\'s bin');
    // Restored by the editor, as it was (still locked).
    const restored = await editor('POST', `/api/deleted/${event.id}/restore`);
    assert.deepEqual(restored, event);
    // Restoring still checks the editor's reach: another branch cannot.
    const other = await admin('POST', '/api/units', { name: 'ענף אחר', parentId: 'U-ROOT', color: '#222222' });
    const second = await admin('POST', '/api/events', sample({ title: 'נעול שני', unitId: unit.id, locked: true }));
    const asked = await editor('POST', '/api/requests', { targetId: second.id, action: 'מחיקה', note: '' });
    await admin('POST', `/api/requests/${asked.id}/approve`, {});
    const editorUser = (await admin('GET', '/api/users')).find((user: any) => user.username === 'locked-editor');
    await admin('PUT', `/api/users/${editorUser.id}`, { unitId: other.id });
    await assert.rejects(editor('POST', `/api/deleted/${second.id}/restore`), status(403));
  });

  test('the recycle bin keeps an event for 30 days, then lets it go', async () => {
    const units = await admin('GET', '/api/units');
    const name = fileOf({ unitId: 'U-ROOT' }, units);
    const file = await lib.readFile(name);
    const old = { ...sample({ title: 'ישן מדי' }), id: 'E-old', layerId: '', startTime: '', endTime: '', location: '', description: '',
      status: 'מתוכנן', showInGraph: false, blockedUnits: '', locked: false, createdBy: 'admin', createdAt: '', updatedBy: 'admin', updatedAt: '', version: 1 };
    file.deleted = [
      ...(file.deleted ?? []),
      { event: old, deletedBy: 'admin', deletedAt: new Date(Date.now() - 31 * DAY).toISOString() },
      { event: { ...old, id: 'E-recent', title: 'עדיין כאן' }, deletedBy: 'admin', deletedAt: new Date(Date.now() - 29 * DAY).toISOString() },
    ];
    await lib.writeFile(name, file);
    const page = lib.browser();
    await page.login('admin');
    const titles = (await page('GET', '/api/deleted')).map((record: any) => record.event.title);
    assert.ok(!titles.includes('ישן מדי'));
    assert.ok(titles.includes('עדיין כאן'));
    await assert.rejects(page('POST', '/api/deleted/E-old/restore'), status(404));
    // The next save into the file drops it.
    await page('POST', '/api/events', sample({ title: 'שמירה' }));
    const ids = (await lib.readFile(name)).deleted.map((record: any) => record.event.id);
    assert.ok(!ids.includes('E-old'));
    assert.ok(ids.includes('E-recent'));
  });

  // ---------- 7. "internal" in the change log ----------

  test('the first edit of an event saved before "internal" existed does not list "למי מוצג" (formerly "פנימי") as changed', async () => {
    const event = await admin('POST', '/api/events', sample({ title: 'אירוע ותיק' }));
    const name = fileOf(event, await admin('GET', '/api/units'));
    const file = await lib.readFile(name);
    file.events = file.events.map((candidate: any) => {
      if (candidate.id !== event.id) return candidate;
      const { internal, ...older } = candidate;
      return older;
    });
    await lib.writeFile(name, file);
    const page = lib.browser();
    await page.login('admin');
    // The form sends every field, internal: false among them.
    await page('PUT', `/api/events/${event.id}`, { ...event, title: 'אירוע ותיק שעודכן', internal: false, version: event.version });
    const [change] = await page('GET', '/api/changes');
    assert.equal(change.eventId, event.id);
    assert.deepEqual(change.changed, ['כותרת']);

    // The same rule on its own.
    const data: any = { changes: [], users: [] };
    const { internal, ...before } = event;
    recordChange(data, 'admin', 'עדכון', before, { ...event, internal: false });
    recordChange(data, 'admin', 'עדכון', before, { ...event, internal: true });
    // Who the event is shown to is one field, "למי מוצג" (package B; entries saved earlier say "פנימי").
    assert.deepEqual(data.changes.map((entry: any) => entry.changed), [[], ['למי מוצג']]);
  });
});

// ---------- 6. restoring a backup ----------

test('restoring a backup brings back statuses too, and keeps the units that users belong to', async () => {
  const lib = await library();
  try {
    const admin = lib.browser();
    await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
    // The first save of the day keeps a backup of the data as it was (here: as set up).
    await admin('POST', '/api/events', sample({ title: 'אחרי הגיבוי' }));
    const [backup] = await admin('GET', '/api/backups');
    const statuses = await admin('GET', '/api/statuses');
    const planned = statuses.find((candidate: any) => candidate.name === 'מתוכנן');
    await admin('PUT', `/api/statuses/${planned.id}`, { name: 'בתכנון' });
    await admin('POST', '/api/statuses', { name: 'חדש', strike: false, order: 9 });
    const parent = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT', color: '#222222' });
    const unit = await admin('POST', '/api/units', { name: 'מדור', parentId: parent.id, color: '#333333' });
    const lonely = await admin('POST', '/api/units', { name: 'בלי משתמשים', parentId: 'U-ROOT', color: '#444444' });
    await admin('POST', '/api/users', { username: 'editor', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: unit.id });

    await admin('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    assert.deepEqual((await admin('GET', '/api/statuses')).map((candidate: any) => candidate.name), statuses.map((candidate: any) => candidate.name));
    const units = (await admin('GET', '/api/units')).map((candidate: any) => candidate.id);
    assert.ok(units.includes(unit.id) && units.includes(parent.id), 'the editor\'s unit stays, with the unit above it');
    assert.ok(!units.includes(lonely.id), 'a unit nobody belongs to goes back to how the backup has it');
    const editor = lib.browser();
    await editor.login('editor');
    assert.ok(await editor('POST', '/api/events', sample({ title: 'עדיין עובד', unitId: unit.id, status: 'מתוכנן' })));
  } finally {
    await lib.close();
  }
});

// ---------- 8. closing forms ----------

test('a form closes at once when nothing changed, and asks first when something did', () => {
  const asked: string[] = [];
  let closed = 0;
  const close = () => void (closed += 1);
  confirmClose(false, close, (question) => (asked.push(question), false));
  assert.deepEqual([closed, asked.length], [1, 0], 'unchanged: closed without asking');
  confirmClose(true, close, (question) => (asked.push(question), false));
  assert.deepEqual([closed, asked], [1, [DISCARD_QUESTION]], 'changed and not agreed: stays open');
  confirmClose(true, close, () => true);
  assert.equal(closed, 2, 'changed and agreed: closed');
  assert.equal(DISCARD_QUESTION, 'לסגור בלי לשמור?');
});
