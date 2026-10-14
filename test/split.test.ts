// The data of the version without a server, split into several files in the SharePoint folder:
// which file holds what, that editors of different branches do not save into the same file, that
// the files stay right when events and units move, and the update from the single file of the
// earlier versions.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database, LAYERS_FILE, LEGACY_COPY, LEGACY_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import { ApiError } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';

const PASSWORD = 'test-password-1';
const EDITOR = 'עורך מסגרת';

async function library(options = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-split-'));
  const server = createFakeSharePoint({ dataDir, options });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const folderUrl = `http://127.0.0.1:${(server.address() as any).port}${encodeURI(FOLDER)}`;

  function browser() {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const backend = new Backend(new Database(new FolderStorage(folderUrl)), session, 4, true);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, { login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }) });
  }

  const file = async (name: string) => {
    const text = await fs.readFile(path.join(dataDir, name), 'utf8').catch(() => null);
    return text === null ? null : JSON.parse(text);
  };
  const titlesIn = async (name: string) => ((await file(name))?.events ?? []).map((event: any) => event.title).sort();

  return {
    dataDir,
    folderUrl,
    browser,
    file,
    titlesIn,
    write: (name: string, content: unknown) => fs.writeFile(path.join(dataDir, name), JSON.stringify(content)),
    /** Saves a file through the library, as a browser would (so its version mark changes). */
    put: (name: string, content: unknown) => new FolderStorage(folderUrl).write(name, JSON.stringify(content)),
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

const refused = (status: number) => (error: unknown) =>
  (error instanceof ApiError || error instanceof StorageError) && error.status === status;
const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };
const eventsFile = (unitId: string) => `calendar-events-${unitId}.txt`;

describe('the data split into files', () => {
  let lib: Awaited<ReturnType<typeof library>>;
  let admin: ReturnType<typeof lib.browser>;
  // הארגון > מבצעים > (צפון, דרום); הארגון > משאבי אנוש (nothing beneath it)
  const units: Record<string, string> = {};

  before(async () => {
    lib = await library();
    admin = lib.browser();
    await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
    units.ops = (await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' })).id;
    units.north = (await admin('POST', '/api/units', { name: 'צפון', parentId: units.ops, color: '#e16f24' })).id;
    units.south = (await admin('POST', '/api/units', { name: 'דרום', parentId: units.ops, color: '#bf8700' })).id;
    units.hr = (await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' })).id;
    for (const name of ['north', 'hr']) {
      await admin('POST', '/api/users', { username: `${name}-editor`, fullName: name, password: PASSWORD, role: EDITOR, unitId: units[name] });
    }
  });
  after(() => lib.close());

  test('each event is kept in the file of the nearest unit with units beneath it; layers apart', async () => {
    const layer = await admin('POST', '/api/layers', { name: 'חיצוני', color: '#8250df', kind: 'מופעים' });
    await admin('POST', '/api/events', { ...day, title: 'של הארגון', unitId: 'U-ROOT' });
    await admin('POST', '/api/events', { ...day, title: 'של משאבי אנוש', unitId: units.hr });
    await admin('POST', '/api/events', { ...day, title: 'של מבצעים', unitId: units.ops });
    await admin('POST', '/api/events', { ...day, title: 'של צפון', unitId: units.north });
    await admin('POST', '/api/events', { ...day, title: 'חיצוני', layerId: layer.id });

    assert.deepEqual(await lib.titlesIn(eventsFile('U-ROOT')), ['של הארגון', 'של משאבי אנוש']);
    assert.deepEqual(await lib.titlesIn(eventsFile(units.ops)), ['של מבצעים', 'של צפון']);
    assert.deepEqual(await lib.titlesIn(LAYERS_FILE), ['חיצוני']);
    // The settings hold no events, and name every events file.
    const settings = await lib.file(SETTINGS_FILE);
    assert.equal(settings.events, undefined);
    assert.deepEqual(settings.eventFiles, [LAYERS_FILE, eventsFile(units.ops), eventsFile('U-ROOT')].sort());
    // The change log goes with the events.
    assert.deepEqual((await lib.file(eventsFile(units.ops))).changes.map((change: any) => change.title).sort(), ['של מבצעים', 'של צפון']);

    // Everyone sees it all as one.
    const all = await lib.browser()('GET', '/api/events?from=2026-11-01&to=2026-11-30');
    assert.equal(all.length, 5);
    assert.equal((await admin('GET', '/api/changes')).length, 5);
  });

  test('editors of different branches save into different files, at the same moment', async () => {
    const north = lib.browser();
    await north.login('north-editor');
    const hr = lib.browser();
    await hr.login('hr-editor');
    const settingsBefore = (await lib.file(SETTINGS_FILE)).revision;
    const rootBefore = (await lib.file(eventsFile('U-ROOT'))).revision;
    const opsBefore = (await lib.file(eventsFile(units.ops))).revision;

    await Promise.all([
      north('POST', '/api/events', { ...day, title: 'צפון במקביל', unitId: units.north }),
      hr('POST', '/api/events', { ...day, title: 'משאבי אנוש במקביל', unitId: units.hr }),
    ]);
    // One save each, into its own file; the settings were not touched.
    assert.equal((await lib.file(eventsFile(units.ops))).revision, opsBefore + 1);
    assert.equal((await lib.file(eventsFile('U-ROOT'))).revision, rootBefore + 1);
    assert.equal((await lib.file(SETTINGS_FILE)).revision, settingsBefore);
    assert.ok((await lib.titlesIn(eventsFile(units.ops))).includes('צפון במקביל'));
    assert.ok((await lib.titlesIn(eventsFile('U-ROOT'))).includes('משאבי אנוש במקביל'));
  });

  test('an event moved to another branch moves to its file', async () => {
    const moved = (await admin('GET', '/api/events')).find((event: any) => event.title === 'של צפון');
    await admin('PUT', `/api/events/${moved.id}`, { ...moved, unitId: units.hr });
    assert.ok(!(await lib.titlesIn(eventsFile(units.ops))).includes('של צפון'));
    assert.ok((await lib.titlesIn(eventsFile('U-ROOT'))).includes('של צפון'));
    assert.equal((await admin('GET', '/api/events')).filter((event: any) => event.id === moved.id).length, 1);
    // And back, to keep the rest of the tests as they were.
    const now = (await admin('GET', `/api/events/${moved.id}`));
    await admin('PUT', `/api/events/${moved.id}`, { ...now, unitId: units.north });
  });

  test('a move cut short between its two files shows the event once, and the next save tidies up', async () => {
    // As if the browser closed after writing the new file and before the old one: the event is in
    // both, the newer copy in the ops file.
    const ops = await lib.file(eventsFile(units.ops));
    const root = await lib.file(eventsFile('U-ROOT'));
    const event = root.events.find((candidate: any) => candidate.title === 'של הארגון');
    ops.events.push({ ...event, unitId: units.ops, title: 'של הארגון (הועבר)', version: event.version + 1 });
    await lib.put(eventsFile(units.ops), ops);

    const viewer = lib.browser();
    const copies = (await viewer('GET', '/api/events')).filter((candidate: any) => candidate.id === event.id);
    assert.deepEqual(copies.map((copy: any) => copy.title), ['של הארגון (הועבר)']);

    // Any save into the old file leaves the stale copy out.
    await admin('POST', '/api/events', { ...day, title: 'עוד אחד', unitId: 'U-ROOT' });
    assert.ok(!(await lib.file(eventsFile('U-ROOT'))).events.some((candidate: any) => candidate.id === event.id));
    assert.equal((await viewer('GET', '/api/events')).filter((candidate: any) => candidate.id === event.id).length, 1);
  });

  test('a top unit has a file of its own, holding only its own events (and those of units with nothing beneath)', async () => {
    const settings = await lib.file(SETTINGS_FILE);
    assert.ok(settings.eventFiles.includes(eventsFile('U-ROOT')));
    // A second top unit, with a branch: each has its own file.
    const other = await admin('POST', '/api/units', { name: 'ארגון שני', parentId: '', color: '#123456' });
    const branch = await admin('POST', '/api/units', { name: 'ענף', parentId: other.id, color: '#123456' });
    await admin('POST', '/api/events', { ...day, title: 'של הארגון השני', unitId: other.id });
    await admin('POST', '/api/events', { ...day, title: 'של הענף', unitId: branch.id });
    assert.deepEqual(await lib.titlesIn(eventsFile(other.id)), ['של הארגון השני', 'של הענף']);
    assert.ok(!(await lib.titlesIn(eventsFile('U-ROOT'))).includes('של הארגון השני'));
  });

  test('looking for changes costs one request, however many files there are', async () => {
    let requests = 0;
    const counting: typeof fetch = (...args) => {
      requests += 1;
      return fetch(...args);
    };
    const folderUrl = (lib as any).folderUrl as string;
    const database = new Database(new FolderStorage(folderUrl, counting));
    await database.read(true);
    requests = 0;
    await database.read(true);
    assert.equal(requests, 1, 'only the list of files with their version marks');
    assert.ok((await lib.file(SETTINGS_FILE)).eventFiles.length >= 4);
  });

  test('when a unit gets units beneath it, its events move to a file of its own', async () => {
    assert.ok((await lib.titlesIn(eventsFile('U-ROOT'))).includes('של משאבי אנוש'));
    await admin('POST', '/api/units', { name: 'גיוס', parentId: units.hr, color: '#2da44e' });
    assert.ok(!(await lib.titlesIn(eventsFile('U-ROOT'))).includes('של משאבי אנוש'));
    assert.ok((await lib.titlesIn(eventsFile(units.hr))).includes('של משאבי אנוש'));
    assert.ok((await lib.file(SETTINGS_FILE)).eventFiles.includes(eventsFile(units.hr)));
    // Nothing was lost or doubled on the way.
    const titles = (await lib.browser()('GET', '/api/events')).map((event: any) => event.title);
    assert.equal(titles.length, new Set(titles).size);
    assert.ok(titles.includes('של משאבי אנוש'));
  });
});

describe('the update from the single data file of earlier versions', () => {
  let lib: Awaited<ReturnType<typeof library>>;

  before(async () => {
    lib = await library();
    // Made by the earlier version: one file with everything in it.
    const setup = lib.browser();
    await setup('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
    const ops = await setup('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    await setup('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
    await setup('POST', '/api/events', { ...day, title: 'ישן', unitId: ops.id });
    await setup('POST', '/api/events', { ...day, title: 'ישן של הארגון', unitId: 'U-ROOT' });
    const all = await setup('GET', '/api/events');
    const users = (await lib.file(SETTINGS_FILE)).users;
    for (const name of await fs.readdir(lib.dataDir)) await fs.rm(path.join(lib.dataDir, name));
    await lib.write(LEGACY_FILE, {
      format: 1, revision: 7, writes: [], events: all.map(({ layerId, ...event }: any) => event),
      units: [{ id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#1f6feb', order: 1 }, ops],
      categories: [{ id: 'C-EVENT', name: 'אירוע', color: '#1f6feb' }], users, changes: [], backups: [],
      settings: { pinTopUnits: false },
    });
  });
  after(() => lib.close());

  test('until an administrator splits it, the site can be viewed but not saved to', async () => {
    const viewer = lib.browser();
    assert.equal((await viewer('GET', '/api/health')).split, true);
    assert.equal((await viewer('GET', '/api/events')).length, 2);
    const editor = lib.browser();
    await editor.login('ops');
    await assert.rejects(editor('POST', '/api/events', { ...day, title: 'חדש', unitId: (await editor('GET', '/api/units'))[1].id }), refused(409));
    await assert.rejects(editor('POST', '/api/split'), refused(403));
  });

  test('splitting keeps everything, keeps a copy of the old file, and stops the old version from saving into it', async () => {
    const admin = lib.browser();
    await admin.login('admin');
    const before = await admin('GET', '/api/events');
    await admin('POST', '/api/split');

    assert.equal((await admin('GET', '/api/health')).split, false);
    assert.deepEqual(await lib.browser()('GET', '/api/events'), before);
    assert.equal((await lib.file(SETTINGS_FILE)).users.length, 2);
    assert.equal((await lib.file(LEGACY_COPY)).events.length, 2);
    // The old file is now a note an earlier version cannot read as data.
    assert.equal((await lib.file(LEGACY_FILE)).events, undefined);

    // Saving works again, into the new files.
    const editor = lib.browser();
    await editor.login('ops');
    const ops = (await editor('GET', '/api/units')).find((unit: any) => unit.name === 'מבצעים');
    await editor('POST', '/api/events', { ...day, title: 'חדש', unitId: ops.id });
    assert.ok((await lib.titlesIn(eventsFile('U-ROOT'))).includes('חדש'));
    // Splitting again does nothing.
    await admin('POST', '/api/split');
    assert.equal((await lib.browser()('GET', '/api/events')).length, 3);
  });
});
