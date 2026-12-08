// SharePoint version only: an item of the wrong shape inside a data file (an event that is null, a
// list that is not one, a title that is an object - edited by hand, say) makes the whole file
// damaged, never a technical failure of the site: an events file is left out alone (the existing
// damaged-file path: the notice, saving into it refused), the settings file stops the site with the
// Hebrew message. A settings file missing from a folder that still has the site's files stops the
// site too, instead of offering to set up a new one; a truly empty folder still offers it. And a
// failure while drawing the page shows a short message instead of a blank page (ErrorBoundary).
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { dailyBackupName, Database, LEGACY_FILE, SETTINGS_FILE, SETTINGS_MISSING, SettingsMissingError } from '../client/src/files/database.ts';
import { DamagedFileError, decode, decodeEvents, decodeSettings, UnreadableFileError } from '../client/src/files/dataDecode.ts';
import { DAMAGED_NOTICE, DAMAGED_SAVE } from '../client/src/files/rules.ts';
import { FolderStorage, SignedOutError, StorageError } from '../client/src/files/storage.ts';
import { COPY_DIAGNOSTICS, ErrorBoundary, RENDER_FAILED } from '../client/src/ErrorBoundary.ts';
import { fakeFolder, folderSite, memorySession, PASSWORD, testBackend } from './sites.ts';

const ROOT_FILE = 'calendar-events-U-ROOT.txt';
const DAMAGED_TEXT = 'קובץ הנתונים פגום. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.';
const day = { startDate: '2027-03-01', endDate: '2027-03-01', categoryId: 'C-EVENT' };
const titles = (events: any[]) => events.map((event) => event.title).sort();
const damagedError = (error: unknown) => error instanceof DamagedFileError && (error as Error).message === DAMAGED_TEXT;
const missingError = (error: unknown) => error instanceof SettingsMissingError && (error as Error).message === SETTINGS_MISSING;

/** A browser of the site on `folderUrl`, not logged in. */
function browser(folderUrl: string) {
  const backend = testBackend(new Database(new FolderStorage(folderUrl)), memorySession());
  const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
  return Object.assign(api, { login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }) });
}

/** הארגון (its events in ROOT_FILE) and a second top unit, אחרת, with a file of its own; an event in each. */
async function setUp() {
  const site = await folderSite();
  const other = await site.admin('POST', '/api/units', { name: 'אחרת', parentId: '' });
  await site.admin('POST', '/api/events', { ...day, title: 'בארגון', unitId: 'U-ROOT' });
  await site.admin('POST', '/api/events', { ...day, title: 'באחרת', unitId: other.id });
  const file = (name: string) => path.join(site.dataDir!, name);
  const raw = (name: string) => fs.readFile(file(name), 'utf8');
  const json = async (name: string) => JSON.parse(await raw(name));
  /** Writes a file through the stand-in SharePoint, as a save would (its version mark changes). */
  const put = (name: string, content: unknown) => new FolderStorage(site.folderUrl!).write(name, JSON.stringify(content));
  return { site, other, raw, json, put, file };
}

describe('an item of the wrong shape inside a file (SharePoint version)', () => {
  const event = { id: 'E-1', title: 'ישן', startDate: '2027-01-01', endDate: '2027-01-01', unitId: 'U-ROOT', categoryId: 'C-EVENT' };
  const bad: [string, Record<string, unknown>][] = [
    ['an event that is null', { events: [event, null] }],
    ['a title that is an object', { events: [{ ...event, title: { he: 'x' } }] }],
    ['a description that is a number', { events: [{ ...event, description: 5 }] }],
    ['an event without an id', { events: [{ ...event, id: undefined }] }],
    ['a link that is null', { events: [{ ...event, links: [null] }] }],
    ['a change log that is not a list', { events: [event], changes: {} }],
    ['a change that is null', { events: [event], changes: [null] }],
    ['requests that are not a list', { events: [event], requests: 'x' }],
    ['a deleted record whose event is null', { events: [event], deleted: [{ event: null, deletedAt: '2027-01-01', deletedBy: 'a' }] }],
    ['writes that are not a list', { events: [event], writes: 3 }],
  ];
  for (const [kind, content] of bad) {
    test(`events file, ${kind}: damaged`, () => {
      assert.throws(() => decodeEvents(JSON.stringify(content)), damagedError);
    });
  }

  test('an events file from an earlier version (fields missing) still reads', () => {
    const read = decodeEvents(JSON.stringify({ events: [event] }));
    assert.equal(read.events[0].title, 'ישן');
    assert.equal(read.events[0].blockedUnits, '');
    assert.deepEqual(read.changes, []);
  });

  for (const [kind, change] of [
    ['a unit that is null', (s: any) => s.units.push(null)],
    ['units that are not a list', (s: any) => { s.units = { a: 1 }; }],
    ['categories that are not a list', (s: any) => { s.categories = 'x'; }],
    ['a user whose full name is an object', (s: any) => { s.users[0].fullName = { a: 1 }; }],
    ['a layer that is null', (s: any) => { s.layers = [null]; }],
    ['an events file name that is not a text', (s: any) => s.eventFiles.push(7)],
    ['site settings that are a text', (s: any) => { s.settings = 'abc'; }],
  ] as const) {
    test(`settings file, ${kind}: damaged`, async () => {
      const s = await setUp();
      try {
        const settings = await s.json(SETTINGS_FILE);
        change(settings);
        assert.throws(() => decodeSettings(JSON.stringify(settings)), damagedError);
      } finally {
        await s.site.close();
      }
    });
  }

  test('a backup (the whole data) with an event that is null: damaged', async () => {
    const s = await setUp();
    try {
      const whole = { ...(await s.json(SETTINGS_FILE)), events: [null] };
      assert.throws(() => decode(JSON.stringify(whole)), damagedError);
    } finally {
      await s.site.close();
    }
  });

  test('an events file with a null event: only its מסגרת is left out, everyone is told, saving into it is refused', async () => {
    const s = await setUp();
    try {
      const before = await s.json(ROOT_FILE);
      const damagedText = JSON.stringify({ ...before, events: [...before.events, null] });
      await new FolderStorage(s.site.folderUrl!).write(ROOT_FILE, damagedText);
      const visitor = s.site.visitor();
      const state = await visitor('GET', '/api/health');
      assert.deepEqual(state.damaged, [{ file: ROOT_FILE, unit: 'הארגון', units: ['הארגון'] }]);
      assert.equal(DAMAGED_NOTICE(state.damaged[0].units), 'לא ניתן היה לקרוא את המופעים של מסגרת הארגון. יש לפנות למנהל המערכת.');
      assert.equal(state.setup, false);
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת']);
      const admin = s.site.admin.reopen();
      await assert.rejects(
        admin('POST', '/api/events', { ...day, title: 'חדש', unitId: 'U-ROOT' }),
        (error: any) => error?.message === DAMAGED_SAVE('הארגון') && error?.status === 409,
      );
      // Another מסגרת saves as usual; the damaged file is never written.
      await admin('POST', '/api/events', { ...day, title: 'עוד באחרת', unitId: s.other.id });
      assert.deepEqual(titles(await admin('GET', '/api/events')), ['באחרת', 'עוד באחרת']);
      assert.equal(await s.raw(ROOT_FILE), damagedText);
    } finally {
      await s.site.close();
    }
  });

  test('a settings file with a unit that is null: the site stops with the Hebrew message, and nothing is saved', async () => {
    const s = await setUp();
    try {
      const settings = await s.json(SETTINGS_FILE);
      settings.units.push(null);
      await s.put(SETTINGS_FILE, settings);
      const written = await s.raw(SETTINGS_FILE);
      const visitor = s.site.visitor();
      await assert.rejects(visitor('GET', '/api/health'), damagedError);
      await assert.rejects(visitor('GET', '/api/events'), damagedError);
      // Neither set up anew, nor saved by the administrator.
      await assert.rejects(visitor('POST', '/api/setup', { username: 'other', fullName: 'אחר', password: PASSWORD }), damagedError);
      await assert.rejects(s.site.admin.reopen()('POST', '/api/events', { ...day, title: 'חדש', unitId: s.other.id }), damagedError);
      assert.equal(await s.raw(SETTINGS_FILE), written);
    } finally {
      await s.site.close();
    }
  });

  test('a damaged or unreadable settings file is not taken for a failure to reach the folder; a real one still is', async () => {
    const s = await setUp();
    try {
      const good = await s.raw(SETTINGS_FILE);
      const storage = new FolderStorage(s.site.folderUrl!);
      const database = new Database(storage);
      const states: boolean[] = [];
      database.onReadState((ok) => states.push(ok));
      const settings = JSON.parse(good);
      settings.units.push(null);
      await s.put(SETTINGS_FILE, settings);
      await assert.rejects(database.read(true), damagedError);
      assert.deepEqual(states, [], 'damaged: no "no connection" notice');
      await fs.writeFile(s.file(SETTINGS_FILE), '{not json');
      (database as any).files.clear();
      await assert.rejects(database.read(true), UnreadableFileError);
      assert.deepEqual(states, [], 'unreadable: no "no connection" notice');

      // A real failure to reach the folder (network, or signed out of SharePoint) is still told...
      const { read, etags } = storage;
      for (const failure of [() => new StorageError('אין תקשורת עם SharePoint.', 0, true), () => new SignedOutError()]) {
        storage.read = async () => { throw failure(); };
        storage.etags = async () => { throw failure(); };
        (database as any).files.clear();
        await assert.rejects(database.read(true), StorageError);
        assert.deepEqual(states, [false]);
        // ...and reaching the folder again, even to find the file damaged, clears it.
        storage.read = read;
        storage.etags = etags;
        (database as any).files.clear();
        await assert.rejects(database.read(true), UnreadableFileError);
        assert.deepEqual(states, [false, true]);
        states.length = 0;
      }
    } finally {
      await s.site.close();
    }
  });

  test('normal files load and save as before', async () => {
    const s = await setUp();
    try {
      const visitor = s.site.visitor();
      assert.equal('damaged' in (await visitor('GET', '/api/health')), false);
      await s.site.admin.reopen()('POST', '/api/events', { ...day, title: 'שלישי', unitId: 'U-ROOT', description: 'תיאור', links: [{ url: 'https://example.org', name: 'קישור' }] });
      assert.deepEqual(titles(await s.site.visitor()('GET', '/api/events')), ['באחרת', 'בארגון', 'שלישי']);
    } finally {
      await s.site.close();
    }
  });
});

describe('the settings file missing (SharePoint version)', () => {
  for (const rest of [true, false]) {
    const how = rest ? 'listed' : 'without a listing (no REST)';
    test(`events files still in the folder (${how}): the message, no new-site setup, nothing saved`, async () => {
      const s = await setUp();
      const lib = await fakeFolder('calendar-shape-', rest ? {} : { rest: false });
      try {
        // The other מסגרת's file only: not one the site asks about by name.
        const kept = (await fs.readdir(s.site.dataDir!)).filter((name) => name.startsWith('calendar-events-') && name !== ROOT_FILE);
        assert.equal(kept.length, 1);
        for (const name of kept) await fs.copyFile(s.file(name), path.join(lib.dataDir, name));
        const visitor = browser(lib.folderUrl);
        if (!rest) {
          // Without a listing only the usual names are asked about: the top unit's file.
          await fs.copyFile(s.file(ROOT_FILE), path.join(lib.dataDir, ROOT_FILE));
        }
        await assert.rejects(visitor('GET', '/api/health'), missingError);
        await assert.rejects(visitor('GET', '/api/events'), missingError);
        await assert.rejects(visitor('POST', '/api/setup', { username: 'other', fullName: 'אחר', password: PASSWORD }), missingError);
        assert.equal(await fs.stat(path.join(lib.dataDir, SETTINGS_FILE)).catch(() => null), null);
      } finally {
        await lib.close();
        await s.site.close();
      }
    });

    test(`only a daily backup in the folder (${how}): the message, no setup`, async () => {
      const lib = await fakeFolder('calendar-shape-', rest ? {} : { rest: false });
      try {
        const now = new Date();
        const pad = (n: number) => String(n).padStart(2, '0');
        const name = dailyBackupName(`${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`);
        await fs.writeFile(path.join(lib.dataDir, name), '{}');
        await assert.rejects(browser(lib.folderUrl)('GET', '/api/health'), missingError);
        await assert.rejects(browser(lib.folderUrl)('POST', '/api/setup', { username: 'x', fullName: 'x', password: PASSWORD }), missingError);
        assert.equal(await fs.stat(path.join(lib.dataDir, SETTINGS_FILE)).catch(() => null), null);
      } finally {
        await lib.close();
      }
    });

    test(`a truly empty folder (${how}): new-site setup is still offered and works`, async () => {
      const lib = await fakeFolder('calendar-shape-', rest ? {} : { rest: false });
      try {
        const visitor = browser(lib.folderUrl);
        const state = await visitor('GET', '/api/health');
        assert.equal(state.setup, true);
        assert.equal(state.split, false);
        await visitor('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
        assert.ok(await fs.stat(path.join(lib.dataDir, SETTINGS_FILE)));
        assert.equal((await browser(lib.folderUrl)('GET', '/api/health')).setup, false);
      } finally {
        await lib.close();
      }
    });
  }

  test('after the split (the old single file is only a note): the message, not "damaged"', async () => {
    const s = await setUp();
    try {
      await fs.writeFile(s.file(LEGACY_FILE), JSON.stringify({ movedTo: SETTINGS_FILE, note: 'x' }));
      await fs.rm(s.file(SETTINGS_FILE));
      await assert.rejects(s.site.visitor()('GET', '/api/health'), missingError);
    } finally {
      await s.site.close();
    }
  });

  test('legacy mode is kept: the single data file of an earlier version, a split cut short (events files there), still asks to split', async () => {
    const s = await setUp();
    try {
      const settings = await s.json(SETTINGS_FILE);
      const events = [...(await s.json(ROOT_FILE)).events];
      await fs.writeFile(s.file(LEGACY_FILE), JSON.stringify({ ...settings, eventFiles: undefined, events, changes: [] }));
      await fs.rm(s.file(SETTINGS_FILE));
      const state = await s.site.visitor()('GET', '/api/health');
      assert.equal(state.split, true);
      assert.equal(state.setup, false);
      assert.deepEqual(titles(await s.site.visitor()('GET', '/api/events')), ['בארגון']);
    } finally {
      await s.site.close();
    }
  });

  test('the missing settings file is not taken for a failure to reach the folder', async () => {
    const lib = await fakeFolder('calendar-shape-');
    try {
      await fs.writeFile(path.join(lib.dataDir, 'calendar-layers.txt'), JSON.stringify({ events: [] }));
      const database = new Database(new FolderStorage(lib.folderUrl));
      const states: boolean[] = [];
      database.onReadState((ok) => states.push(ok));
      await assert.rejects(database.read(true), missingError);
      assert.deepEqual(states, []);
    } finally {
      await lib.close();
    }
  });
});

describe('a failure while drawing the page', () => {
  const Broken = () => {
    throw new Error('boom');
  };

  test('shows the Hebrew message (and the copy button where there is diagnostics), not a blank page', () => {
    assert.deepEqual(ErrorBoundary.getDerivedStateFromError(), { failed: true });
    assert.equal(
      RENDER_FAILED,
      'אירעה שגיאה בהצגת האתר. יש לרענן את הדף. אם השגיאה חוזרת, יש להעתיק את טקסט האבחון ולשלוח אותו למנהל המערכת.',
    );
    const boundary = new ErrorBoundary({ children: createElement(Broken), diagnostics: async () => 'diag' });
    boundary.state = { ...boundary.state, failed: true };
    const html = renderToStaticMarkup(boundary.render() as any);
    assert.ok(html.includes(RENDER_FAILED.replace(/>/g, '&gt;')));
    assert.match(html, /class="error" role="alert"/);
    assert.ok(html.includes(`<button type="button">${COPY_DIAGNOSTICS}</button>`));
    // No diagnostics (the server version): the message alone.
    const plain = new ErrorBoundary({ children: null });
    plain.state = { ...plain.state, failed: true };
    assert.ok(!renderToStaticMarkup(plain.render() as any).includes('<button'));
  });

  test('while nothing failed, the page itself is drawn', () => {
    const boundary = new ErrorBoundary({ children: createElement('p', null, 'האתר') });
    assert.equal(renderToStaticMarkup(boundary.render() as any), '<p>האתר</p>');
  });

  test('wraps the whole site', async () => {
    const main = (await fs.readFile(new URL('../client/src/main.tsx', import.meta.url), 'utf8')).replace(/\s+/g, ' ');
    assert.match(main, /<ErrorBoundary diagnostics=\{FILE_ONLY \? fetchDiagnostics : undefined\}> <App \/> <\/ErrorBoundary>/);
  });
});
