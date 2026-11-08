// SharePoint version only: SharePoint answering a file read with a page instead of the file - a
// sign-in page once the connection expired, or an error page: not JSON, and served as HTML or
// redirected to another address - is "could not be read", like no connection. The whole look
// fails, the file is never taken for damaged, and nothing is written: no save, backup or restore.
// The health check says the file could not be read, not that it is damaged; the lost-save watch
// does not take it for an overwritten change. JSON after a redirect is the file; text that is not
// JSON, served as the file (no redirect, not HTML), is a damaged file as before.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database } from '../client/src/files/database.ts';
import { UNKNOWN_OUTCOME } from '../client/src/files/rules.ts';
import { FolderStorage, SignedOutError } from '../client/src/files/storage.ts';
import { folderSite, PASSWORD } from './sites.ts';

const ROOT_FILE = 'calendar-events-U-ROOT.txt';
const day = { startDate: '2027-03-01', endDate: '2027-03-01', categoryId: 'C-EVENT' };
const SIGNED_OUT = 'ייתכן שפג תוקף החיבור ל-SharePoint; יש לרענן את העמוד.';

/** The pages; and, not pages: `redirected JSON` (the file after a redirect), `starts with <` (a damaged file). */
type Mode = 'html' | 'redirected' | 'elsewhere' | 'redirected JSON' | 'starts with <';

/** An answer in place of the file, as SharePoint might send it. */
function page(mode: Mode, url: string): Response {
  const login = new URL('/_forms/default.aspx?ReturnUrl=x', url).href;
  if (mode === 'html') return new Response('Sign in to your account', { status: 200, headers: { 'content-type': 'text/html; charset=utf-8' } });
  if (mode === 'starts with <') {
    return new Response('\uFEFF \n<!DOCTYPE html><html><body>שגיאה</body></html>', { status: 200, headers: { 'content-type': 'text/plain' } });
  }
  // Redirected (or answered from another address), not as HTML: a page unless the text is JSON.
  const text = mode === 'redirected JSON' ? JSON.stringify({ events: [] }) : '<!DOCTYPE html><html>כניסה</html>';
  const response = new Response(text, { status: 200, headers: { 'content-type': 'text/plain' } });
  Object.defineProperty(response, 'url', { value: login });
  if (mode !== 'elsewhere') Object.defineProperty(response, 'redirected', { value: true });
  return response;
}

/** Whether a request reads a file's content (not its version mark or details). */
const readsContent = (url: string, name: string) => decodeURIComponent(url).includes(name) && (url.includes('/$value') || url.includes('nocache='));

/**
 * The stand-in folder, with a trap between the site and it: while `trap.mode` is set, a read of
 * `trap.file` gets a page instead (`trap.after` reads pass first). Changes sent are counted.
 */
async function setUp() {
  const trap: { mode: Mode | null; file: string; after: number } = { mode: null, file: ROOT_FILE, after: 0 };
  const sent: string[] = [];
  const wrapFetch = (inner: typeof fetch): typeof fetch => async (input, init) => {
    const url = String(input instanceof Request ? input.url : input);
    const method = init?.method ?? 'GET';
    if (trap.mode && method !== 'GET' && method !== 'HEAD' && !url.includes('contextinfo') && !url.includes('calendar-probe')) sent.push(`${method} ${decodeURIComponent(url)}`);
    if (trap.mode && method === 'GET' && readsContent(url, trap.file)) {
      if (trap.after > 0) trap.after -= 1;
      else return page(trap.mode, url);
    }
    return inner(input, init);
  };
  const site = await folderSite({ wrapFetch });
  const team = await site.admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT' });
  const other = await site.admin('POST', '/api/units', { name: 'אחרת', parentId: '' });
  await site.admin('POST', '/api/events', { ...day, title: 'בצוות', unitId: team.id });
  await site.admin('POST', '/api/events', { ...day, title: 'באחרת', unitId: other.id });
  /** Every data file in the folder, by name (the scratch file that tests saves left out). */
  async function files() {
    const names = (await fs.readdir(site.dataDir!)).filter((name) => name !== 'calendar-probe.txt').sort();
    return new Map(await Promise.all(names.map(async (name) => [name, await fs.readFile(path.join(site.dataDir!, name), 'utf8')] as const)));
  }
  /**
   * A browser of its own through the trap, with its database at hand; with another's `memory`,
   * signed in as it is, but with nothing read yet.
   */
  function browser(watchDelays?: number[], memory = new Map<string, string>()) {
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const storage = new FolderStorage(site.folderUrl!, wrapFetch((...args) => fetch(...args)));
    const database = new Database(storage, watchDelays ? { watchDelays } : {});
    const backend = new Backend(database, session, 4, true);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    const states: boolean[] = [];
    const failures: string[] = [];
    database.onReadState((ok) => states.push(ok));
    database.onSaveState((state) => state.failed && failures.push(state.failed));
    return Object.assign(api, {
      database, storage, states, failures, memory,
      login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
    });
  }
  return { site, trap, sent, team, other, files, browser };
}

const signedOut = (error: any) => error instanceof SignedOutError && error.status === 401 && !error.network && error.message === SIGNED_OUT;
const titles = (events: any[]) => events.map((event) => event.title).sort();

describe('a sign-in or error page instead of a data file (SharePoint version)', () => {
  for (const mode of ['html', 'redirected', 'elsewhere'] as const) {
    test(`${mode}: the look fails as with no connection; the file is not damaged and nothing is written`, async () => {
      const s = await setUp();
      try {
        const admin = s.browser();
        await admin.login('admin');
        await admin('POST', '/api/backups');
        const [backup] = await admin('GET', '/api/backups');
        const before = await s.files();
        s.trap.mode = mode;

        // A visitor: the events cannot be had, the page is told the folder could not be read.
        const visitor = s.browser();
        await assert.rejects(visitor('GET', '/api/events'), signedOut);
        await assert.rejects(visitor('GET', '/api/health'), signedOut);
        assert.deepEqual(visitor.states, [false]);

        // An administrator (signed in before, opening the page now): no save - into the file or
        // another - no backup, no restore.
        const opened = () => s.browser(undefined, admin.memory);
        await assert.rejects(opened()('POST', '/api/events', { ...day, title: 'חדש', unitId: s.team.id }), signedOut);
        await assert.rejects(opened()('POST', '/api/events', { ...day, title: 'חדש', unitId: s.other.id }), signedOut);
        await assert.rejects(opened()('POST', '/api/backups'), signedOut);
        await assert.rejects(opened()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`), signedOut);
        assert.deepEqual(s.sent, []);
        assert.deepEqual(await s.files(), before);

        // Once the file can be read again, all is as it was: it was never marked damaged.
        s.trap.mode = null;
        const later = s.browser();
        assert.equal('damaged' in (await later('GET', '/api/health')), false);
        assert.deepEqual(titles(await later('GET', '/api/events')), ['באחרת', 'בצוות']);
      } finally {
        await s.site.close();
      }
    });
  }

  test('JSON after a redirect is the file itself', async () => {
    const s = await setUp();
    try {
      s.trap.mode = 'redirected JSON';
      const visitor = s.browser();
      // The trapped file answers with no events: the site reads it, as the file.
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת']);
      assert.equal('damaged' in (await visitor('GET', '/api/health')), false);
    } finally {
      await s.site.close();
    }
  });

  test('text starting with "<" served as the file (no redirect, not HTML) is a damaged file, as before', async () => {
    const s = await setUp();
    try {
      s.trap.mode = 'starts with <';
      const visitor = s.browser();
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת']);
      assert.deepEqual((await visitor('GET', '/api/health')).damaged.map((file: any) => file.file), [ROOT_FILE]);
      // The settings file so: the site stops with its own message, not "no connection".
      s.trap.file = 'calendar-settings.txt';
      await assert.rejects(s.browser()('GET', '/api/events'), (error: any) => !(error instanceof SignedOutError) && error.message === 'קובץ הנתונים אינו קריא. יש לפנות למנהל המערכת.');
    } finally {
      await s.site.close();
    }
  });

  test('the health check says the file could not be read, not that it is damaged', async () => {
    const s = await setUp();
    try {
      const admin = s.browser();
      await admin.login('admin');
      s.trap.mode = 'html';
      const { findings } = await admin('GET', '/api/diagnostics/health');
      const texts = findings.map((finding: any) => finding.text);
      assert.deepEqual(texts, [`לא ניתן היה לקרוא את הקובץ ${ROOT_FILE}: ${SIGNED_OUT}`]);
      assert.equal(texts.some((text: string) => text.includes('פגום')), false);
    } finally {
      await s.site.close();
    }
  });

  test('the settings file too: the site cannot be read, nothing is written', async () => {
    const s = await setUp();
    try {
      const before = await s.files();
      s.trap.file = 'calendar-settings.txt';
      s.trap.mode = 'redirected';
      const visitor = s.browser();
      await assert.rejects(visitor('GET', '/api/events'), signedOut);
      assert.deepEqual(visitor.states, [false]);
      assert.deepEqual(s.sent, []);
      assert.deepEqual(await s.files(), before);
    } finally {
      await s.site.close();
    }
  });

  test('read back after a write: "the save may have gone through", not a failure', async () => {
    const s = await setUp();
    try {
      const admin = s.browser();
      await admin.login('admin');
      // The file as read before (its version mark unchanged) is used for the change; the read
      // after the write gets the page.
      s.trap.mode = 'redirected';
      await assert.rejects(
        admin('POST', '/api/events', { ...day, title: 'נכתב', unitId: s.team.id }),
        (error: any) => error.message === UNKNOWN_OUTCOME,
      );
      s.trap.mode = null;
      // It did go through.
      assert.ok(titles(await s.browser()('GET', '/api/events')).includes('נכתב'));
    } finally {
      await s.site.close();
    }
  });

  test('the lost-save watch: a page while making a lost change again is "look again", not "overwritten"', async () => {
    const s = await setUp();
    try {
      const watcher = s.browser([30, 60, 90]);
      await watcher.login('admin');
      await watcher('POST', '/api/events', { ...day, title: 'נצפה', unitId: s.team.id });
      // Someone else's save replaced the file: the mark of the watched save is gone.
      const raw = new FolderStorage(s.site.folderUrl!);
      const file = JSON.parse((await raw.read(ROOT_FILE))!.text);
      await raw.write(ROOT_FILE, JSON.stringify({ ...file, writes: [] }));
      // The watch's first look reads the file and finds the mark gone; every read after it gets the page.
      s.trap.after = 1;
      s.trap.mode = 'html';
      await new Promise((resolve) => setTimeout(resolve, 400));
      assert.deepEqual(watcher.failures, []);
      assert.ok(watcher.storage.log.some((line) => line.includes('lost-save watch') && line.includes('could not be checked')));
    } finally {
      await s.site.close();
    }
  });
});
