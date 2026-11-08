// SharePoint version only: the data panel of "ייבוא וגיבוי" (each data file's size, events, last
// save, revision and site version) and "בדיקת תקינות", which reads the files as they are and only
// reports: empty or damaged files, the same event twice, events and users whose מסגרת, layer or
// category is gone, and - only when the folder can be listed - files nothing points to. Last, a
// growth test: five years of events in the stand-in SharePoint, read and saved within a set time.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database, LAYERS_FILE, LEGACY_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import { checkHealth, type HealthInput, type RawFile } from '../client/src/files/health.ts';
import { EDITOR, NO_PROBLEMS, UNUSED_NOT_CHECKED } from '../client/src/files/rules.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { KEPT_CHANGES, KEPT_CHANGES_MS } from '../client/src/files/dataModel.ts';
import { HOLIDAYS, LAYER_EVENTS } from '../client/src/types.ts';
import { VERSION } from '../client/src/version.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';

const PASSWORD = 'test-password-1';
const DAY = 24 * 60 * 60 * 1000;

async function library(options: Record<string, unknown> = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-data-health-'));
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
  const admin = browser();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  /** Writes a file through the stand-in SharePoint (so that its version mark changes, as a real save would). */
  const put = (name: string, text: string) => new FolderStorage(folderUrl).write(name, text);
  const readJson = async (name: string) => JSON.parse(await fs.readFile(path.join(dataDir, name), 'utf8'));
  /** Every file's name and content, to show that something changed nothing. */
  const snapshot = async () => {
    const names = (await fs.readdir(dataDir)).sort();
    return Promise.all(names.map(async (name) => [name, await fs.readFile(path.join(dataDir, name), 'utf8')]));
  };
  return {
    admin, browser, put, readJson, snapshot, dataDir,
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

const statusOf = (expected: number) => (error: any) => error.status === expected;

// ---------- the health check itself ----------

const SETTINGS = {
  users: [
    { id: 'A', username: 'admin', fullName: 'מנהל', role: 'מנהל מערכת', unitId: '' },
    { id: 'B', username: 'dana', fullName: 'דנה לוי', role: EDITOR, unitId: 'U-OPS' },
  ],
  units: [{ id: 'U-ROOT', parentId: '' }, { id: 'U-OPS', parentId: 'U-ROOT' }],
  categories: [{ id: 'C-EVENT' }],
  layers: [{ id: 'L-H', kind: HOLIDAYS }, { id: 'L-V', kind: LAYER_EVENTS }],
  backups: [{ name: 'calendar-copy-2026-11-01T10-00-00-ab12.txt', beforeRestore: true }],
  eventFiles: ['calendar-events-U-ROOT.txt', LAYERS_FILE],
};

const ev = (id: string, fields: Record<string, unknown> = {}) => ({
  id, title: `מופע ${id}`, startDate: '2026-11-07', endDate: '2026-11-07', unitId: 'U-OPS', layerId: '', categoryId: 'C-EVENT', status: 'מתוכנן', ...fields,
});

function input(overrides: { settings?: Partial<RawFile>; root?: unknown[]; layers?: unknown[]; files?: RawFile[]; listed?: string[] | null } = {}): HealthInput {
  return {
    settings: { name: SETTINGS_FILE, state: 'ok', content: SETTINGS, ...overrides.settings },
    files: overrides.files ?? [
      { name: 'calendar-events-U-ROOT.txt', state: 'ok', content: { events: overrides.root ?? [ev('E1')] } },
      { name: LAYERS_FILE, state: 'ok', content: { events: overrides.layers ?? [] } },
    ],
    listed: overrides.listed === undefined ? [SETTINGS_FILE, 'calendar-events-U-ROOT.txt', LAYERS_FILE] : overrides.listed,
  };
}

const texts = (report: ReturnType<typeof checkHealth>) => report.findings.map((finding) => finding.text);

describe('health check - the findings (SharePoint version)', () => {
  test('sound data: no findings, and unused files were looked for', () => {
    const report = checkHealth(input());
    assert.deepEqual(report.findings, []);
    assert.equal(report.unusedChecked, true);
    assert.equal(NO_PROBLEMS, 'לא נמצאו בעיות');
  });

  test('an empty, damaged or unreadable events file is reported; a listed file that was never written is not', () => {
    const report = checkHealth(input({
      files: [
        { name: 'calendar-events-U-ROOT.txt', state: 'empty' },
        { name: 'calendar-events-U-A.txt', state: 'damaged' },
        { name: 'calendar-events-U-B.txt', state: 'ok', content: { notEvents: true } },
        { name: 'calendar-events-U-C.txt', state: 'unreadable', error: 'הקריאה מ-SharePoint נכשלה (500)' },
        { name: LAYERS_FILE, state: 'missing' },
      ],
    }));
    assert.deepEqual(texts(report), [
      'הקובץ calendar-events-U-ROOT.txt ריק (0 בתים).',
      'הקובץ calendar-events-U-A.txt פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.',
      'הקובץ calendar-events-U-B.txt פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.',
      'לא ניתן היה לקרוא את הקובץ calendar-events-U-C.txt: הקריאה מ-SharePoint נכשלה (500)',
    ]);
    assert.ok(report.findings.every((finding) => !finding.eventId));
  });

  test('the settings file missing, empty or damaged is reported, and nothing is checked against it', () => {
    for (const [state, text] of [
      ['missing', 'קובץ ההגדרות calendar-settings.txt חסר בתיקייה.'],
      ['empty', 'קובץ ההגדרות calendar-settings.txt ריק (0 בתים).'],
      ['damaged', 'קובץ ההגדרות calendar-settings.txt פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.'],
    ] as const) {
      const report = checkHealth(input({ settings: { state, content: undefined }, root: [ev('E1', { unitId: 'U-GONE' })] }));
      assert.deepEqual(texts(report), [text], state);
    }
  });

  test('the same event in two files is one calm line; twice in one file is reported too; each opens the event', () => {
    const twice = ev('TWICE', { title: 'ישיבה', startDate: '2027-01-05' });
    const report = checkHealth(input({
      files: [
        { name: 'calendar-events-U-ROOT.txt', state: 'ok', content: { events: [ev('MOVED', { title: 'כנס' }), twice, twice] } },
        { name: 'calendar-events-U-OTHER.txt', state: 'ok', content: { events: [ev('MOVED', { title: 'כנס' })] } },
      ],
    }));
    assert.deepEqual(report.findings, [
      {
        text: 'המופע "כנס" (07/11/2026) שמור ביותר מקובץ אחד (calendar-events-U-ROOT.txt, calendar-events-U-OTHER.txt). '
          + 'זה קורה כשהעברה של מופע בין קבצים נקטעה. האתר מציג אותו פעם אחת, והשמירה הבאה בקובץ שממנו הועבר תסדר זאת.',
        eventId: 'MOVED',
      },
      { text: 'המופע "ישיבה" (05/01/2027) מופיע פעמיים בקובץ calendar-events-U-ROOT.txt.', eventId: 'TWICE' },
    ]);
  });

  test('events whose מסגרת, layer or category is gone; a holidays day needs no category, an events-layer event does', () => {
    const report = checkHealth(input({
      root: [ev('NO-UNIT', { unitId: 'U-GONE' }), ev('NO-CAT', { categoryId: 'C-GONE' }), ev('BOTH', { unitId: 'U-GONE', categoryId: '' })],
      layers: [
        ev('HOLIDAY', { unitId: '', layerId: 'L-H', categoryId: '' }),
        ev('NO-LAYER', { unitId: '', layerId: 'L-GONE', categoryId: '' }),
        ev('LAYER-NO-CAT', { unitId: '', layerId: 'L-V', categoryId: '' }),
        ev('LAYER-OK', { unitId: '', layerId: 'L-V' }),
      ],
    }));
    assert.deepEqual(report.findings, [
      { text: 'המופע "מופע NO-UNIT" (07/11/2026) שייך למסגרת שאינה קיימת.', eventId: 'NO-UNIT' },
      { text: 'למופע "מופע NO-CAT" (07/11/2026) יש קטגוריה שאינה קיימת.', eventId: 'NO-CAT' },
      { text: 'המופע "מופע BOTH" (07/11/2026) שייך למסגרת שאינה קיימת.', eventId: 'BOTH' },
      { text: 'למופע "מופע BOTH" (07/11/2026) יש קטגוריה שאינה קיימת.', eventId: 'BOTH' },
      { text: 'המופע "מופע NO-LAYER" (07/11/2026) שייך לשכבה שאינה קיימת.', eventId: 'NO-LAYER' },
      { text: 'למופע "מופע LAYER-NO-CAT" (07/11/2026) יש קטגוריה שאינה קיימת.', eventId: 'LAYER-NO-CAT' },
    ]);
  });

  test('an event whose status is not in the list is reported; holidays days have none; an empty list means the defaults', () => {
    const events = {
      root: [ev('OK'), ev('NO-STATUS', { status: 'נדחה' }), ev('BLANK', { status: '' }), ev('OLD', { status: undefined })],
      layers: [
        ev('HOLIDAY', { unitId: '', layerId: 'L-H', categoryId: '', status: '' }),
        ev('LAYER-NO-STATUS', { unitId: '', layerId: 'L-V', status: 'נדחה' }),
        ev('NO-LAYER', { unitId: '', layerId: 'L-GONE', status: 'נדחה' }),
      ],
    };
    const expected = [
      { text: 'למופע "מופע NO-STATUS" (07/11/2026) יש סטטוס שאינו קיים.', eventId: 'NO-STATUS' },
      { text: 'למופע "מופע BLANK" (07/11/2026) יש סטטוס שאינו קיים.', eventId: 'BLANK' },
      { text: 'למופע "מופע OLD" (07/11/2026) יש סטטוס שאינו קיים.', eventId: 'OLD' },
      { text: 'למופע "מופע LAYER-NO-STATUS" (07/11/2026) יש סטטוס שאינו קיים.', eventId: 'LAYER-NO-STATUS' },
      { text: 'המופע "מופע NO-LAYER" (07/11/2026) שייך לשכבה שאינה קיימת.', eventId: 'NO-LAYER' },
    ];
    // No statuses list (an old file) and an empty one both mean the default statuses.
    assert.deepEqual(checkHealth(input(events)).findings, expected);
    assert.deepEqual(checkHealth(input({ ...events, settings: { content: { ...SETTINGS, statuses: [] } } })).findings, expected);
    // A list of its own replaces the defaults.
    const own = { ...SETTINGS, statuses: [{ id: 'S-1', name: 'נדחה', order: 1 }] };
    assert.deepEqual(texts(checkHealth(input({ root: [ev('PLANNED'), ev('MOVED', { status: 'נדחה' })], settings: { content: own } }))), [
      'למופע "מופע PLANNED" (07/11/2026) יש סטטוס שאינו קיים.',
    ]);
  });

  test('a user whose מסגרת is gone is reported; an administrator without a מסגרת is not', () => {
    const settings = { ...SETTINGS, users: [...SETTINGS.users, { id: 'C', username: 'yossi', fullName: 'יוסי כהן', role: EDITOR, unitId: 'U-GONE' }] };
    const report = checkHealth(input({ settings: { content: settings } }));
    assert.deepEqual(report.findings, [{ text: 'המשתמש "יוסי כהן" (yossi) משויך למסגרת שאינה קיימת.' }]);
  });

  test('unused files: an events file not named and a copy not in the backups list; nothing else in the folder', () => {
    const report = checkHealth(input({
      listed: [
        SETTINGS_FILE, 'calendar-events-U-ROOT.txt', LAYERS_FILE, 'calendar.html', 'calendar-backup-2026-11-01.txt',
        'calendar-data.txt', 'calendar-data-before-split.txt', 'calendar-probe.txt', 'notes.txt', 'calendar-events-old.xlsx',
        'calendar-copy-2026-11-01T10-00-00-ab12.txt', // listed in the backups: in use
        'calendar-events-U-OLD.txt', 'calendar-copy-2026-10-01T09-00-00-zz99.txt', 'calendar-before-restore-2026-10-02T09-00-00-yy88.txt',
      ],
    }));
    assert.deepEqual(texts(report), [
      'הקובץ calendar-before-restore-2026-10-02T09-00-00-yy88.txt אינו בשימוש: הוא אינו ברשימת הגיבויים.',
      'הקובץ calendar-copy-2026-10-01T09-00-00-zz99.txt אינו בשימוש: הוא אינו ברשימת הגיבויים.',
      'הקובץ calendar-events-U-OLD.txt אינו בשימוש: הוא אינו ברשימת קובצי המופעים, והאתר אינו קורא אותו.',
    ]);
  });

  test('without a listing of the folder, unused files are not looked for, and the report says so', () => {
    const report = checkHealth(input({ listed: null }));
    assert.deepEqual(report.findings, []);
    assert.equal(report.unusedChecked, false);
    assert.match(UNUSED_NOT_CHECKED, /לא בוצעה/);
  });
});

// ---------- through the site, on the stand-in SharePoint ----------

describe('data panel and health check through the site (SharePoint version)', () => {
  test('the panel lists each data file with its size, events, last save, revision and version', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      await admin('POST', '/api/events', { title: 'כנס', startDate: '2027-03-03', endDate: '2027-03-03', unitId: ops.id, categoryId: 'C-EVENT' });
      await admin('POST', '/api/events', { title: 'ישיבה', startDate: '2027-03-04', endDate: '2027-03-04', unitId: ops.id, categoryId: 'C-EVENT' });
      const panel = await admin('GET', '/api/diagnostics/files');
      assert.equal(panel.listed, true);
      const settings = await lib.readJson(SETTINGS_FILE);
      assert.deepEqual(panel.files.map((file: any) => file.name), [SETTINGS_FILE, ...settings.eventFiles]);
      const first = panel.files[0];
      assert.equal(first.events, null);
      assert.equal(first.revision, settings.revision);
      assert.equal(first.siteVersion, VERSION);
      const root = panel.files.find((file: any) => file.name === 'calendar-events-U-ROOT.txt');
      const onDisk = await fs.stat(path.join(lib.dataDir, 'calendar-events-U-ROOT.txt'));
      assert.equal(root.state, 'ok');
      assert.equal(root.events, 2);
      assert.equal(root.size, onDisk.size);
      assert.ok(Date.parse(root.modified) > Date.now() - 60_000);
      assert.equal(root.revision, (await lib.readJson('calendar-events-U-ROOT.txt')).revision);
      // No layer event yet: the layers file was never written.
      const layers = panel.files.find((file: any) => file.name === LAYERS_FILE);
      assert.deepEqual(layers, { name: LAYERS_FILE, state: 'missing', size: null, modified: '', events: 0, revision: null, siteVersion: '' });
    } finally {
      await lib.close();
    }
  });

  test('without REST, sizes and save times are still had, file by file', async () => {
    const lib = await library({ rest: false });
    try {
      await lib.admin('POST', '/api/events', { title: 'כנס', startDate: '2027-03-03', endDate: '2027-03-03', unitId: 'U-ROOT', categoryId: 'C-EVENT' });
      const panel = await lib.admin('GET', '/api/diagnostics/files');
      assert.equal(panel.listed, false);
      const root = panel.files.find((file: any) => file.name === 'calendar-events-U-ROOT.txt');
      assert.equal(root.size, (await fs.stat(path.join(lib.dataDir, 'calendar-events-U-ROOT.txt'))).size);
      assert.ok(root.modified);
      assert.equal(root.events, 1);
    } finally {
      await lib.close();
    }
  });

  test('only an administrator: an editor is refused, and so is a visitor who is not logged in', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      await admin('POST', '/api/users', { username: 'dana', fullName: 'דנה לוי', password: PASSWORD, role: EDITOR, unitId: ops.id });
      const editor = lib.browser();
      await editor.login('dana');
      // An editor of the top מסגרת, above everything, is still not an administrator.
      await admin('POST', '/api/users', { username: 'top', fullName: 'ראש', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
      const top = lib.browser();
      await top.login('top');
      const visitor = lib.browser();
      for (const url of ['/api/diagnostics/files', '/api/diagnostics/health']) {
        await assert.rejects(editor('GET', url), statusOf(403));
        await assert.rejects(top('GET', url), statusOf(403));
        await assert.rejects(visitor('GET', url), statusOf(401));
      }
    } finally {
      await lib.close();
    }
  });

  test('the check finds what was left in the folder, changes nothing, and still runs with a damaged events file', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
      const moved = await admin('POST', '/api/events', { title: 'כנס', startDate: '2027-03-03', endDate: '2027-03-03', unitId: team.id, categoryId: 'C-EVENT' });
      await admin('POST', '/api/events', { title: 'ישיבה', startDate: '2027-03-04', endDate: '2027-03-04', unitId: 'U-ROOT', categoryId: 'C-EVENT' });
      assert.deepEqual(await admin('GET', '/api/diagnostics/health'), { findings: [], unusedChecked: true });

      // A move between files that was cut short: the event is in the top file too.
      const opsFile = `calendar-events-${ops.id}.txt`;
      const root = await lib.readJson('calendar-events-U-ROOT.txt');
      root.events.push((await lib.readJson(opsFile)).events.find((event: any) => event.id === moved.id));
      await lib.put('calendar-events-U-ROOT.txt', JSON.stringify(root));
      await lib.put('calendar-events-U-LEFTOVER.txt', JSON.stringify({ events: [] }));
      await lib.put('calendar-copy-2026-10-01T09-00-00-zz99.txt', '{}');
      const before = await lib.snapshot();
      const report = await admin('GET', '/api/diagnostics/health');
      assert.deepEqual(report.findings.map((finding: any) => finding.eventId ?? ''), [moved.id, '', '']);
      assert.match(report.findings[0].text, /^המופע "כנס" \(03\/03\/2027\) שמור ביותר מקובץ אחד/);
      assert.match(report.findings[1].text, /calendar-copy-2026-10-01T09-00-00-zz99\.txt אינו בשימוש/);
      assert.match(report.findings[2].text, /calendar-events-U-LEFTOVER\.txt אינו בשימוש/);
      assert.deepEqual(await lib.snapshot(), before, 'the check changes nothing');
      // The line opens the event: it is still one event on the site.
      assert.equal((await admin('GET', `/api/events/${moved.id}`)).title, 'כנס');

      // A damaged events file stops the site's own reading, but not the check.
      await lib.put(opsFile, 'not json');
      await assert.rejects(lib.browser().login('admin'));
      // A tab logged in before the damage can still run the check; a tab not logged in cannot.
      const fresh = lib.browser();
      const report2 = await admin('GET', '/api/diagnostics/health');
      assert.ok(report2.findings.some((finding: any) => finding.text === `הקובץ ${opsFile} פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.`));
      await assert.rejects(fresh('GET', '/api/diagnostics/health'), statusOf(401));
    } finally {
      await lib.close();
    }
  });

  test('before the split, the single data file of an earlier version is shown and checked - no settings file is missing', async () => {
    const lib = await library();
    try {
      const { admin } = lib;
      await admin('POST', '/api/events', { title: 'ישן', startDate: '2027-03-03', endDate: '2027-03-03', unitId: 'U-ROOT', categoryId: 'C-EVENT' });
      const settings = await lib.readJson(SETTINGS_FILE);
      const events = (await lib.readJson('calendar-events-U-ROOT.txt')).events;
      for (const name of await fs.readdir(lib.dataDir)) await fs.rm(path.join(lib.dataDir, name));
      await lib.put(LEGACY_FILE, JSON.stringify({
        format: 1, revision: 7, writes: [], users: settings.users, units: settings.units, categories: settings.categories,
        events: [...events, { ...events[0], id: 'E-ORPHAN', title: 'יתום', unitId: 'U-GONE' }], changes: [], backups: [], settings: {},
      }));
      const page = lib.browser();
      await page.login('admin');
      const panel = await page('GET', '/api/diagnostics/files');
      assert.equal(panel.files.length, 1);
      assert.equal(panel.files[0].name, LEGACY_FILE);
      assert.equal(panel.files[0].state, 'ok');
      assert.equal(panel.files[0].events, 2);
      assert.equal(panel.files[0].revision, 7);
      assert.equal(panel.files[0].size, (await fs.stat(path.join(lib.dataDir, LEGACY_FILE))).size);
      const report = await page('GET', '/api/diagnostics/health');
      assert.deepEqual(report, {
        findings: [{ text: 'המופע "יתום" (03/03/2027) שייך למסגרת שאינה קיימת.', eventId: 'E-ORPHAN' }], unusedChecked: true,
      });
    } finally {
      await lib.close();
    }
  });

  test('without REST the check says plainly that unused files were not looked for', async () => {
    const lib = await library({ rest: false });
    try {
      await lib.put('calendar-events-U-LEFTOVER.txt', JSON.stringify({ events: [] }));
      const report = await lib.admin('GET', '/api/diagnostics/health');
      assert.deepEqual(report, { findings: [], unusedChecked: false });
    } finally {
      await lib.close();
    }
  });
});

// ---------- growth: five years of data ----------

const YEARS = 5;
const EVENTS_PER_YEAR = 3000;
const TOPS = 6;
/** Change-log entries per event over its life, assumed: it is added, then edited twice. */
const CHANGES_PER_EVENT = 3;
const READ_LIMIT_MS = 20_000;
const SAVE_LIMIT_MS = 30_000;
const kb = (bytes: number) => `${Math.round(bytes / 1024)} KB`;

describe('growth: five years of data (SharePoint version)', () => {
  test(`${YEARS} years of ${EVENTS_PER_YEAR} events with descriptions and a full change log: read and saved within the set time`, async () => {
    const lib = await library();
    try {
      const settings = await lib.readJson(SETTINGS_FILE);
      const tops = Array.from({ length: TOPS }, (_, t) => ({ id: `U-T${t + 1}`, name: `מסגרת ${t + 1}`, parentId: '', color: '#cf222e', order: t + 2 }));
      const children = tops.flatMap((top, t) => [1, 2].map((c) => ({ id: `${top.id}-${c}`, name: `תת-מסגרת ${t + 1}.${c}`, parentId: top.id, color: '#cf222e', order: c })));
      const units = [...tops, ...children];
      const layers = [
        { id: 'L-H', name: 'חגים', color: '#8250df', kind: HOLIDAYS, editors: '', order: 1, icon: '' },
        { id: 'L-V', name: 'גורם חיצוני', color: '#1a7f37', kind: LAYER_EVENTS, editors: '', order: 2, icon: '' },
      ];
      const fileOfTop = (id: string) => `calendar-events-${id}.txt`;
      const description = 'תיאור המופע: מטרות, משתתפים, ציוד נדרש ונקודות לתיאום מול המסגרות השכנות. '.repeat(2);
      const now = Date.now();
      const parts = new Map<string, { events: any[]; changes: any[] }>([...tops.map((top) => [fileOfTop(top.id), { events: [], changes: [] }] as const), [LAYERS_FILE, { events: [], changes: [] }]]);
      const firstYear = new Date().getFullYear() - YEARS + 1;
      let n = 0;
      for (let year = firstYear; year < firstYear + YEARS; year++) {
        for (let i = 0; i < EVENTS_PER_YEAR; i++) {
          n += 1;
          const day = new Date(Date.UTC(year, 0, 1) + (i % 365) * DAY).toISOString().slice(0, 10);
          // One in 30 belongs to the events layer; the rest are spread over the מסגרות and their children.
          const layer = i % 30 === 0;
          const unit = units[i % units.length];
          parts.get(layer ? LAYERS_FILE : fileOfTop(unit.parentId || unit.id))!.events.push({
            id: `E-${n}`, title: `מופע מספר ${n}`, startDate: day, endDate: day, startTime: '08:00', endTime: '16:00',
            unitId: layer ? '' : unit.id, layerId: layer ? 'L-V' : '', categoryId: 'C-EVENT', location: 'אולם ראשי', description,
            status: 'מתוכנן', showInGraph: true, blockedUnits: '', locked: false, internal: false,
            createdBy: 'admin', createdAt: new Date(now - DAY).toISOString(), updatedBy: 'admin', updatedAt: new Date(now - DAY).toISOString(), version: 3,
          });
        }
        for (const [d, title] of [[`${year}-04-13`, 'פסח'], [`${year}-09-12`, 'ראש השנה'], [`${year}-09-21`, 'יום כיפור']] as const) {
          parts.get(LAYERS_FILE)!.events.push({
            id: `H-${year}-${d}`, title, startDate: d, endDate: d, startTime: '', endTime: '', unitId: '', layerId: 'L-H', categoryId: '',
            location: '', description: '', status: '', showInGraph: false, blockedUnits: '', locked: false, internal: false,
            createdBy: 'admin', createdAt: new Date(now).toISOString(), updatedBy: 'admin', updatedAt: new Date(now).toISOString(), version: 1,
          });
        }
      }
      // A full change log in every file: as many entries as a file keeps, all within the kept time.
      for (const part of parts.values()) {
        for (let i = 0; i < KEPT_CHANGES; i++) {
          const event = part.events[i % part.events.length];
          part.changes.push({
            time: new Date(now - KEPT_CHANGES_MS + DAY + (i * (KEPT_CHANGES_MS - 2 * DAY)) / KEPT_CHANGES).toISOString(),
            user: 'admin', userName: 'מנהל', internal: false, action: i % 3 ? 'עדכון' : 'יצירה', eventId: event.id, title: event.title,
            unitId: event.unitId, layerId: event.layerId, startDate: event.startDate, endDate: event.endDate,
            changed: i % 3 ? ['תיאור', 'מיקום'] : [], previousDates: null, exists: true,
          });
        }
      }
      const eventFiles = [...new Set([...settings.eventFiles, ...parts.keys()])].sort();
      for (const [name, part] of parts) {
        await lib.put(name, JSON.stringify({ ...part, requests: [], deleted: [], format: 2, revision: 1, writes: ['seed'], siteVersion: VERSION }));
      }
      await lib.put(SETTINGS_FILE, JSON.stringify({ ...settings, units: [...settings.units, ...units], layers, eventFiles, revision: settings.revision + 1 }));
      const total = [...parts.values()].reduce((sum, part) => sum + part.events.length, 0);

      // One load, by a page opened afresh.
      const page = lib.browser();
      let started = Date.now();
      await page.login('admin');
      const all = await page('GET', '/api/events?internal=1');
      const readMs = Date.now() - started;
      assert.equal(all.length, total);

      // One save of a new event.
      started = Date.now();
      await page('POST', '/api/events', { title: 'מופע חדש', startDate: `${firstYear + YEARS - 1}-06-01`, endDate: `${firstYear + YEARS - 1}-06-01`, unitId: 'U-T1-1', categoryId: 'C-EVENT' });
      const saveMs = Date.now() - started;

      // The panel counts right.
      started = Date.now();
      const panel = await page('GET', '/api/diagnostics/files');
      const panelMs = Date.now() - started;
      assert.deepEqual(panel.files.map((file: any) => file.name), [SETTINGS_FILE, ...eventFiles]);
      assert.equal(panel.files.reduce((sum: number, file: any) => sum + (file.events ?? 0), 0), total + 1);
      for (const [name, part] of parts) {
        const row = panel.files.find((file: any) => file.name === name);
        assert.equal(row.events, part.events.length + (name === fileOfTop('U-T1') ? 1 : 0), name);
        assert.equal(row.size, (await fs.stat(path.join(lib.dataDir, name))).size, name);
      }
      started = Date.now();
      const report = await page('GET', '/api/diagnostics/health');
      const checkMs = Date.now() - started;
      assert.deepEqual(report.findings, []);

      // How many days a file's KEPT_CHANGES entries last, at CHANGES_PER_EVENT entries for each event.
      const perDay = (EVENTS_PER_YEAR * CHANGES_PER_EVENT) / 365;
      const siteDays = KEPT_CHANGES / perDay;
      const topDays = KEPT_CHANGES / (perDay / TOPS);
      const sizes = panel.files.map((file: any) => `${file.name} ${file.size === null ? '-' : kb(file.size)}`);
      const totalBytes = panel.files.reduce((sum: number, file: any) => sum + (file.size ?? 0), 0);
      console.log([
        `growth test: ${total + 1} events in ${panel.files.length} files, ${kb(totalBytes)} in all`,
        ...sizes.map((line: string) => `  ${line}`),
        `  load ${readMs} ms, save ${saveMs} ms, panel ${panelMs} ms, health check ${checkMs} ms`,
        `  change log: ${KEPT_CHANGES} entries at ${perDay.toFixed(1)} a day (${CHANGES_PER_EVENT} per event, ${EVENTS_PER_YEAR} events a year)`
          + ` cover ${Math.round(siteDays)} days for the whole site in one file, ${Math.round(topDays)} days for one of ${TOPS} top מסגרות`
          + ` (each file keeps its own ${KEPT_CHANGES}, and never more than ${KEPT_CHANGES_MS / DAY} days)`,
      ].join('\n'));
      assert.ok(readMs < READ_LIMIT_MS, `load took ${readMs} ms`);
      assert.ok(saveMs < SAVE_LIMIT_MS, `save took ${saveMs} ms`);
    } finally {
      await lib.close();
    }
  });
});
