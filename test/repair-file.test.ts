// SharePoint version only: while an events file is damaged, a system administrator can restore that
// file alone from a backup ("ייבוא וגיבוי"). The file is written anew from the backup's events that
// belong in it today; every other file stays exactly as it is, and the file's own change log,
// requests and recycle bin do not come back. Copies that lack the file are refused, and so is a
// backup with nothing to bring back.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { Backend } from '../client/src/files/backend.ts';
import { Database, LAYERS_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import {
  EDITOR, PARTIAL_COPY, REPAIR_CONFIRM, REPAIR_DONE, REPAIR_EMPTY, REPAIR_NOT_DAMAGED, REPAIR_PARTIAL, REPAIR_TITLE,
} from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { LAYER_EVENTS } from '../client/src/types.ts';
import { folderSite, PASSWORD } from './sites.ts';

const ROOT_FILE = 'calendar-events-U-ROOT.txt';
const day = { startDate: '2027-03-01', endDate: '2027-03-01', categoryId: 'C-EVENT' };

const refusedWith = (status: number, message: string) => (error: any) => error?.message === message && error?.status === status;
const titles = (events: any[]) => events.map((event) => event.title).sort();

/**
 * הארגון (U-ROOT) with צוות beneath it - their events in calendar-events-U-ROOT.txt - a second top
 * unit, אחרת, with a file of its own, and an events layer; an event in each. An editor of צוות.
 */
async function setUp() {
  const site = await folderSite();
  const { admin } = site;
  const team = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT' });
  const other = await admin('POST', '/api/units', { name: 'אחרת', parentId: '' });
  const layer = await admin('POST', '/api/layers', { name: 'אירועים', color: '', kind: LAYER_EVENTS });
  const inTeam = await admin('POST', '/api/events', { ...day, title: 'בצוות', unitId: team.id });
  const inOther = await admin('POST', '/api/events', { ...day, title: 'באחרת', unitId: other.id });
  const inLayer = await admin('POST', '/api/events', { ...day, title: 'בשכבה', unitId: '', layerId: layer.id });
  await admin('POST', '/api/users', { username: 'dana', fullName: 'דנה', password: PASSWORD, role: EDITOR, unitId: team.id });
  const otherFile = `calendar-events-${other.id.replace(/[^A-Za-z0-9_-]/g, '_')}.txt`;
  const storage = new FolderStorage(site.folderUrl!);
  const put = (name: string, text: string) => storage.write(name, text);
  const raw = (name: string) => fs.readFile(path.join(site.dataDir!, name), 'utf8');
  /** Keeps a manual copy now, and gives its name. */
  async function keepCopy() {
    const api = admin.reopen();
    const before = new Set((await api('GET', '/api/backups')).map((backup: any) => backup.name));
    await api('POST', '/api/backups');
    return (await api('GET', '/api/backups')).find((backup: any) => !before.has(backup.name)).name as string;
  }
  /** A browser of its own, with its storage at hand, signed in as the administrator. */
  async function browser() {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const folder = new FolderStorage(site.folderUrl!);
    const backend = new Backend(new Database(folder), session, 4, true);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    await api('POST', '/api/auth/login', { username: 'admin', password: PASSWORD });
    return Object.assign(api, { storage: folder });
  }
  return { site, admin, team, other, layer, inTeam, inOther, inLayer, otherFile, put, raw, keepCopy, browser };
}

const repairUrl = (name: string, file: string) => `/api/backups/${encodeURIComponent(name)}/repair/${encodeURIComponent(file)}`;

describe('restoring one damaged events file alone from a backup (SharePoint version)', () => {
  test('the texts', () => {
    assert.equal(REPAIR_TITLE(['הארגון']), 'שחזור המופעים של מסגרת הארגון בלבד מגיבוי');
    assert.equal(REPAIR_TITLE(null), 'שחזור המופעים של השכבות בלבד מגיבוי');
    assert.equal(REPAIR_EMPTY(['הארגון']), 'אין בגיבוי הזה מופעים של מסגרת הארגון');
    assert.equal(REPAIR_EMPTY(null), 'אין בגיבוי הזה מופעים של השכבות');
    assert.equal(
      REPAIR_CONFIRM(['הארגון', 'צוות'], 3),
      'לשחזר מהגיבוי הזה את המופעים של מסגרת הארגון ומסגרת צוות (3 מופעים)? רק הם ייכתבו מחדש, וכל שאר הנתונים יישארו כמו שהם עכשיו. '
        + 'לא יחזרו: שינויים בהם שנעשו אחרי הגיבוי, מופעים של מסגרות שנמחקו מאז, ויומן השינויים, הבקשות וסל המחזור של מסגרת הארגון ומסגרת צוות.',
    );
    assert.equal(
      REPAIR_CONFIRM(null, 1),
      'לשחזר מהגיבוי הזה את המופעים של השכבות (מופע אחד)? רק הם ייכתבו מחדש, וכל שאר הנתונים יישארו כמו שהם עכשיו. '
        + 'לא יחזרו: שינויים בהם שנעשו אחרי הגיבוי, מופעים של שכבות שנמחקו מאז, ויומן השינויים, הבקשות וסל המחזור של השכבות.',
    );
    assert.equal(REPAIR_DONE(['הארגון'], 2), 'המופעים של מסגרת הארגון שוחזרו מהגיבוי (2 מופעים). המצב שלפני השחזור נשמר ברשימה.');
    for (const text of [REPAIR_TITLE(['x']), REPAIR_EMPTY(['x', 'y']), REPAIR_CONFIRM(['x', 'a', 'b', 'c'], 2), REPAIR_PARTIAL(['x']), REPAIR_NOT_DAMAGED, REPAIR_DONE(['x'], 1)]) {
      assert.equal(text.includes('יחידה'), false);
    }
  });

  test('writes only the damaged file, from the backup; every other file stays byte for byte; the notice goes', async () => {
    const s = await setUp();
    try {
      // In the backup: the team's event, a deleted one (in the bin), a pending request, log lines.
      const gone = await s.admin('POST', '/api/events', { ...day, title: 'נמחק', unitId: s.team.id });
      await s.admin('DELETE', `/api/events/${gone.id}`);
      const dana = s.site.visitor();
      await dana.login('dana');
      await dana('POST', '/api/requests', { subject: 'מסגרת', note: '', action: 'הוספה', changes: { name: 'חדשה', parentId: s.team.id } });
      const before = JSON.parse(await s.raw(ROOT_FILE));
      assert.ok(before.changes.length && before.requests.length && before.deleted.length);
      const copy = await s.keepCopy();
      // Since the backup: the other branch and the layer change; a second event in the team.
      await s.admin('POST', '/api/events', { ...day, title: 'עוד באחרת', unitId: s.other.id });
      await s.admin('PUT', `/api/events/${s.inLayer.id}`, { title: 'בשכבה אחרי', version: s.inLayer.version });
      await s.admin('POST', '/api/events', { ...day, title: 'אחרי הגיבוי', unitId: s.team.id });
      await s.put(ROOT_FILE, '{not json');

      const otherBefore = await s.raw(s.otherFile);
      const layersBefore = await s.raw(LAYERS_FILE);
      const admin = s.admin.reopen();
      assert.deepEqual(await admin('GET', repairUrl(copy, ROOT_FILE)), { events: 1 });
      assert.deepEqual(await admin('POST', repairUrl(copy, ROOT_FILE)), { events: 1 });

      assert.equal(await s.raw(s.otherFile), otherBefore);
      assert.equal(await s.raw(LAYERS_FILE), layersBefore);
      const repaired = JSON.parse(await s.raw(ROOT_FILE));
      assert.deepEqual(repaired.events.map((event: any) => event.title), ['בצוות']);
      // Its change log, requests and recycle bin do not come back.
      assert.deepEqual(repaired.changes, []);
      assert.deepEqual(repaired.requests, []);
      assert.deepEqual(repaired.deleted, []);

      const visitor = s.site.visitor();
      assert.equal('damaged' in (await visitor('GET', '/api/health')), false);
      assert.deepEqual(titles(await visitor('GET', '/api/events')), ['באחרת', 'בצוות', 'בשכבה אחרי', 'עוד באחרת']);
      // A safety copy was kept first, saying it lacks the damaged file; a line in the diagnostics.
      const listed = await s.admin.reopen()('GET', '/api/backups');
      const safety = listed.find((backup: any) => backup.label === `המצב שלפני שחזור${PARTIAL_COPY([['הארגון', 'צוות']])}`);
      assert.deepEqual(safety.partial, [ROOT_FILE]);
      assert.ok((admin.backend as any).ctx.database.storage.log.some((line: string) => line.includes(`repair: ${ROOT_FILE}`)));
    } finally {
      await s.site.close();
    }
  });

  test('events of the backup already in another file, or of a unit deleted since, do not come back', async () => {
    const s = await setUp();
    try {
      const doomed = await s.admin('POST', '/api/units', { name: 'תימחק', parentId: s.team.id });
      await s.admin('POST', '/api/events', { ...day, title: 'בנמחקת', unitId: doomed.id });
      const copy = await s.keepCopy();
      // Moved to the other branch since; the unit deleted with its events.
      await s.admin('PUT', `/api/events/${s.inTeam.id}`, { unitId: s.other.id, version: s.inTeam.version });
      await s.admin('POST', '/api/events', { ...day, title: 'עוד בצוות', unitId: s.team.id });
      await s.admin('DELETE', `/api/units/${doomed.id}?withEvents=1`);
      await s.put(ROOT_FILE, JSON.stringify({ items: [] }));
      const admin = s.admin.reopen();
      // Nothing of the backup's is left to bring back.
      assert.deepEqual(await admin('GET', repairUrl(copy, ROOT_FILE)), { events: 0 });
      await assert.rejects(admin('POST', repairUrl(copy, ROOT_FILE)), refusedWith(409, REPAIR_EMPTY(['הארגון', 'צוות'])));
      assert.equal(await s.raw(ROOT_FILE), JSON.stringify({ items: [] }));
      assert.deepEqual(titles(await s.site.visitor()('GET', '/api/events')), ['באחרת', 'בצוות', 'בשכבה']);
    } finally {
      await s.site.close();
    }
  });

  test('a backup with no events for the file is refused, and the file stays as it is', async () => {
    const s = await setUp();
    try {
      await s.admin('DELETE', `/api/events/${s.inTeam.id}`);
      const copy = await s.keepCopy();
      await s.put(ROOT_FILE, '<html>');
      const admin = s.admin.reopen();
      assert.deepEqual(await admin('GET', repairUrl(copy, ROOT_FILE)), { events: 0 });
      await assert.rejects(admin('POST', repairUrl(copy, ROOT_FILE)), refusedWith(409, REPAIR_EMPTY(['הארגון', 'צוות'])));
      assert.equal(await s.raw(ROOT_FILE), '<html>');
      assert.equal((await admin('GET', '/api/health')).damaged.length, 1);
    } finally {
      await s.site.close();
    }
  });

  test('a copy kept while the file was damaged lacks it: refused', async () => {
    const s = await setUp();
    try {
      await s.put(ROOT_FILE, '{not json');
      const copy = await s.keepCopy();
      const admin = s.admin.reopen();
      assert.deepEqual((await admin('GET', '/api/backups')).find((backup: any) => backup.name === copy).partial, [ROOT_FILE]);
      const no = refusedWith(409, REPAIR_PARTIAL(['הארגון', 'צוות']));
      assert.equal(REPAIR_PARTIAL(['הארגון', 'צוות']), 'הגיבוי הזה נשמר בלי המופעים של מסגרת הארגון ומסגרת צוות, ואי אפשר לשחזר אותם ממנו.');
      await assert.rejects(admin('GET', repairUrl(copy, ROOT_FILE)), no);
      await assert.rejects(admin('POST', repairUrl(copy, ROOT_FILE)), no);
      assert.equal(await s.raw(ROOT_FILE), '{not json');
    } finally {
      await s.site.close();
    }
  });

  test('a file that is not damaged is not restored this way', async () => {
    const s = await setUp();
    try {
      const copy = await s.keepCopy();
      const before = await s.raw(ROOT_FILE);
      const admin = s.admin.reopen();
      await assert.rejects(admin('GET', repairUrl(copy, ROOT_FILE)), refusedWith(409, REPAIR_NOT_DAMAGED));
      await assert.rejects(admin('POST', repairUrl(copy, s.otherFile)), refusedWith(409, REPAIR_NOT_DAMAGED));
      assert.equal(await s.raw(ROOT_FILE), before);
      await assert.rejects(admin('POST', repairUrl('calendar-copy-nothing.txt', ROOT_FILE)), (error: any) => error?.status === 404);
    } finally {
      await s.site.close();
    }
  });

  test('the layers file: its events come back, but not those of a layer deleted since', async () => {
    const s = await setUp();
    try {
      const spare = await s.admin('POST', '/api/layers', { name: 'תימחק', color: '', kind: LAYER_EVENTS });
      await s.admin('POST', '/api/events', { ...day, title: 'בשכבה שתימחק', unitId: '', layerId: spare.id });
      const copy = await s.keepCopy();
      await s.admin('DELETE', `/api/layers/${spare.id}?withEvents=1`);
      await s.put(LAYERS_FILE, 'garbage');
      const rootBefore = await s.raw(ROOT_FILE);
      const otherBefore = await s.raw(s.otherFile);
      const admin = s.admin.reopen();
      assert.deepEqual(await admin('POST', repairUrl(copy, LAYERS_FILE)), { events: 1 });
      assert.deepEqual(JSON.parse(await s.raw(LAYERS_FILE)).events.map((event: any) => event.title), ['בשכבה']);
      assert.equal(await s.raw(ROOT_FILE), rootBefore);
      assert.equal(await s.raw(s.otherFile), otherBefore);
      assert.equal('damaged' in (await s.site.visitor()('GET', '/api/health')), false);
    } finally {
      await s.site.close();
    }
  });

  test('with two damaged files, only the one chosen is written', async () => {
    const s = await setUp();
    try {
      const copy = await s.keepCopy();
      await s.put(ROOT_FILE, '{not json');
      await s.put(LAYERS_FILE, 'garbage');
      await s.admin.reopen()('POST', repairUrl(copy, ROOT_FILE));
      assert.equal(await s.raw(LAYERS_FILE), 'garbage');
      assert.deepEqual((await s.site.visitor()('GET', '/api/health')).damaged, [{ file: LAYERS_FILE, unit: null, units: null }]);
      assert.deepEqual(titles(await s.site.visitor()('GET', '/api/events')), ['באחרת', 'בצוות']);
    } finally {
      await s.site.close();
    }
  });

  test('only a system administrator: an editor and a visitor not signed in are refused', async () => {
    const s = await setUp();
    try {
      const copy = await s.keepCopy();
      await s.put(ROOT_FILE, '{not json');
      const dana = s.site.visitor();
      await dana.login('dana');
      const stranger = s.site.visitor();
      for (const who of [dana, stranger]) {
        await assert.rejects(who('GET', repairUrl(copy, ROOT_FILE)), (error: any) => error?.status === 401 || error?.status === 403);
        await assert.rejects(who('POST', repairUrl(copy, ROOT_FILE)), (error: any) => error?.status === 401 || error?.status === 403);
      }
      assert.equal(await s.raw(ROOT_FILE), '{not json');
    } finally {
      await s.site.close();
    }
  });

  test('cut short after the file was written and made again: no event twice, and the copy is recorded once', async () => {
    const s = await setUp();
    try {
      const copy = await s.keepCopy();
      await s.put(ROOT_FILE, '{not json');
      const admin = await s.browser();
      const { write } = admin.storage;
      let cut = false;
      admin.storage.write = async (name: string, text: string, etag?: string | null) => {
        const outcome = await write.call(admin.storage, name, text, etag);
        if (name === ROOT_FILE && !cut) {
          cut = true;
          throw new StorageError('no answer', 0, true);
        }
        return outcome;
      };
      assert.deepEqual(await admin('POST', repairUrl(copy, ROOT_FILE)), { events: 1 });
      assert.ok(cut);
      assert.deepEqual(JSON.parse(await s.raw(ROOT_FILE)).events.map((event: any) => event.title), ['בצוות']);
      const settings = JSON.parse(await s.raw(SETTINGS_FILE));
      assert.equal(settings.backups.filter((backup: any) => backup.label?.startsWith('המצב שלפני שחזור')).length, 1);
    } finally {
      await s.site.close();
    }
  });
});
