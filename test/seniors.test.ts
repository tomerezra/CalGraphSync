// SharePoint version only (user, 7.12): "ציבורי בכירים", a public event's sub-kind
// (`audience: 'seniors'`) - shown to everyone like any public event; the filter "סיווג" (four ticks:
// מקומי, משותף, ציבורי בכירים, ציבורי רגיל) shows or hides it apart from the usual public events.
// And the saved default filter: applied at every sign-in, over whatever the address carries (Chrome
// closed and opened again with the filters of last time, or a link).
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import { fileOf } from '../client/src/files/database.ts';
import { NeedsApprovalError } from '../client/src/files/approval.ts';
import { audienceMark, audienceName, isSeniors, normalizeAudience, publicKindOf, SENIORS_NAME } from '../client/src/audience.ts';

const audienceMarkOf = (event: Parameters<typeof audienceMark>[0]) => audienceMark(event, [{ id: 'X', name: 'X', parentId: '', color: '#000000', order: 1 } as any]);
import { filtersAtSignIn, type FilterChoices, toDefaultFilter } from '../client/src/defaultFilter.ts';
import { activeFilterCount, filterParams, type Filters, NO_FILTERS, readUrl } from '../client/src/filters.ts';
import { CLASS_IDS, classActive, classFilter, classHidden } from '../client/src/filterLists.ts';
import { requestLevel, shownChanges } from '../client/src/requestsList.ts';
import { type Api, EDITOR, folderSite, PASSWORD, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';
import { BAD_TYPE } from '../client/src/files/excel.ts';
import { flat, readSource } from './source.ts';
import { filterLine } from '../client/src/printHeader.ts';

const needsApproval = (error: any) => error instanceof NeedsApprovalError && error.status === 403;

/** The filters the address `search` describes, as the page reads them on opening. */
function fromAddress(search: string, fileOnly = true): Filters {
  const global = globalThis as any;
  const before = global.window;
  global.window = { location: { search } };
  try {
    return readUrl(fileOnly).filters;
  } finally {
    global.window = before;
  }
}

describe('ציבורי בכירים (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  // הארגון (U-ROOT) > אגף (A) > מחלקה (B); הארגון > אגף ב (E).
  let A: any;
  let B: any;
  let E: any;
  let layer: any;
  const users: Record<string, Api> = {};
  let day = 0;
  const dates = () => {
    day += 1;
    const date = new Date(Date.UTC(2033, 0, 1 + day * 2)).toISOString().slice(0, 10);
    return { startDate: date, endDate: date };
  };
  const event = (unitId: string, extra: Record<string, unknown> = {}) => ({ title: `מופע ${day + 1}`, ...dates(), unitId, categoryId: 'C-EVENT', ...extra });
  const titles = async (api: Api, query = '') =>
    (await api.reopen()('GET', `/api/events?from=2033-01-01&to=2033-12-31${query}`)).map((candidate: any) => candidate.title).sort();
  const editor = async (username: string, unitId: string) => {
    await admin('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId });
    const api = site.visitor();
    await api.login(username);
    users[username] = api;
    return api;
  };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    A = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
    B = await admin('POST', '/api/units', { name: 'מחלקה', parentId: A.id });
    E = await admin('POST', '/api/units', { name: 'אגף ב', parentId: 'U-ROOT' });
    layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
    await editor('aaa', A.id);
    await editor('bbb', B.id);
    await editor('eee', E.id);
  });
  after(() => site.close());

  test('saved as a sub-kind of public, kept apart from the other levels; everyone sees it, by direction', async () => {
    const seniors = await users.aaa('POST', '/api/events', event(A.id, { title: 'בכירים', internal: false, audience: 'seniors' }));
    assert.deepEqual([seniors.internal, seniors.audience], [false, 'seniors']);
    const plain = await users.aaa.reopen()('POST', '/api/events', event(A.id, { title: 'רגיל', internal: false, audience: '' }));
    assert.equal(plain.audience, undefined);
    // Never with "מקומי", nor on a layer's event.
    const internal = await users.aaa.reopen()('POST', '/api/events', event(A.id, { title: 'מקומי', internal: true, audience: 'seniors' }));
    assert.deepEqual([internal.internal, internal.audience], [true, undefined]);
    const ofLayer = await admin.reopen()('POST', '/api/events', { ...event(''), title: 'שכבה', unitId: '', layerId: layer.id, audience: 'seniors' });
    assert.equal(ofLayer.audience, undefined);
    // Who sees it: the מסגרת itself, the one beneath, the one above, another branch, an administrator, a visitor not logged in.
    for (const viewer of [users.aaa, users.bbb, users.eee, admin, site.visitor()]) {
      const seen = await titles(viewer);
      assert.ok(seen.includes('בכירים') && seen.includes('רגיל'), String(seen));
    }
    assert.ok(!(await titles(users.eee)).includes('מקומי'));
    // An edit that does not send the level keeps it; changing to "משותף" or "מקומי" drops it, and back.
    const renamed = await users.bbb.reopen()('PUT', `/api/events/${seniors.id}`, { title: 'בכירים', startDate: seniors.startDate, version: seniors.version })
      .catch((error: any) => error);
    assert.equal(renamed.status, 403, 'an editor beneath may not change the מסגרת above');
    const dragged = await users.aaa.reopen()('PUT', `/api/events/${seniors.id}`, { startDate: seniors.startDate, version: seniors.version });
    assert.equal(dragged.audience, 'seniors');
    const shared = await users.aaa.reopen()('PUT', `/api/events/${seniors.id}`, { internal: true, version: dragged.version });
    assert.deepEqual([shared.internal, shared.audience], [true, undefined]);
    const back = await users.aaa.reopen()('PUT', `/api/events/${seniors.id}`, { internal: false, audience: 'seniors', version: shared.version });
    assert.deepEqual([back.internal, back.audience], [false, 'seniors']);
    // Pure: the same rules on any object.
    assert.equal(normalizeAudience({ internal: false, audience: 'seniors' as const, layerId: 'L' }).audience, undefined);
    assert.equal(isSeniors({ internal: false, audience: 'seniors' }), true);
    assert.equal(publicKindOf({ unitId: A.id, internal: false, audience: 'seniors' }), 'seniors');
    assert.equal(publicKindOf({ unitId: A.id, internal: false }), 'public');
    assert.equal(publicKindOf({ unitId: A.id, internal: true }), null);
    assert.equal(publicKindOf({ unitId: '', layerId: 'L', internal: false }), null);
  });

  test('the filter "סיווג": the public ticks hide their own kind only; local, shared and layers go their own way', async () => {
    const day1 = dates();
    const at = (title: string, more: Record<string, unknown>) => admin.reopen()('POST', '/api/events', { title, ...day1, categoryId: 'C-EVENT', ...more });
    await at('ס-בכירים', { unitId: E.id, audience: 'seniors' });
    await at('ס-רגיל', { unitId: E.id });
    await at('ס-מקומי של ב', { unitId: B.id, internal: true });
    await at('ס-שכבה', { unitId: '', layerId: layer.id });
    const range = `&from=${day1.startDate}&to=${day1.endDate}`;
    const shown = async (api: Api, filters: Filters) =>
      (await api.reopen()('GET', `/api/events?${filterParams(filters)}${range}`)).map((candidate: any) => candidate.title).sort();
    // The start: everyone's events and one's own local ones.
    assert.deepEqual(await shown(users.bbb, NO_FILTERS), ['ס-בכירים', 'ס-מקומי של ב', 'ס-רגיל', 'ס-שכבה'].sort());
    assert.deepEqual(await shown(users.eee, NO_FILTERS), ['ס-בכירים', 'ס-רגיל', 'ס-שכבה'].sort());
    // "Only בכירים": ציבורי רגיל cleared.
    const onlySeniors = { ...NO_FILTERS, hidePublic: true };
    assert.deepEqual(await shown(users.eee, onlySeniors), ['ס-בכירים', 'ס-שכבה'].sort());
    assert.deepEqual(await shown(users.bbb, onlySeniors), ['ס-בכירים', 'ס-מקומי של ב', 'ס-שכבה'].sort(), 'one\'s own local stays');
    assert.deepEqual(await shown(site.visitor(), onlySeniors), ['ס-בכירים', 'ס-שכבה'].sort());
    // בכירים cleared: the usual ones only.
    assert.deepEqual(await shown(admin, { ...NO_FILTERS, hideSeniors: true }), ['ס-רגיל', 'ס-שכבה'].sort());
    // Both cleared, מקומי ticked: another מסגרת's local event.
    assert.deepEqual(await shown(users.eee, { ...NO_FILTERS, hideSeniors: true, hidePublic: true, local: true }), ['ס-מקומי של ב', 'ס-שכבה'].sort());
    // Blocks are looked up whatever the filter says.
    const blocking = await admin.reopen()('POST', '/api/events', { title: 'חוסם בכירים', ...dates(), categoryId: 'C-EVENT', unitId: 'U-ROOT', audience: 'seniors', blockedUnits: [E.id] });
    const blocks = await users.eee.reopen()('GET', `/api/events?blocking=1&hideSeniors=1&from=${blocking.startDate}&to=${blocking.endDate}`);
    assert.deepEqual(blocks.map((candidate: any) => candidate.title), ['חוסם בכירים']);
  });

  test('the filter in the address bar, the button and "נקה סינון"', () => {
    const filters = { ...NO_FILTERS, local: true, hidePublic: true };
    const params = filterParams(filters);
    assert.deepEqual([params.get('local'), params.get('hidePublic'), params.get('hideSeniors')], ['1', '1', null]);
    assert.deepEqual(fromAddress(`?${params}`), filters);
    // The server version knows neither tick.
    const server = fromAddress('?hidePublic=1&hideSeniors=1', false);
    assert.deepEqual([server.hidePublic, server.hideSeniors], [false, false]);
    // Each tick away from the start counts once for "נקה סינון".
    assert.equal(activeFilterCount(NO_FILTERS), 0);
    assert.equal(activeFilterCount({ ...NO_FILTERS, hideSeniors: true, hidePublic: true, local: true }), 3);
    // The panel's ticks: the start is not "active", any other state is.
    assert.deepEqual(classHidden(NO_FILTERS), ['local', 'shared']);
    assert.equal(classActive(classHidden(NO_FILTERS)), false);
    assert.equal(classActive(['local', 'shared', 'public']), true);
    assert.equal(classActive(['shared']), true);
    assert.equal(classActive([]), true);
    assert.deepEqual(classFilter(['local', 'shared', 'public']), { local: false, shared: false, hideSeniors: false, hidePublic: true });
    assert.deepEqual(classFilter(classHidden(filters)), { local: true, shared: false, hideSeniors: false, hidePublic: true });
    assert.deepEqual(CLASS_IDS, ['local', 'shared', 'seniors', 'public']);
    // The print says what is hidden.
    const names = { units: new Map(), layers: new Map(), categories: new Map() } as any;
    assert.equal(filterLine({ ...NO_FILTERS, hidePublic: true }, names), 'סיווגים מוסתרים: ציבורי רגיל');
    assert.equal(filterLine({ ...NO_FILTERS, local: true, hideSeniors: true, hidePublic: true }, names),
      'כולל מופעים מקומיים · סיווגים מוסתרים: ציבורי בכירים, ציבורי רגיל');
    assert.equal(filterLine(NO_FILTERS, names), 'ללא - כל המופעים');
  });

  test('the screens: the form offers the kind under "ציבורי" only and keeps it; the filter bar has "סיווג" instead of the two boxes', () => {
    const form = flat(readSource('EventForm.tsx'));
    assert.match(form, /\{!form\.layerId && FILE_ONLY && level === 'all' && \( <fieldset className="choices audience-choices public-kind"/);
    assert.ok(form.includes('ציבורי רגיל') && form.includes('ציבורי בכירים'));
    // The form opens an event with its kind (and "רגיל" for anything else).
    assert.ok(flat(readSource('eventFormHelpers.ts')).includes(
      "audience: internal !== true && (event.audience === 'parent' || (event.audience === 'seniors' && !layerId)) ? event.audience : '' as const",
    ));
    const bar = flat(readSource('FilterBar.tsx'));
    assert.ok(bar.includes('label="סיווג"') && bar.includes('active={classActive}'));
    assert.ok(!bar.includes('הצגת מופעים מקומיים') && !bar.includes('הצגת מופעים משותפים'));
    // The details say it in words; no mark on the board (audienceMark is unchanged for everyone's events).
    assert.ok(flat(readSource('EventDetails.tsx')).includes('isSeniors(event) && <p className="locked-line">מופע {SENIORS_NAME}</p>'));
    assert.equal(audienceMarkOf({ unitId: 'X', internal: false, audience: 'seniors' }), null);
  });

  test('a מסגרת that needs approval: בכירים needs it like public, and the request says "ציבורי בכירים"', async () => {
    const M = await admin('POST', '/api/units', { name: 'מסומנת', parentId: A.id });
    await admin('PUT', `/api/units/${M.id}/approval`, { needsApproval: true });
    const m = await editor('mmm', M.id);
    await assert.rejects(m.reopen()('POST', '/api/events', event(M.id, { audience: 'seniors' })), needsApproval);
    const asked = await m.reopen()('POST', '/api/requests', {
      subject: 'אישור', action: 'הוספה', note: '', changes: { ...event(M.id, { title: 'בכירים לאישור' }), internal: false, audience: 'seniors' },
    });
    assert.equal(asked.changes.audience, 'seniors');
    const units = await admin('GET', '/api/units');
    assert.deepEqual(shownChanges(asked, true).filter((key) => ['internal', 'audience'].includes(key)), ['audience']);
    assert.equal(requestLevel(asked, 'after', units), SENIORS_NAME);
    await users.aaa.reopen()('POST', `/api/requests/${asked.id}/approve`, {});
    const made = (await admin.reopen()('GET', '/api/events?internal=1')).find((candidate: any) => candidate.title === 'בכירים לאישור');
    assert.deepEqual([made.internal, made.audience], [false, 'seniors']);
    // From רגיל to בכירים: one field, "למי מוצג", before and after.
    const plain = await admin.reopen()('POST', '/api/events', event(M.id, { title: 'רגיל במסומנת' }));
    await assert.rejects(m.reopen()('PUT', `/api/events/${plain.id}`, { internal: false, audience: 'seniors', version: plain.version }), needsApproval);
    const change = await m.reopen()('POST', '/api/requests', {
      subject: 'אישור', action: 'עדכון', targetId: plain.id, note: '', changes: { ...plain, internal: false, audience: 'seniors' },
    });
    assert.deepEqual(change.changes, { audience: 'seniors' });
    assert.deepEqual(shownChanges(change, true), ['audience']);
    assert.deepEqual([requestLevel(change, 'before', units), requestLevel(change, 'after', units)], ['ציבורי רגיל', SENIORS_NAME]);
    assert.equal(audienceName({ unitId: M.id, internal: false, audience: 'seniors' }, units), SENIORS_NAME);
  });

  test('the change log: רגיל <-> בכירים is a change of "למי מוצג", and the entry keeps the kind', async () => {
    const made = await users.eee.reopen()('POST', '/api/events', event(E.id, { title: 'ליומן' }));
    const changed = await users.eee.reopen()('PUT', `/api/events/${made.id}`, { internal: false, audience: 'seniors', version: made.version });
    const entries = (await admin.reopen()('GET', '/api/changes')).filter((entry: any) => entry.eventId === made.id);
    const update = entries.find((entry: any) => entry.action === 'עדכון');
    assert.ok(update.changed.includes('למי מוצג'), String(update.changed));
    // Shown to everyone, like the event.
    assert.ok((await site.visitor()('GET', '/api/changes')).some((entry: any) => entry.eventId === made.id));
    const raw = JSON.parse(await fs.readFile(path.join(site.dataDir!, fileOf({ unitId: E.id }, await admin('GET', '/api/units'))), 'utf8'));
    const stored = raw.changes.filter((entry: any) => entry.eventId === made.id);
    assert.deepEqual(stored.map((entry: any) => entry.audience), [undefined, 'seniors']);
    assert.equal(changed.version, made.version + 1);
  });

  test('old files: an event without the field is "ציבורי רגיל"', async () => {
    const old = await admin.reopen()('POST', '/api/events', event(E.id, { title: 'ישן ציבורי' }));
    const file = path.join(site.dataDir!, fileOf({ unitId: E.id }, await admin.reopen()('GET', '/api/units')));
    const content = JSON.parse(await fs.readFile(file, 'utf8'));
    content.events = content.events.map((candidate: any) => (candidate.id === old.id ? (({ audience, internal, ...older }) => older)(candidate) : candidate));
    await fs.writeFile(file, JSON.stringify(content));
    const range = `&from=${old.startDate}&to=${old.endDate}`;
    const listed = async (query: string) => (await users.bbb.reopen()('GET', `/api/events?${query}${range}`)).some((candidate: any) => candidate.id === old.id);
    assert.equal(await listed(''), true);
    assert.equal(await listed('hideSeniors=1'), true);
    assert.equal(await listed('hidePublic=1'), false);
  });

  test('Excel: "ציבורי בכירים" / "ציבורי רגיל" out and in; the older words are read too', async () => {
    const out = await admin.reopen()('POST', '/api/events', { title: 'לייצוא', startDate: '2033-09-01', endDate: '2033-09-01', unitId: A.id, categoryId: 'C-EVENT', audience: 'seniors' });
    await admin.reopen()('POST', '/api/events', { title: 'רגיל לייצוא', startDate: '2033-09-01', endDate: '2033-09-01', unitId: A.id, categoryId: 'C-EVENT' });
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.reopen().backend!.exportFile({ from: '2033-09-01', to: '2033-09-01', units: [A.id], layers: [] }));
    const sheet = workbook.getWorksheet('מופעים')!;
    const typeOf = new Map<string, unknown>();
    sheet.eachRow((row, number) => {
      if (number > 1) typeOf.set(String(row.getCell(1).value), row.getCell(8).value);
    });
    assert.deepEqual([typeOf.get('לייצוא'), typeOf.get('רגיל לייצוא')], ['ציבורי בכירים', 'ציבורי רגיל']);
    assert.ok(out.id);

    // The words of now, and those of earlier versions (user, 7.12: old files are still read).
    const rows = [
      ['בכירים חדש', 'ציבורי בכירים', 'seniors'], ['בכירים מיובא', 'ציבורי – בכירים', 'seniors'], ['בכירים מקף', 'ציבורי - בכירים', 'seniors'],
      ['רגיל חדש', 'ציבורי רגיל', undefined], ['רגיל רווחים', '  ציבורי   רגיל ', undefined], ['רגיל מיובא', 'ציבורי', undefined],
      ['כולם מיובא', 'ציבורי (כולם)', undefined],
    ] as const;
    for (const [title, type] of rows) sheet.addRow([title, '20/09/2033', '', '', '', 'הארגון / אגף', 'אירוע', type]);
    sheet.addRow(['לא תקין', '20/09/2033', '', '', '', 'הארגון / אגף', 'אירוע', 'ציבורי אחר']);
    const file = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
    const report = await admin.reopen().backend!.importFile(file, false);
    assert.equal(report.added, rows.length, JSON.stringify(report.invalid));
    // (The two exported rows are skipped as already there.)
    assert.equal(report.invalid.find((bad: any) => bad.title === 'לא תקין')?.error, BAD_TYPE);
    const all = await admin.reopen()('GET', '/api/events?internal=1');
    const level = (title: string) => all.find((candidate: any) => candidate.title === title)?.audience;
    assert.deepEqual(rows.map(([title]) => level(title)), rows.map((row) => row[2]));
    // The same file again adds nothing twice.
    assert.equal((await admin.reopen().backend!.importFile(file, false)).added, 0);
  });
});

describe('ציבורי בכירים: saves made again after a missed read-back (SharePoint version)', () => {
  test('added and changed once each', async () => {
    const lib = await library();
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const events = (name: string) => name.startsWith('calendar-events-');
      const made = await withMissedCheck(admin, () => admin('POST', '/api/events', {
        title: 'פעם אחת', startDate: '2033-03-01', endDate: '2033-03-01', unitId: wing.id, categoryId: 'C-EVENT', audience: 'seniors',
      }), { file: events });
      const all = async () => (await lib.browser()('GET', '/api/events?internal=1')).filter((candidate: any) => candidate.title === 'פעם אחת');
      assert.equal((await all()).length, 1);
      assert.equal((await all())[0].audience, 'seniors');
      await withMissedCheck(admin, () => admin('PUT', `/api/events/${made.id}`, { internal: false, audience: '', version: made.version }), { file: events });
      const [after] = await all();
      assert.deepEqual([after.audience, after.version], [undefined, made.version + 1]);
    } finally {
      await lib.close();
    }
  });
});

describe('the default filter after Chrome is closed and opened again (SharePoint version)', () => {
  test('a new sign-in applies the saved default, even over the filters the address carries', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', role: EDITOR, unitId: ops.id, password: PASSWORD });
      const day = { startDate: '2033-11-03', endDate: '2033-11-03', categoryId: 'C-EVENT' };
      await admin('POST', '/api/events', { ...day, title: 'בכירים', unitId: hr.id, audience: 'seniors' });
      await admin('POST', '/api/events', { ...day, title: 'רגיל', unitId: hr.id });
      await admin('POST', '/api/events', { ...day, title: 'הדרכה', unitId: hr.id, categoryId: 'C-TRAINING' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: hr.id });
      await admin('POST', '/api/events', { ...day, title: 'מקומי של אחרים', unitId: team.id, internal: true });
      const choices: FilterChoices = {
        units: await admin('GET', '/api/units'),
        layerIds: [],
        categoryIds: (await admin('GET', '/api/categories')).map((item: any) => item.id),
        statusNames: (await admin('GET', '/api/statuses')).map((item: any) => item.name),
      };

      // The first visit: "only בכירים", saved as the default.
      const first = site.visitor();
      await first.login('ops');
      const screen: Filters = { ...NO_FILTERS, hidePublic: true };
      const saved = toDefaultFilter(screen, choices);
      assert.deepEqual(saved, { hideUnits: [], hideOwn: [], hideLayers: [], hideCategories: [], hideStatuses: [], hidePublic: true });
      await first('PUT', '/api/auth/default-filter', { defaultFilter: saved });

      // Chrome closed and opened again: the tab's login is gone, and the address still carries the
      // filters of last time (or of a link) - another category hidden, "מקומי" ticked, בכירים hidden.
      const reopened = site.visitor();
      assert.equal((await reopened('GET', '/api/auth/me')).user, null);
      const address = fromAddress('?hideCategories=C-EVENT&local=1&hideSeniors=1&q=');
      assert.deepEqual([address.hideCategories, address.local, address.hideSeniors], [['C-EVENT'], true, true]);
      const signedIn = (await reopened.login('ops')) as any;
      const after = filtersAtSignIn(address, signedIn.user.defaultFilter, choices);
      assert.deepEqual(after, { ...NO_FILTERS, hidePublic: true });
      const shown = (await reopened.reopen()('GET', `/api/events?${filterParams(after)}&from=2033-11-01&to=2033-11-30`))
        .map((event: any) => event.title).sort();
      assert.deepEqual(shown, ['בכירים']);

      // The same over a plain address.
      assert.deepEqual(filtersAtSignIn(fromAddress(''), signedIn.user.defaultFilter, choices), { ...NO_FILTERS, hidePublic: true });
      // No default saved: the address stays as it is.
      await reopened.reopen()('PUT', '/api/auth/default-filter', { defaultFilter: null });
      const without = (await site.visitor().login('ops')) as any;
      assert.equal(filtersAtSignIn(address, without.user.defaultFilter, choices), address);
    } finally {
      await site.close();
    }
  });
});
