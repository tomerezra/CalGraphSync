// "מקומי / משותף / ציבורי (כולם)" (SharePoint version; user, 10.11): the levels of "למי מוצג" by new
// names, with the saved data unchanged. An internal event of a top מסגרת (its whole branch) is
// "משותף", like a parent-level one; the filter's one box became two ticks of the "סיווג" button (7.12) -
// "מקומי" (local=1) and "משותף" (shared=1) - and old links with internal=1 mean both.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { audienceChoices, audienceHint, audienceMark, audienceName, AUDIENCE_REQUIRED, termOf, topUnitOf } from '../client/src/audience.ts';
import { activeFilterCount, type Filters, filterParams, NO_FILTERS, readUrl, shownOthersParam } from '../client/src/filters.ts';
import { requestLevel, readKey } from '../client/src/requestsList.ts';
import { NEW_EVENT_LABEL } from '../client/src/units.ts';
import { type Api, EDITOR, folderSite, PASSWORD, type Site } from './sites.ts';

const units = [
  { id: 'TOP', parentId: '' }, { id: 'MID', parentId: 'TOP' }, { id: 'LOW', parentId: 'MID' }, { id: 'OTHER', parentId: '' },
].map((unit) => ({ ...unit, name: { TOP: 'פיקוד', MID: 'חטיבה א', LOW: 'גדוד', OTHER: 'אחר' }[unit.id]!, color: '#000000', order: 1, icon: '' }));

describe('the terms on their own', () => {
  test('a top מסגרת\'s own branch is "משותף": two people, its own name', () => {
    assert.equal(termOf({ unitId: 'TOP', internal: true }, units), 'shared');
    assert.equal(termOf({ unitId: 'TOP', audience: 'parent' }, units), 'shared', 'a parent-level event left at the top');
    assert.equal(termOf({ unitId: 'MID', internal: true }, units), 'local');
    assert.equal(termOf({ unitId: 'MID', audience: 'parent' }, units), 'shared');
    assert.equal(termOf({ unitId: 'MID' }, units), 'all');
    assert.equal(termOf({ unitId: '', layerId: 'L1', audience: 'parent' }, units), 'all', "a layer's event is everyone's");
    assert.equal(termOf({ unitId: 'GONE', internal: true }, units), 'local', 'a מסגרת that is gone');
    assert.deepEqual(audienceMark({ unitId: 'TOP', internal: true }, units), {
      className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה",
    });
    assert.deepEqual(audienceMark({ unitId: 'MID', audience: 'parent' }, units), {
      className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה",
    });
    assert.deepEqual(audienceMark({ unitId: 'LOW', audience: 'parent' }, units), {
      className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה",
    });
    assert.deepEqual(audienceMark({ unitId: 'MID', internal: true }, units), {
      className: 'internal-mark', label: "מופע מקומי – מוצג למסגרת 'חטיבה א' ולמסגרות שמתחתיה",
    });
    assert.equal(audienceMark({ unitId: 'GONE', internal: true }, units)?.label, "מופע מקומי – מוצג למסגרת 'מסגרת שנמחקה' ולמסגרות שמתחתיה");
    // In words (Excel, the requests window).
    assert.deepEqual(
      [{ unitId: 'TOP', internal: true }, { unitId: 'MID', internal: true }, { unitId: 'MID', audience: 'parent' as const }, { unitId: 'TOP' }]
        .map((event) => audienceName(event, units)),
      ['משותף', 'מקומי', 'משותף', 'ציבורי (כולם)'],
    );
    const request = { unitId: 'TOP', changes: { internal: true }, before: { internal: false } };
    assert.deepEqual([requestLevel(request, 'before', units), requestLevel(request, 'after', units)], ['ציבורי (כולם)', 'משותף']);
  });

  test('the top מסגרת of a group (whom "משותף" is shown to; also the unit window\'s grey name)', () => {
    assert.deepEqual(['TOP', 'MID', 'LOW', 'OTHER'].map((id) => topUnitOf(units, id)?.id), ['TOP', 'TOP', 'TOP', 'OTHER']);
    assert.equal(topUnitOf(units, 'GONE'), undefined);
    // A broken tree (a loop) never hangs.
    const loop = [{ ...units[0], id: 'L1', parentId: 'L2' }, { ...units[0], id: 'L2', parentId: 'L1' }];
    assert.ok(['L1', 'L2'].includes(topUnitOf(loop, 'L1')!.id));
  });

  test('the form\'s choices and hints', () => {
    const words = (unitId: string) => audienceChoices(units, unitId).map((choice) => `${choice.term} (${choice.name})`);
    assert.deepEqual(words('MID'), ['מקומי (חטיבה א)', 'משותף (פיקוד)', 'ציבורי (כולם)']);
    // "משותף" names the top מסגרת of the group at any level (user, 25.11).
    assert.deepEqual(words('LOW'), ['מקומי (גדוד)', 'משותף (פיקוד)', 'ציבורי (כולם)']);
    // A top מסגרת: two choices, "משותף" saved as internal.
    assert.deepEqual(words('TOP'), ['משותף (פיקוד)', 'ציבורי (כולם)']);
    assert.deepEqual(audienceChoices(units, 'TOP').map((choice) => choice.level), ['internal', 'all']);
    // No מסגרת chosen yet.
    assert.deepEqual(words(''), ['מקומי (המסגרת)', 'ציבורי (כולם)']);

    const mid = audienceChoices(units, 'MID');
    assert.equal(audienceHint(mid, 'internal'), "יוצג למסגרת 'חטיבה א' ולמסגרות שמתחתיה.");
    assert.equal(audienceHint(mid, 'parent'), "יוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה.");
    assert.equal(audienceHint(mid, 'all'), 'יוצג לכל המסגרות.');
    assert.equal(audienceHint(audienceChoices(units, 'LOW'), 'parent'), "יוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה.");
    const top = audienceChoices(units, 'TOP');
    assert.equal(audienceHint(top, 'internal'), "יוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה.");
    // A parent-level event left at the top: no choice is marked, one must be made.
    assert.equal(audienceHint(top, 'parent'), `${AUDIENCE_REQUIRED}.`);
    assert.equal(AUDIENCE_REQUIRED, 'יש לבחור אם המופע משותף או ציבורי');
    assert.equal(audienceHint(audienceChoices(units, ''), 'internal'), "יוצג למסגרת 'המסגרת' ולמסגרות שמתחתיה.");
  });

  test('the two filter boxes in links and queries; old links with internal=1 mean both', () => {
    const query = (filters: Partial<Filters>) => filterParams({ ...NO_FILTERS, ...filters }).toString();
    assert.equal(query({ local: true }), 'local=1');
    assert.equal(query({ shared: true }), 'shared=1');
    assert.equal(query({ local: true, shared: true }), 'internal=1');
    assert.equal(query({}), '');
    assert.equal(shownOthersParam({ local: false, shared: true }), 'shared=1');

    const read = (search: string) => {
      (globalThis as any).window = { location: { search } };
      try {
        const { filters } = readUrl();
        return [filters.local, filters.shared];
      } finally {
        delete (globalThis as any).window;
      }
    };
    assert.deepEqual(read('?internal=1'), [true, true]);
    assert.deepEqual(read('?local=1'), [true, false]);
    assert.deepEqual(read('?shared=1'), [false, true]);
    assert.deepEqual(read(''), [false, false]);

    // "נקה סינון (N)": each box counts; the server version's one box counts once.
    assert.equal(activeFilterCount({ ...NO_FILTERS, local: true, shared: true }), 2);
    assert.equal(activeFilterCount({ ...NO_FILTERS, shared: true }), 1);
    assert.equal(activeFilterCount({ ...NO_FILTERS, local: true, shared: true }, true), 1);
    // The recent changes are read again when either box changes.
    assert.notEqual(readKey('U1', 'local=1'), readKey('U1', 'shared=1'));
    assert.equal(readKey('U1', true), readKey('U1', 'internal=1'));
  });
});

describe('the two filter boxes on the site (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  const ids: Record<string, string> = {};
  const day = { startDate: '2033-03-10', endDate: '2033-03-10', categoryId: 'C-EVENT' };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    const top = await admin('POST', '/api/units', { name: 'פיקוד', parentId: '' });
    const mid = await admin('POST', '/api/units', { name: 'חטיבה א', parentId: top.id });
    const other = await admin('POST', '/api/units', { name: 'אחר', parentId: '' });
    ids.top = top.id;
    ids.mid = mid.id;
    ids.other = other.id;
    await admin('POST', '/api/users', { username: 'other', fullName: 'עורך אחר', password: PASSWORD, role: EDITOR, unitId: other.id });
    await admin('POST', '/api/users', { username: 'mid', fullName: 'עורך חטיבה', password: PASSWORD, role: EDITOR, unitId: mid.id });
    ids.local = (await admin('POST', '/api/events', { ...day, title: 'מקומי', unitId: mid.id, internal: true })).id;
    ids.shared = (await admin('POST', '/api/events', { ...day, title: 'משותף', unitId: mid.id, audience: 'parent' })).id;
    ids.topShared = (await admin('POST', '/api/events', { ...day, title: 'משותף עליון', unitId: top.id, internal: true })).id;
    ids.all = (await admin('POST', '/api/events', { ...day, title: 'ציבורי', unitId: mid.id })).id;
  });
  after(() => site.close());

  const titles = async (api: Api, query = '') =>
    (await api.reopen()('GET', `/api/events?from=2033-03-01&to=2033-03-31${query}`)).map((event: any) => event.title).sort();

  test('each box reveals only its own kind, for a מסגרת in another branch and a visitor', async () => {
    const other = site.visitor();
    await other.login('other');
    for (const api of [other, site.visitor(), admin]) {
      assert.deepEqual(await titles(api), ['ציבורי']);
      assert.deepEqual(await titles(api, '&local=1'), ['מקומי', 'ציבורי']);
      // The top מסגרת's own-branch event is "משותף": the shared box shows it, not the local one.
      assert.deepEqual(await titles(api, '&shared=1'), ['משותף', 'משותף עליון', 'ציבורי']);
      assert.deepEqual(await titles(api, '&local=1&shared=1'), ['מקומי', 'משותף', 'משותף עליון', 'ציבורי']);
      assert.deepEqual(await titles(api, '&internal=1'), ['מקומי', 'משותף', 'משותף עליון', 'ציבורי'], 'an old link');
    }
    // Those it is shown to see it with no box ticked: the מסגרת itself sees all four.
    const mid = site.visitor();
    await mid.login('mid');
    assert.deepEqual(await titles(mid), ['מקומי', 'משותף', 'משותף עליון', 'ציבורי']);
  });

  test('recent changes and the history follow the same boxes; the Excel export takes every kind', async () => {
    const other = site.visitor();
    await other.login('other');
    const changed = async (query: string) =>
      (await other.reopen()('GET', `/api/changes${query}`)).filter((change: any) => change.title !== 'ציבורי').map((change: any) => change.title).sort();
    assert.deepEqual(await changed(''), []);
    assert.deepEqual(await changed('?local=1'), ['מקומי']);
    assert.deepEqual(await changed('?shared=1'), ['משותף', 'משותף עליון']);
    assert.deepEqual(await changed('?internal=1'), ['מקומי', 'משותף', 'משותף עליון']);
    const history = async (id: string, query: string) => (await other.reopen()('GET', `/api/events/${id}/history${query}`)).length;
    assert.deepEqual([await history(ids.topShared, '?local=1'), await history(ids.topShared, '?shared=1')], [0, 1]);
    assert.deepEqual([await history(ids.local, '?local=1'), await history(ids.local, '?shared=1')], [1, 0]);

    // Excel (the settings' tool): the chosen מסגרות, whatever the boxes; "סוג מופע" in the new words.
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.reopen().backend!.exportFile({ from: '2033-03-01', to: '2033-03-31', units: [ids.top, ids.mid], layers: [] }));
    const found: string[] = [];
    workbook.getWorksheet('מופעים')!.eachRow((row, number) => {
      if (number > 1) found.push(`${row.getCell(1).value}: ${row.getCell(8).value}`);
    });
    assert.deepEqual(found.sort(), ['מקומי: מקומי', 'משותף עליון: משותף', 'משותף: משותף', 'ציבורי: ציבורי (כולם)']);
  });

  test('the administrator\'s list of every event (internal=1) still holds every kind', async () => {
    const all = (await admin.reopen()('GET', '/api/events?internal=1')).map((event: any) => event.id);
    for (const id of [ids.local, ids.shared, ids.topShared, ids.all]) assert.ok(all.includes(id));
  });

  test('the unit setting is named "מופע חדש מתחיל כ:", at any level', async () => {
    assert.equal(NEW_EVENT_LABEL, 'מופע חדש מתחיל כ:');
    // The refusal of a bad value names the setting as the unit's dialog shows it.
    const named = (error: any) => error.status === 400 && error.message === 'הערך של "מופע חדש מתחיל כ:" אינו תקין';
    await assert.rejects(admin('PUT', `/api/units/${ids.top}`, { internalDefault: 'yes' }), named);
    await assert.rejects(admin('PUT', `/api/units/${ids.mid}`, { internalDefault: 'yes' }), named);
    await assert.rejects(admin('PUT', `/api/units/${ids.mid}`, { parentId: '', internalDefault: 1 }), named);
    await assert.rejects(admin('POST', '/api/units', { name: 'חדשה', parentId: ids.top, internalDefault: 'true' }), named);
    await assert.rejects(admin('PUT', `/api/units/${ids.mid}`, { audienceDefault: 'all' }), named);
  });
});
