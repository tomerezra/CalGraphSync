// SharePoint version only: the "quiet speed" package (1.12) - the same answers, worked out once for
// a whole list or save instead of once per item. Each part here is checked against the rule as it
// was written before (kept in this file as the reference): who sees an event (audienceTest), the
// file each item is kept in (fileFinder), the recycle bin of a bulk delete (toRecycleBinAll), the
// units above and beneath (idsAbove, withDescendants) and a file read once (StoredFile.json).
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import type { CalendarEvent, Unit } from '../client/src/types.ts';
import { audienceShown, audienceTest, shownLevel, termOf, topUnitOf } from '../client/src/audience.ts';
import { ancestorsOf, withDescendants as rulesWithDescendants } from '../client/src/files/rules.ts';
import { withDescendants } from '../client/src/units.ts';
import { fileFinder, fileOf, split } from '../client/src/files/dataFiles.ts';
import { decode, decodeEvents, parseFile } from '../client/src/files/dataDecode.ts';
import { emptyData } from '../client/src/files/dataModel.ts';
import { toRecycleBin, toRecycleBinAll } from '../client/src/files/events.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { folderSite } from './sites.ts';

const unit = (id: string, parentId: string): Unit => ({ id, parentId, name: `מסגרת ${id}`, color: '#123456', order: 0 } as Unit);

// A mixed tree: R > A > B > C; A > D; R > E; another group X > X2; a loop L1 <-> L2; a מסגרת whose
// parent is gone (O, under "GONE"); a duplicate id (B again, elsewhere - the first one counts).
const UNITS: Unit[] = [
  unit('R', ''), unit('A', 'R'), unit('B', 'A'), unit('C', 'B'), unit('D', 'A'), unit('E', 'R'),
  unit('X', ''), unit('X2', 'X'), unit('L1', 'L2'), unit('L2', 'L1'), unit('O', 'GONE'), unit('B', 'X'),
];

/** audienceShown as it was written before audienceTest: the units looked up and the branch made for every event. */
function oldAudienceShown(event: any, userUnitId: string | undefined, units: Unit[], show: any) {
  const level = shownLevel(event, units);
  if (level === 'all' || show === true) return true;
  if (show && show[termOf(event, units) as 'local' | 'shared']) return true;
  if (!userUnitId) return false;
  const root = level === 'internal' ? event.unitId : topUnitOf(units, event.unitId)!.id;
  return withDescendants(units, [root]).has(userUnitId);
}

/** fileOf as it was written before fileFinder. */
function oldFileOf(item: { unitId: string; layerId?: string }, units: Unit[]) {
  if (item.layerId) return 'calendar-layers.txt';
  const unitsById = new Map(units.map((one) => [one.id, one]));
  const parents = new Set(units.map((one) => one.parentId));
  const seen = new Set<string>();
  const safe = (id: string) => id.replace(/[^A-Za-z0-9_-]/g, '_') || 'none';
  for (let one = unitsById.get(item.unitId); one && !seen.has(one.id); one = unitsById.get(one.parentId)) {
    seen.add(one.id);
    if (parents.has(one.id)) return `calendar-events-${safe(one.id)}.txt`;
  }
  return `calendar-events-${safe(item.unitId)}.txt`;
}

describe('quiet speed: the same answers, worked out once (SharePoint version)', () => {
  test('who sees an event: audienceTest answers as the rule per event did, for every user, level and filter', () => {
    const unitIds = ['R', 'A', 'B', 'C', 'D', 'E', 'X', 'X2', 'L1', 'L2', 'O', 'GONE'];
    const events: any[] = [];
    for (const unitId of unitIds) {
      events.push({ unitId, internal: true }, { unitId, audience: 'parent' }, { unitId }, { unitId, layerId: 'Y', audience: 'parent' });
    }
    // Users: above, beneath, in another branch, in a loop, of a מסגרת that is gone - and none (a
    // visitor, or an administrator without a מסגרת).
    const users = [undefined, 'R', 'A', 'B', 'C', 'D', 'E', 'X', 'X2', 'L1', 'O', 'GONE'];
    const shows = [false, true, { local: true, shared: false }, { local: false, shared: true }, { local: false, shared: false }];
    let checked = 0;
    for (const userUnitId of users) {
      for (const show of shows) {
        const shown = audienceTest(UNITS, userUnitId, show);
        for (const event of events) {
          const expected = oldAudienceShown(event, userUnitId, UNITS, show);
          assert.equal(shown(event), expected, `${JSON.stringify(event)} for ${userUnitId} with ${JSON.stringify(show)}`);
          assert.equal(audienceShown(event, userUnitId, UNITS, show), expected);
          checked += 1;
        }
      }
    }
    assert.equal(checked, users.length * shows.length * events.length);
    // A sanity check of the directions: an internal event of B is seen by B and C beneath it, not by
    // A above it, nor by D or X in other branches.
    const internalOfB = { unitId: 'B', internal: true };
    assert.deepEqual(['A', 'B', 'C', 'D', 'X'].map((who) => audienceTest(UNITS, who, false)(internalOfB)), [false, true, true, false, false]);
  });

  test('the units beneath and above: one rule for the site and the screens, as before', () => {
    assert.equal(rulesWithDescendants, withDescendants);
    assert.deepEqual([...withDescendants(UNITS, ['A'])].sort(), ['A', 'B', 'C', 'D']);
    assert.deepEqual([...withDescendants(UNITS, ['GONE'])].sort(), ['GONE', 'O']);
    // ancestorsOf as it was written before idsAbove (by id the last unit of an id counts there).
    const oldAncestorsOf = (units: Unit[], id: string) => {
      const unitsById = new Map(units.map((one) => [one.id, one]));
      const above: string[] = [];
      const seen = new Set([id]);
      for (let one = unitsById.get(unitsById.get(id)?.parentId ?? ''); one && !seen.has(one.id); one = unitsById.get(one.parentId)) {
        seen.add(one.id);
        above.push(one.id);
      }
      return above;
    };
    const tree = UNITS.slice(0, 11);
    for (const units of [UNITS, tree]) {
      for (const id of ['R', 'A', 'B', 'C', 'D', 'E', 'X', 'X2', 'L1', 'L2', 'O', 'GONE', 'missing']) {
        assert.deepEqual(ancestorsOf(units, id), oldAncestorsOf(units, id), id);
      }
    }
    assert.deepEqual(ancestorsOf(tree, 'C'), ['B', 'A', 'R']);
    assert.deepEqual(ancestorsOf(tree, 'L1'), ['L2']);
    assert.deepEqual(ancestorsOf(tree, 'O'), []);
  });

  test('the file of each item: fileFinder and split answer as fileOf per item did', () => {
    const find = fileFinder(UNITS);
    const items = [...UNITS.map((one) => ({ unitId: one.id })), { unitId: 'GONE' }, { unitId: 'שם/מוזר' }, { unitId: 'A', layerId: 'Y' }];
    for (const item of items) {
      assert.equal(find(item), oldFileOf(item, UNITS), JSON.stringify(item));
      assert.equal(fileOf(item, UNITS), oldFileOf(item, UNITS));
      // Asked again: the same (from what was worked out the first time).
      assert.equal(find(item), oldFileOf(item, UNITS));
    }
    const data = { ...emptyData(), units: UNITS.slice(0, 8) };
    data.events = ['C', 'D', 'E', 'X2', 'GONE'].map((unitId, index) => ({ id: `E${index}`, unitId, layerId: '' } as CalendarEvent));
    const files = split(data, []);
    for (const event of data.events) {
      const name = oldFileOf(event, data.units);
      assert.ok((files.get(name) as any).events.includes(event), `${event.id} in ${name}`);
    }
  });

  test('a bulk delete puts every event in the recycle bin in one pass, as one at a time did', () => {
    const event = (id: string, title = id) => ({ id, title } as CalendarEvent);
    const start = () => ({
      ...emptyData(),
      deleted: [
        { event: event('old1'), deletedBy: 'x', deletedAt: '2030-01-01T00:00:00.000Z' },
        { event: event('B', 'B before'), deletedBy: 'x', deletedAt: '2030-01-02T00:00:00.000Z' },
        { event: event('old2'), deletedBy: 'x', deletedAt: '2030-01-03T00:00:00.000Z' },
      ],
    });
    // B is in the bin already; A comes twice (its later record counts, in its place).
    const gone = [event('A', 'A first'), event('B'), event('C'), event('A', 'A again')];
    const oneByOne = start();
    for (const one of gone) {
      oneByOne.deleted = [...oneByOne.deleted.filter((record) => record.event.id !== one.id), { event: one, deletedBy: 'me', deletedAt: 'now' }];
    }
    const together = start();
    toRecycleBinAll(together, gone, 'me', 'now');
    assert.deepEqual(together.deleted, oneByOne.deleted);
    assert.deepEqual(together.deleted.map((record) => record.event.title), ['old1', 'old2', 'B', 'C', 'A again']);
    // One event: as before.
    const single = start();
    toRecycleBin(single, event('old1', 'again'), 'me', 'now');
    assert.deepEqual(single.deleted.map((record) => record.event.title), ['B before', 'old2', 'again']);
  });

  test('a bulk delete of many events: every one is in the recycle bin once, and a repeat adds nothing', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const unitOf = await admin('POST', '/api/units', { name: 'מחיקה גורפת', parentId: 'U-ROOT' });
      const ids: string[] = [];
      for (let index = 0; index < 12; index += 1) {
        const date = `2031-02-${String(index + 1).padStart(2, '0')}`;
        ids.push((await admin('POST', '/api/events', { title: `מופע ${index}`, startDate: date, endDate: date, unitId: unitOf.id, categoryId: 'C-EVENT' })).id);
      }
      assert.deepEqual(await admin('POST', '/api/events/delete-many', { ids }), { deleted: 12 });
      assert.deepEqual(await admin('POST', '/api/events/delete-many', { ids }), { deleted: 0 });
      const bin = await admin.reopen()('GET', '/api/deleted');
      const binned = bin.map((record: any) => record.event.id).filter((id: string) => ids.includes(id));
      assert.deepEqual([...binned].sort(), [...ids].sort());
      assert.equal(new Set(binned).size, 12);
    } finally {
      await site.close();
    }
  });

  test('a file read once: the storage hands over its JSON, and decoding it equals decoding the text', async () => {
    const text = JSON.stringify({ events: [{ id: 'E1', unitId: 'R' }], format: 2, revision: 3, writes: ['w'] });
    const json = JSON.parse(text);
    assert.equal(parseFile(text, json), json);
    assert.deepEqual(parseFile(text), json);
    assert.deepEqual(decodeEvents(text, JSON.parse(text)), decodeEvents(text));
    const whole = JSON.stringify(emptyData());
    assert.deepEqual(decode(whole, JSON.parse(whole)), decode(whole));
    // Text that is not JSON: refused as before, unless the storage read it as JSON.
    assert.throws(() => decodeEvents('<html>'), /אינו קריא/);

    const answer = (body: string, type: string) => async () => new Response(body, { status: 200, headers: { 'content-type': type } });
    const storage = new FolderStorage('http://portal.test/sites/x/Calendar', answer(text, 'text/plain'));
    (storage as any).web = null;
    const read = await storage.read('calendar-events-R.txt');
    assert.equal(read?.text, text);
    assert.deepEqual(read?.json, json);
    // Not JSON: no `json`, and the file is decoded from its text (and found unreadable) as before.
    const plain = new FolderStorage('http://portal.test/sites/x/Calendar', answer('not json', 'text/plain'));
    (plain as any).web = null;
    const notJson = await plain.read('calendar-events-R.txt');
    assert.equal(notJson?.text, 'not json');
    assert.equal('json' in (notJson ?? {}), false);
  });
});
