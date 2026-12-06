// SharePoint version only, "תעסוקה": the two follow-ups of the full separation between years.
// 1. A gap across 31.12 -> 1.1 (user, 6.12, "1": "כל שנה בודקת רווחים עד הקצה שלה"): with a stay ending
//    20.12 and the next one of the same space and plan starting 10.1, 21.12-31.12 is a gap of the first
//    year and 1.1-9.1 of the next, and each blocks approving its year. Only when the same plan has a
//    stay of that space on the other side of the year's edge; nothing after (or before) - no gap.
// 2. A stay split at 31.12 shows as one item in the monthly and weekly calendar (user, 6.12, "2":
//    "כששני חלקים צמודים באותו מרחב ובאותה מסגרת, הלוח החודשי יחבר אותם לתצוגה אחת. בגרף התעסוקה הם
//    יישארו שני חלקים"); the graph, the data and the print stay as they were.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { newStayStart, plusPlace, plusSpots, rowStays } from '../client/src/occupancyGraph.ts';
import { approveDraft, HOLES_BLOCK_APPROVAL, holes, idsOnce } from '../client/src/occupancyRules.ts';
import { NO_FILTERS, type Filters } from '../client/src/filters.ts';
import { joinedAcrossYears, stayDisplay, stayEvents } from '../client/src/stayEvents.ts';
import { Database } from '../client/src/files/database.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import type { Space, Stay, Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { flat, readComponent } from './source.ts';

const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true });
// Two branches: T1 > G11 > P1, and T2 > G12.
const UNITS: Unit[] = [unit('T1'), unit('G11', 'T1'), unit('P1', 'G11'), unit('T2'), unit('G12', 'T2')];
const SPACES: Space[] = [
  { id: 'N', name: 'צפון', unitId: 'T1', classification: 'ציבורי', active: true },
  { id: 'S', name: 'דרום', unitId: 'T1', classification: 'ציבורי', active: true },
];
let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `E${(seq += 1)}`, plan: 'approved', spaceId: 'N', unitId: 'G11', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const stamp = { now: '2030-12-05T10:00:00.000Z', by: 'admin' };
const filters = (more: Partial<Filters> = {}): Filters => ({ ...NO_FILTERS, ...more });
const shown = (list: Stay[], from: string, to: string, more: Partial<Filters> = {}) =>
  stayEvents(list, UNITS, SPACES, filters(more), from, to).map((event) => `${event.stay.id}:${event.startDate}..${event.endDate}`);

describe('"תעסוקה" years: a gap across 31.12 -> 1.1 is a gap of each year (pure, SharePoint version)', () => {
  test('the example: 20.12 then 10.1 - 21.12-31.12 in the first year, 1.1-9.1 in the next; in every plan', () => {
    for (const plan of ['approved', 'A', 'B', 'C'] as const) {
      const list = [
        stay({ plan, start: '2031-01-01', end: '2031-12-20' }),
        stay({ plan, start: '2032-01-10', end: '2032-12-31' }),
      ];
      assert.deepEqual(holes(list, plan, 2031), [{ spaceId: 'N', from: '2031-12-21', to: '2031-12-31' }]);
      assert.deepEqual(holes(list, plan, 2032), [{ spaceId: 'N', from: '2032-01-01', to: '2032-01-09' }]);
      // The whole plan (no year): the one gap, as before.
      assert.deepEqual(holes(list, plan), [{ spaceId: 'N', from: '2031-12-21', to: '2032-01-09' }]);
    }
  });

  test('nothing on the other side - no gap at that edge; a full year and two adjoining years - none', () => {
    // The last stay ends before 31.12 and nothing comes after it; the first starts after 1.1 with nothing before.
    const alone = [stay({ plan: 'A', start: '2031-02-01', end: '2031-03-31' }), stay({ plan: 'A', start: '2031-04-01', end: '2031-11-30' })];
    assert.deepEqual(holes(alone, 'A', 2031), []);
    // A full year, and the next one right after it.
    const full = [stay({ plan: 'A', start: '2031-01-01', end: '2031-12-31' }), stay({ plan: 'A', start: '2032-01-01', end: '2032-06-30' })];
    assert.deepEqual(holes(full, 'A', 2031), []);
    assert.deepEqual(holes(full, 'A', 2032), []);
    // A gap inside the year is still found, alongside the one at the edge.
    const both = [stay({ plan: 'A', start: '2031-01-01', end: '2031-05-31' }), stay({ plan: 'A', start: '2031-07-01', end: '2031-12-20' }), stay({ plan: 'A', start: '2032-01-01', end: '2032-01-31' })];
    assert.deepEqual(holes(both, 'A', 2031), [{ spaceId: 'N', from: '2031-06-01', to: '2031-06-30' }, { spaceId: 'N', from: '2031-12-21', to: '2031-12-31' }]);
    // A year where the space has no stay of the plan: no gap in it (as before), even with stays on both sides.
    const skipped = [stay({ plan: 'A', start: '2031-01-01', end: '2031-12-31' }), stay({ plan: 'A', start: '2033-01-01', end: '2033-12-31' })];
    assert.deepEqual(holes(skipped, 'A', 2032), []);
    // A later year, not the next one: the gap still runs to 31.12.
    const later = [stay({ plan: 'A', start: '2031-01-01', end: '2031-12-20' }), stay({ plan: 'A', start: '2033-01-01', end: '2033-12-31' })];
    assert.deepEqual(holes(later, 'A', 2031), [{ spaceId: 'N', from: '2031-12-21', to: '2031-12-31' }]);
    assert.deepEqual(holes(later, 'A', 2033), []);
  });

  test('the other side counts only in the same plan and the same space; an old stay crossing the year covers its days', () => {
    // Draft A ends 20.12; only the approved plan (and draft B) go on in January: no gap for A.
    const list = [
      stay({ plan: 'A', start: '2031-01-01', end: '2031-12-20' }),
      stay({ plan: 'approved', start: '2032-01-01', end: '2032-12-31' }),
      stay({ plan: 'B', start: '2032-01-05', end: '2032-12-31' }),
      // Another space goes on in the same plan: not this space's gap.
      stay({ plan: 'A', spaceId: 'S', start: '2032-01-01', end: '2032-03-31' }),
    ];
    assert.deepEqual(holes(list, 'A', 2031), []);
    // Draft B: nothing before 5.1 in B - no gap at 1.1.
    assert.deepEqual(holes(list, 'B', 2032), []);
    // A stay from before the separation that still crosses the year (not split yet): its days are covered.
    const old = [stay({ plan: 'A', start: '2031-12-01', end: '2032-01-05' }), stay({ plan: 'A', start: '2032-01-06', end: '2032-02-28' })];
    assert.deepEqual(holes(old, 'A', 2031), []);
    assert.deepEqual(holes(old, 'A', 2032), []);
    const oldGap = [stay({ plan: 'A', start: '2031-12-01', end: '2032-01-05' }), stay({ plan: 'A', start: '2032-01-10', end: '2032-02-28' })];
    assert.deepEqual(holes(oldGap, 'A', 2032), [{ spaceId: 'N', from: '2032-01-06', to: '2032-01-09' }]);
  });

  test('approving: a gap at the end of December and one at the start of January each block their year; a full year approves', () => {
    const list = [
      stay({ id: 'A1', plan: 'A', start: '2031-01-01', end: '2031-12-20' }),
      stay({ id: 'A2', plan: 'A', start: '2032-01-10', end: '2032-12-31' }),
    ];
    const ids = idsOnce(() => 'NEW');
    assert.throws(() => approveDraft(list, 'A', ids, stamp, 2031), (error: any) => error.message === HOLES_BLOCK_APPROVAL);
    assert.throws(() => approveDraft(list, 'A', ids, stamp, 2032), (error: any) => error.message === HOLES_BLOCK_APPROVAL);
    // Filled to 31.12: 2031 approves; 2032 is still refused for 1.1-9.1.
    const filled = [...list, stay({ id: 'A3', plan: 'A', unitId: 'P1', start: '2031-12-21', end: '2031-12-31' })];
    const next = approveDraft(filled, 'A', idsOnce(() => `P-${(seq += 1)}`), stamp, 2031);
    assert.deepEqual(next.filter((one) => one.plan === 'approved').map((one) => `${one.start}..${one.end}`).sort(), ['2031-01-01..2031-12-20', '2031-12-21..2031-12-31']);
    assert.throws(() => approveDraft(filled, 'A', ids, stamp, 2032), (error: any) => error.message === HOLES_BLOCK_APPROVAL);
  });

  test('the graph and the approve window read the gaps of the year on screen (unchanged)', () => {
    assert.match(flat(readComponent('OccupancyGraph.tsx')), /const gapsOf = useMemo\(\(\) => holes\(stays, plan, year\), \[stays, plan, year\]\);/);
    assert.match(flat(readComponent('OccupancyPlanWindows.tsx')), /const found = holes\(stays, draft, year\);/);
  });

  test('"+" at 1.1 of a gap that opens the year, while December is still open: it fills 1.1 to the day before the next stay', () => {
    const dec = stay({ id: 'D', plan: 'A', start: '2031-01-01', end: '2031-12-20' });
    const jan = stay({ id: 'J', plan: 'A', start: '2032-01-10', end: '2032-12-31' });
    const row = rowStays([jan, dec], 'A', 'N');
    const [between] = plusSpots(row);
    // In 2032: the "+" stands on 1.1, over the hole that starts there (the graph's hover text finds it by its first day).
    const place = plusPlace(between, '2032-01-01', '2032-12-31', 366, 1000)!;
    assert.deepEqual([place.startDay, place.days, place.opensYear], ['2032-01-01', 9, true]);
    assert.equal(holes([dec, jan], 'A', 2032)[0].from, place.startDay);
    // In 2031: the "+" of the December hole, as before.
    const december = plusPlace(between, '2031-01-01', '2031-12-31', 365, 1000)!;
    assert.deepEqual([december.startDay, december.opensYear], ['2031-12-21', false]);
    // The new stay starts on 1.1, with no previous stay: the administrator, and an editor while 1.1 is today or later.
    const spot = { prev: null, next: jan, from: '2032-01-01' };
    assert.deepEqual(newStayStart(spot, '2031-12-01', false), { start: '2032-01-01', pickFrom: '' });
    assert.deepEqual(newStayStart(spot, '2032-01-05', true), { start: '2032-01-01', pickFrom: '' });
    // An editor after 1.1 picks the day, from today (as for any "+" whose day has passed).
    assert.deepEqual(newStayStart(spot, '2032-01-05', false), { start: null, pickFrom: '2032-01-05' });
    // No gap at 1.1 (the next stay starts on it, or nothing comes after): no "+" there.
    assert.equal(plusPlace({ prev: dec, next: { ...jan, start: '2032-01-01' } }, '2032-01-01', '2032-12-31', 366, 1000), null);
    assert.equal(plusPlace({ prev: dec, next: null }, '2032-01-01', '2032-12-31', 366, 1000), null);
    // The row opens the window on 1.1 with no previous stay; the window then names the day without "מיד אחרי".
    assert.match(flat(readComponent('OccupancyRows.tsx')), /onClick=\{\(\) => openPlus\(space, place\.opensYear \? \{ prev: null, next: spot\.next, from: startDay \} : spot\)\}/);
    assert.match(flat(readComponent('OccupancyStayDialog.tsx')), /const context = \(prev \|\| start\) && b\.pickFrom === null \? \(/);
    // An editor after 1.1: the window says a previous stay has ended (one of the year before), not "no previous stay".
    // That wording stays only for "+ שיבוץ ראשון", whose row has no stay at all in the plan, in any year.
    assert.match(flat(readComponent('OccupancyStayDialog.tsx')), /const hadPrev = !!prev \|\| planStays\.some\(\(stay\) => stay\.spaceId === space\.id\);/);
    assert.deepEqual(plusSpots([]), [{ prev: null, next: null }]);
    assert.ok(plusSpots(row).every((one) => one.prev));
    // Who sees "+" is unchanged: the same canAddIn check.
    assert.match(flat(readComponent('OccupancyRows.tsx')), /if \(canAddIn\(space\) && !shownGesture\) \{ for \(const spot of plusSpots\(real\)\)/);
  });
});

describe('"תעסוקה" years: two adjoining parts are one item in the calendar (pure, SharePoint version)', () => {
  const dec = stay({ id: 'DEC', start: '2031-12-25', end: '2031-12-31' });
  const jan = stay({ id: 'JAN', start: '2032-01-01', end: '2032-01-05' });

  test('one item 25.12-5.1, carrying the first part, in December, in January and across both', () => {
    assert.deepEqual(shown([jan, dec], '2031-11-30', '2032-01-10'), ['DEC:2031-12-25..2032-01-05']);
    // A view of January only, and of December only: still the one item, with its full days.
    assert.deepEqual(shown([dec, jan], '2032-01-01', '2032-02-10'), ['DEC:2031-12-25..2032-01-05']);
    assert.deepEqual(shown([dec, jan], '2031-12-01', '2031-12-31'), ['DEC:2031-12-25..2032-01-05']);
    const [item] = stayEvents([dec, jan], UNITS, SPACES, filters(), '2031-12-01', '2032-01-31');
    assert.equal(item.id, 'stay:DEC');
    assert.equal(item.stay, dec);
    // Three years in a row, in full: one item.
    const three = [stay({ id: 'Y1', start: '2031-01-01', end: '2031-12-31' }), stay({ id: 'Y2', start: '2032-01-01', end: '2032-12-31' }), stay({ id: 'Y3', start: '2033-01-01', end: '2033-03-31' })];
    assert.deepEqual(shown(three, '2032-06-01', '2032-06-30'), ['Y1:2031-01-01..2033-03-31']);
  });

  test('not joined: another מסגרת, another space, not adjoining, a draft; the filters by the placed מסגרת', () => {
    assert.deepEqual(shown([dec, { ...jan, unitId: 'P1' }], '2031-12-01', '2032-01-31'), ['DEC:2031-12-25..2031-12-31', 'JAN:2032-01-01..2032-01-05']);
    assert.deepEqual(shown([dec, { ...jan, spaceId: 'S' }], '2031-12-01', '2032-01-31'), ['DEC:2031-12-25..2031-12-31', 'JAN:2032-01-01..2032-01-05']);
    assert.deepEqual(shown([{ ...dec, end: '2031-12-30' }, jan], '2031-12-01', '2032-01-31'), ['DEC:2031-12-25..2031-12-30', 'JAN:2032-01-01..2032-01-05']);
    assert.deepEqual(shown([dec, { ...jan, start: '2032-01-02' }], '2031-12-01', '2032-01-31'), ['DEC:2031-12-25..2031-12-31', 'JAN:2032-01-02..2032-01-05']);
    // Drafts never reach the calendar, joined or not; an approved part next to a draft part is alone.
    assert.deepEqual(shown([{ ...dec, plan: 'A' }, { ...jan, plan: 'A' }], '2031-12-01', '2032-01-31'), []);
    assert.deepEqual(shown([dec, { ...jan, plan: 'B' }], '2031-12-01', '2032-01-31'), ['DEC:2031-12-25..2031-12-31']);
    assert.deepEqual(joinedAcrossYears([{ ...dec, plan: 'A' }, { ...jan, plan: 'A' }]).map((parts) => parts.map((one) => one.id)), [['DEC', 'JAN']]);
    // The מסגרת filter: above, beneath, another branch.
    assert.deepEqual(shown([dec, jan], '2031-12-01', '2032-01-31', { hideUnits: ['T1'] }), []);
    assert.deepEqual(shown([dec, jan], '2031-12-01', '2032-01-31', { hideUnits: ['P1'] }), ['DEC:2031-12-25..2032-01-05']);
    assert.deepEqual(shown([dec, jan], '2031-12-01', '2032-01-31', { hideUnits: ['T2'] }), ['DEC:2031-12-25..2032-01-05']);
  });

  test('the graph keeps two parts; the data is untouched; the print hides the joined item too', () => {
    const list = [dec, jan];
    const copy = structuredClone(list);
    stayEvents(list, UNITS, SPACES, filters(), '2031-12-01', '2032-01-31');
    assert.deepEqual(list, copy);
    assert.deepEqual(rowStays(list, 'approved', 'N').map((one) => one.id), ['DEC', 'JAN']);
    assert.deepEqual(holes(list, 'approved', 2031), []);
    assert.deepEqual(holes(list, 'approved', 2032), []);
    assert.equal(stayDisplay(undefined, false, true), 'none');
    assert.equal(stayDisplay('edges', false, true), 'none');
    // Only the calendar joins: the graph's files never use it.
    for (const file of ['OccupancyGraph.tsx', 'OccupancyRows.tsx']) assert.ok(!readComponent(file).includes('joinedAcrossYears'));
    assert.match(flat(readComponent('MonthCalendar.tsx')), /const staysShown = stayEvents\(stays, \[\.\.\.units\.values\(\)\], spaces, filters, from, addDays\(to, -1\)\);/);
  });
});

// ---------- the site ----------

const sampleStay = (fields: Partial<Stay>): Stay => ({
  id: `ST-${Math.random().toString(36).slice(2)}`, plan: 'approved', spaceId: '', unitId: '', start: '2098-01-01', end: '2098-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('"תעסוקה" years: the year-edge gaps and the joined parts on the site (SharePoint version)', () => {
  let site: Site;
  let adminApi: Api;
  /** The editor of T1, which owns draft B. */
  let owner: Api;
  let guest: Api;
  let database: Database;
  let north: any;
  let S1: any;
  let S1a: any;
  const stays = async (): Promise<Stay[]> => adminApi.reopen()('GET', '/api/stays');
  const setStays = (list: Stay[]) => database.mutate((draft) => {
    draft.stays = list;
  });

  before(async () => {
    site = await folderSite();
    adminApi = site.admin;
    const T1 = await adminApi('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
    S1 = await adminApi('POST', '/api/units', { name: 'גדוד 11', parentId: T1.id });
    S1a = await adminApi('POST', '/api/units', { name: 'פלוגה א', parentId: S1.id });
    for (const id of [S1.id, S1a.id]) await adminApi('PUT', `/api/units/${id}/schedulable`, { schedulable: true });
    await adminApi('PUT', '/api/occupancy/owners', { B: T1.id });
    north = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: T1.id });
    await adminApi('POST', '/api/users', { username: 'top1', fullName: 'top1', password: PASSWORD, role: EDITOR, unitId: T1.id });
    owner = site.visitor();
    await owner.login('top1');
    guest = site.visitor();
    database = new Database(new FolderStorage(site.folderUrl!));
  });
  after(() => site.close());

  test('approving draft A is refused for a gap at the end of December and one at the start of January; filled, it approves', async () => {
    await setStays([
      sampleStay({ id: 'A98', plan: 'A', spaceId: north.id, unitId: S1.id, start: '2098-01-01', end: '2098-12-20' }),
      sampleStay({ id: 'A99', plan: 'A', spaceId: north.id, unitId: S1.id, start: '2099-01-10', end: '2099-12-31' }),
    ]);
    for (const year of [2098, 2099]) {
      await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year }), refused(409, /רווחים/));
    }
    assert.ok(!(await stays()).some((one) => one.plan === 'approved'));
    // The administrator fills the end of December (draft A is the administrator's).
    await adminApi.reopen()('POST', '/api/stays', { plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2098-12-21', end: '2098-12-31' });
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2098 }), { changed: true });
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2099 }), refused(409, /רווחים/));
    await adminApi.reopen()('POST', '/api/stays', { plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2099-01-01', end: '2099-01-09' });
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2099 }), { changed: true });
    // The approved plan: two parts that adjoin (S1a, 21.12-31.12 and 1.1-9.1) - one item in the calendar, two in the data.
    const approved = (await stays()).filter((one) => one.plan === 'approved');
    assert.equal(approved.length, 4);
    const units = [S1, S1a].map((one) => ({ ...one, schedulable: true }));
    const items = stayEvents(approved, units, [north], filters(), '2098-12-01', '2099-01-31').map((event) => `${event.unitId === S1a.id ? 'a' : '1'}:${event.startDate}..${event.endDate}`);
    assert.deepEqual(items, ['1:2098-01-01..2098-12-20', 'a:2098-12-21..2099-01-09', '1:2099-01-10..2099-12-31']);
  });

  test('the owner\'s editor sees the gaps of its draft B per year; may not approve; a visitor sees the approved plan joined', async () => {
    await setStays([
      sampleStay({ id: 'P98', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2098-12-25', end: '2098-12-31' }),
      sampleStay({ id: 'P99', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-05' }),
      sampleStay({ id: 'B98', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2098-11-01', end: '2098-12-20' }),
      sampleStay({ id: 'B99', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2099-01-10', end: '2099-02-28' }),
    ]);
    const mine: Stay[] = await owner.reopen()('GET', '/api/stays');
    assert.deepEqual(holes(mine, 'B', 2098), [{ spaceId: north.id, from: '2098-12-21', to: '2098-12-31' }]);
    assert.deepEqual(holes(mine, 'B', 2099), [{ spaceId: north.id, from: '2099-01-01', to: '2099-01-09' }]);
    await assert.rejects(owner.reopen()('POST', '/api/occupancy/plans/B/approve', { year: 2098 }), refused(403));
    const seen: Stay[] = await guest.reopen()('GET', '/api/stays');
    assert.ok(seen.every((one) => one.plan === 'approved'));
    const units = [S1, S1a];
    assert.deepEqual(stayEvents(seen, units, [north], filters(), '2099-01-01', '2099-01-31').map((event) => `${event.stay.id}:${event.startDate}..${event.endDate}`), ['P98:2098-12-25..2099-01-05']);
  });
});
