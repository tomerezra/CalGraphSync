// SharePoint version only, "תעסוקה" package 2 (the graph): the pure helpers of the occupancy graph
// (occupancyGraph.ts - where things are drawn, where "+" stands, what a drag gives, the plan switch),
// the one check of a change of stays (stayChangeProblem, the graph's preview and the site's save),
// and the site's single-stay routes - who may, in every direction; the approved plan refused; a save
// made again after a missed read-back doubling nothing; nothing written to "שינויים אחרונים" - the
// event mark "הצגה בתעסוקה" (an administrator's, kept on an editor's save, in backups) and the columns
// of the graph that everyone gets, a visitor too.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import {
  applyGesture, borderDate, boundaryAt, dayAt, daysOf, daysText, endDate, movePlacement, newStayStart, planLabel, planUpdated, plusSpots,
  rowStays, spanOf, startDate, yearPeriod,
} from '../client/src/occupancyGraph.ts';
import {
  APPROVED_READ_ONLY, DRAFT_NOT_YOURS, isPermissionProblem, NOT_BELOW_YOU, RUNNING_ADMIN_ONLY, RUNNING_END_ONLY, stayChangeProblem,
} from '../client/src/occupancyRules.ts';
import { addDays, israelIsoDate } from '../client/src/dates.ts';
import { Database } from '../client/src/files/database.ts';
import { SPACES_FILE } from '../client/src/files/dataModel.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { ADMIN, type Space, type Stay, type Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';
import { readComponent } from './source.ts';

let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('the occupancy graph: geometry, "+", drags and the plan switch (pure, SharePoint version)', () => {
  test('a year: its days, where a stretch is drawn (cut to the year), and the day under the pointer in a right-to-left track', () => {
    assert.deepEqual(yearPeriod(2031), { from: '2031-01-01', to: '2031-12-31', totalDays: 365 });
    assert.equal(yearPeriod(2032).totalDays, 366);
    const { from, totalDays } = yearPeriod(2031);
    const january = spanOf({ start: '2031-01-01', end: '2031-01-31' }, from, totalDays)!;
    assert.deepEqual([january.start, Math.round(january.width * 365) / 100], [0, 31]);
    // A stay from the year before is cut at the first day; one wholly outside the year is not drawn.
    assert.equal(spanOf({ start: '2030-12-01', end: '2031-01-10' }, from, totalDays)!.start, 0);
    assert.equal(spanOf({ start: '2032-01-01', end: '2032-01-10' }, from, totalDays), null);
    // The first day starts at the right edge of the track.
    const track = { right: 1365, width: 365 };
    assert.equal(dayAt(track, 1364.5, from, totalDays), '2031-01-01');
    assert.equal(dayAt(track, 1365 - 31.5, from, totalDays), '2031-02-01');
    assert.equal(boundaryAt(track, 1365 - 31, from, totalDays), '2031-02-01');
    assert.equal(boundaryAt(track, 0, from, totalDays), '2032-01-01');
    assert.deepEqual([daysOf({ start: '2031-01-01', end: '2031-01-31' }), daysText(1), daysText(61)], [31, 'יום אחד', '61 ימים']);
  });

  test('"+": after the last stay and after a stay followed by a gap; the new stay starts the day after; never before today but by an administrator', () => {
    const a = stay({ start: '2031-01-01', end: '2031-01-31' });
    const b = stay({ start: '2031-02-01', end: '2031-02-28' });
    const c = stay({ start: '2031-04-01', end: '2031-04-30' });
    const row = rowStays([c, a, b, stay({ plan: 'A' })], 'B', 'north');
    assert.deepEqual(row.map((one) => one.id), [a.id, b.id, c.id]);
    assert.deepEqual(plusSpots(row).map((spot) => [spot.prev?.id, spot.next?.id ?? null]), [[b.id, c.id], [c.id, null]]);
    assert.deepEqual(plusSpots([]), [{ prev: null, next: null }]);
    assert.deepEqual(newStayStart({ prev: b, next: c }, '2031-01-15', false), { start: '2031-03-01', pickFrom: '' });
    // The day after has passed: an editor picks a first day from today on; an administrator does not.
    assert.deepEqual(newStayStart({ prev: b, next: c }, '2031-03-10', false), { start: null, pickFrom: '2031-03-10' });
    assert.deepEqual(newStayStart({ prev: b, next: c }, '2031-03-10', true), { start: '2031-03-01', pickFrom: '' });
    // An empty row: the first day is picked (from today on, but for an administrator).
    assert.deepEqual(newStayStart({ prev: null, next: null }, '2031-03-10', false), { start: null, pickFrom: '2031-03-10' });
    assert.deepEqual(newStayStart({ prev: null, next: null }, '2031-03-10', true), { start: null, pickFrom: '' });
  });

  test('drags: a handover kept inside the two stays; an end never into the next stay; a start never into the one before', () => {
    const first = stay({ start: '2031-01-01', end: '2031-01-31' });
    const second = stay({ start: '2031-02-01', end: '2031-02-28' });
    const third = stay({ start: '2031-04-01', end: '2031-04-30' });
    const row = [first, second, third];
    assert.equal(borderDate(first, second, '2031-02-10'), '2031-02-10');
    assert.equal(borderDate(first, second, '2030-12-20'), '2031-01-02');
    assert.equal(borderDate(first, second, '2031-03-20'), '2031-02-28');
    assert.equal(endDate(second, row, '2031-03-11'), '2031-03-10');
    assert.equal(endDate(second, row, '2031-05-01'), '2031-03-31');
    assert.equal(endDate(second, row, '2031-01-01'), '2031-02-01');
    assert.equal(startDate(third, row, '2031-03-15'), '2031-03-15');
    assert.equal(startDate(third, row, '2031-02-01'), '2031-03-01');
    assert.equal(startDate(third, row, '2031-06-01'), '2031-04-30');
    const changed = applyGesture(row, { type: 'border', first: first.id, second: second.id, date: '2031-02-10' });
    assert.deepEqual(changed.map(({ after: one }) => [one.start, one.end]), [['2031-01-01', '2031-02-09'], ['2031-02-10', '2031-02-28']]);
  });

  test('a bar dropped on another row: fills the gap it was dropped in exactly, else lands after the last stay as long as it was', () => {
    const moved = stay({ spaceId: 'south', start: '2031-01-01', end: '2031-01-10' });
    const one = stay({ start: '2031-01-01', end: '2031-01-31' });
    const two = stay({ start: '2031-03-01', end: '2031-03-31' });
    assert.deepEqual(movePlacement(moved, [one, two], '2031-02-14'), { start: '2031-02-01', end: '2031-02-28', fitted: true });
    assert.deepEqual(movePlacement(moved, [one, two], '2031-01-15'), { start: '2031-04-01', end: '2031-04-10', fitted: false });
    assert.deepEqual(movePlacement(moved, [], '2031-06-01'), { start: '2031-01-01', end: '2031-01-10', fitted: false });
  });

  test('the plan switch: the names (an owner gone - the administrator\'s), and "ריקה" or when a draft was last changed', () => {
    const units: Unit[] = [{ id: 'T1', name: 'חטיבה 7', parentId: '', color: '#ff4a4b', order: 1, icon: '' }];
    const settings = { draftOwners: { B: 'T1', C: 'gone' } };
    assert.deepEqual((['approved', 'A', 'B', 'C'] as const).map((plan) => planLabel(plan, settings, units)),
      ['מאושרת', "טיוטה א' – מנהל", "טיוטה ב' – חטיבה 7", "טיוטה ג' – מנהל"]);
    const now = new Date('2031-03-10T08:42:00.000Z');
    const stays = [stay({ plan: 'B', updatedAt: '2031-03-10T07:00:00.000Z' }), stay({ plan: 'B', updatedAt: '2031-03-10T08:42:00.000Z' }), stay({ plan: 'A', updatedAt: '2031-02-28T10:00:00.000Z' })];
    // Israel time (UTC+2 in March).
    assert.equal(planUpdated(stays, 'B', now), 'עודכנה היום 10:42');
    assert.equal(planUpdated(stays, 'A', now), 'עודכנה 28.02');
    assert.equal(planUpdated(stays, 'C', now), 'ריקה');
  });

  test('one check for the preview and the save: a handover counted together; a clash in words; who may - told apart', () => {
    const units: Unit[] = [
      { id: 'T1', name: 'T1', parentId: '', color: '#ff4a4b', order: 1, icon: '' },
      { id: 'A1', name: 'A1', parentId: 'T1', color: '#ff4a4b', order: 1, icon: '', schedulable: true },
      { id: 'A2', name: 'A2', parentId: 'T1', color: '#ff4a4b', order: 2, icon: '', schedulable: true },
    ];
    const spaces: Space[] = [{ id: 'north', name: 'צפון', unitId: 'T1', classification: 'ציבורי', active: true }];
    const rules = { units, spaces, settings: { draftOwners: { B: 'T1' } } };
    const editor = { role: EDITOR, unitId: 'T1' };
    const first = stay({ unitId: 'A1', start: '2031-05-01', end: '2031-05-31' });
    const second = stay({ unitId: 'A2', start: '2031-06-01', end: '2031-06-30' });
    const stays = [first, second];
    const today = '2031-03-10';
    // A handover: each stay alone would clash with the other's old days; together they fit.
    const handover = applyGesture(stays, { type: 'border', first: first.id, second: second.id, date: '2031-05-20' });
    assert.equal(stayChangeProblem(editor, rules, stays, handover, today), '');
    assert.match(stayChangeProblem(editor, rules, stays, [handover[1]], today), /תפוס על ידי A1/);
    // An editor never places their own מסגרת; the approved plan is read only for an administrator too.
    const own = { before: null, after: { id: 'n', plan: 'B' as const, spaceId: 'north', unitId: 'T1', start: '2031-07-01', end: '2031-07-31' } };
    assert.equal(stayChangeProblem(editor, rules, stays, [own], today), NOT_BELOW_YOU);
    assert.equal(stayChangeProblem({ role: ADMIN, unitId: '' }, rules, stays, [{ before: null, after: { ...own.after, plan: 'approved' } }], today), APPROVED_READ_ONLY);
    // A running stay: an editor moves only its end, to tomorrow or later; deleting it is an administrator's.
    const running = stay({ unitId: 'A1', start: '2031-03-01', end: '2031-03-31' });
    assert.equal(stayChangeProblem(editor, rules, [running], [{ before: running, after: { ...running, end: '2031-03-10' } }], today), RUNNING_END_ONLY);
    assert.equal(stayChangeProblem(editor, rules, [running], [{ before: running, after: null }], today), RUNNING_ADMIN_ONLY);
    assert.ok([NOT_BELOW_YOU, APPROVED_READ_ONLY, RUNNING_ADMIN_ONLY, DRAFT_NOT_YOURS].every(isPermissionProblem));
    assert.ok(!isPermissionProblem(RUNNING_END_ONLY) && !isPermissionProblem('צפון תפוס'));
  });
});

test('the date fields of the bubbles open their calendar on the stay\'s month; the event form keeps opening on today\'s (SharePoint version)', async () => {
  const flat = (text: string) => text.replace(/\s+/g, ' ');
  const field = flat(await fs.readFile(new URL('../client/src/DateField.tsx', import.meta.url), 'utf8'));
  // The optional month: only when the field has no day of its own; without it, today as before.
  assert.match(field, /export const pickerStart = \(value: string, openOn: string \| undefined, now: string\) => value \|\| openOn \|\| now;/);
  assert.match(field, /useState\(pickerStart\(value, openOn, now\)\)/);
  const graph = flat(readComponent('OccupancyGraph.tsx'));
  assert.match(graph, /<DateField label="עד תאריך" value=\{cutAtYear \? end : b\.end\} min=\{start\} max=\{yearEndOf\(start\)\} openOn=\{start\} required/);
  // The new-stay window's end, the three typed dates of a confirm, and the two dates of the edit window.
  assert.equal(graph.split('openOn=').length - 1, 6);
  assert.match(graph, /<DateField label="מתאריך" value=\{b\.start\} required openOn=\{stay\.start\}/);
  assert.match(graph, /<DateField label="עד תאריך" value=\{b\.end\} required min=\{b\.start \|\| undefined\} max=\{yearEndOf\(b\.start \|\| stay\.start\)\} openOn=\{b\.start \|\| stay\.end\}/);
  const form = readComponent('EventForm.tsx');
  assert.ok(!form.includes('openOn'));
});

// ---------- the site ----------

describe('"תעסוקה": the single-stay routes, in every direction (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** Editors: of the top מסגרת T7 (owner of draft B), of G14 beneath it (PA beneath G14), of G11 (nothing beneath), of T8 (owner of draft C). */
  let edT7: Api;
  let edG14: Api;
  let edG11: Api;
  let edT8: Api;
  let T7: Unit;
  let G11: Unit;
  let G12: Unit;
  let G14: Unit;
  let PA: Unit;
  let T8: Unit;
  let G13: Unit;
  let north: Space;
  let south: Space;
  const today = israelIsoDate(new Date());
  const staysOf = async (plan: string) => (await admin.reopen()('GET', `/api/stays?plan=${plan}`)) as Stay[];

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    const unit = (name: string, parentId: string) => admin('POST', '/api/units', { name, parentId });
    T7 = await unit('חטיבה 7', '');
    G11 = await unit('גדוד 11', T7.id);
    G12 = await unit('גדוד 12', T7.id);
    G14 = await unit('גדוד 14', T7.id);
    PA = await unit("פלוגה א'", G14.id);
    T8 = await unit('חטיבה 8', '');
    G13 = await unit('גדוד 13', T8.id);
    for (const one of [T7, G11, G12, G14, PA, T8, G13]) await admin('PUT', `/api/units/${one.id}/schedulable`, { schedulable: true });
    const users: [string, Unit][] = [['ed7', T7], ['ed14', G14], ['ed11', G11], ['ed8', T8]];
    for (const [username, of] of users) await admin('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId: of.id });
    const login = async (username: string) => {
      const api = site.visitor();
      await api.login(username);
      return api;
    };
    [edT7, edG14, edG11, edT8] = await Promise.all(['ed7', 'ed14', 'ed11', 'ed8'].map(login));
    north = await admin('POST', '/api/spaces', { name: 'צפון', unitId: T7.id, classification: 'ציבורי' });
    south = await admin('POST', '/api/spaces', { name: 'דרום', unitId: T8.id, classification: 'ציבורי' });
    await admin('PUT', '/api/occupancy/owners', { B: T7.id, C: T8.id });
  });
  after(() => site.close());

  const newStay = (api: Api, fields: Partial<Stay>) =>
    api.reopen()('POST', '/api/stays', { plan: 'B', spaceId: north.id, start: '2099-01-01', end: '2099-01-31', ...fields });

  test('a new stay: beneath the editor\'s own מסגרת only, in the draft of their top מסגרת; an administrator anywhere but the approved plan; a visitor never', async () => {
    const changesBefore = (await admin.reopen()('GET', '/api/changes')).length;
    // A unit beneath (the editor of the top מסגרת places a battalion).
    const placed = await newStay(edT7, { unitId: G11.id });
    assert.equal(placed.updatedBy, 'ed7');
    // Their own מסגרת: never (user: "עורך לא יכול לשבץ את המסגרת של עצמו").
    await assert.rejects(newStay(edT7, { unitId: T7.id, start: '2099-02-01', end: '2099-02-28' }), refused(403, /מתחת למסגרת שלך/));
    // The editor of G14: the company beneath it - yes; G14 itself, or a sibling battalion - no.
    await newStay(edG14, { unitId: PA.id, start: '2099-02-01', end: '2099-02-28' });
    await assert.rejects(newStay(edG14, { unitId: G14.id, start: '2099-03-01', end: '2099-03-31' }), refused(403));
    await assert.rejects(newStay(edG14, { unitId: G12.id, start: '2099-03-01', end: '2099-03-31' }), refused(403));
    // The unit above places what is beneath the unit below too.
    await newStay(edT7, { unitId: PA.id, spaceId: south.id, start: '2099-03-01', end: '2099-03-31' });
    // Nothing beneath: only looks.
    await assert.rejects(newStay(edG11, { unitId: G11.id, start: '2099-04-01', end: '2099-04-30' }), refused(403, /אין לך הרשאה לערוך את הטיוטה/));
    // Another branch: not in draft B (T7's); in their own draft C - their own units beneath.
    await assert.rejects(newStay(edT8, { unitId: G13.id, start: '2099-04-01', end: '2099-04-30' }), refused(403));
    await newStay(edT8, { plan: 'C', unitId: G13.id, start: '2099-04-01', end: '2099-04-30' });
    await assert.rejects(newStay(edT7, { plan: 'C', unitId: G11.id, start: '2099-05-01', end: '2099-05-31' }), refused(403));
    // Draft A is the administrator's; the approved plan is read only for everyone, the administrator too.
    await assert.rejects(newStay(edT7, { plan: 'A', unitId: G11.id }), refused(403));
    await newStay(admin, { plan: 'A', unitId: T7.id });
    await assert.rejects(newStay(admin, { plan: 'approved', unitId: G11.id }), refused(403, new RegExp(APPROVED_READ_ONLY)));
    await assert.rejects(newStay(site.visitor(), { unitId: G11.id }), refused(401));
    // A clash: the space taken, or the מסגרת elsewhere - refused with the reason (and not a permission).
    await assert.rejects(newStay(edT7, { unitId: G12.id, start: '2099-01-15', end: '2099-02-15' }), refused(400, /תפוס על ידי גדוד 11/));
    await assert.rejects(newStay(edT7, { unitId: G11.id, spaceId: south.id, start: '2099-01-20', end: '2099-01-25' }), refused(400, /גדוד 11 כבר ב'צפון'/));
    // A new stay never starts before today, but for an administrator.
    await assert.rejects(newStay(edT7, { unitId: G12.id, start: addDays(today, -3), end: addDays(today, 3) }), refused(400, /לא יכול להתחיל לפני היום/));
    // Nothing in "שינויים אחרונים" (user: only a plan's approval is logged).
    assert.equal((await admin.reopen()('GET', '/api/changes')).length, changesBefore);
  });

  test('changing a stay: its version, the rules again (a running stay - its end only), a handover saved whole or not at all, and deleting', async () => {
    const [mine] = (await staysOf('B')).filter((one) => one.unitId === G11.id);
    // Shortened by the editor of the unit above.
    const shorter = await edT7.reopen()('PUT', `/api/stays/${mine.id}`, { end: '2099-01-25', version: mine.version });
    assert.deepEqual([shorter.end, shorter.version], ['2099-01-25', 2]);
    // On an old version: refused.
    await assert.rejects(edT7.reopen()('PUT', `/api/stays/${mine.id}`, { end: '2099-01-28', version: mine.version }), refused(409));
    // The editor below (G14) may not change G11's stay; nor another branch's editor.
    await assert.rejects(edG14.reopen()('PUT', `/api/stays/${mine.id}`, { end: '2099-01-28', version: 2 }), refused(403));
    await assert.rejects(edT8.reopen()('PUT', `/api/stays/${mine.id}`, { end: '2099-01-28', version: 2 }), refused(403));
    // Lengthened into the company's stay after it: a clash, refused with the reason.
    await assert.rejects(edT7.reopen()('PUT', `/api/stays/${mine.id}`, { end: '2099-02-05', version: 2 }), refused(400, /תפוס על ידי פלוגה א'/));
    const back = await edT7.reopen()('PUT', `/api/stays/${mine.id}`, { end: '2099-01-31', version: 2 });
    // A handover with the company's stay right after it: both saved together.
    const company = (await staysOf('B')).find((one) => one.unitId === PA.id && one.spaceId === north.id)!;
    const [g11, pa] = await edT7.reopen()('POST', '/api/stays/handover', {
      first: back.id, second: company.id, date: '2099-02-10', firstVersion: back.version, secondVersion: company.version,
    });
    assert.deepEqual([g11.end, pa.start], ['2099-02-09', '2099-02-10']);
    // A handover that would put G11 in two spaces at once is refused whole: neither stay changes.
    await admin.reopen()('POST', '/api/stays', { plan: 'B', spaceId: south.id, unitId: G11.id, start: '2099-02-20', end: '2099-02-25' });
    await assert.rejects(edT7.reopen()('POST', '/api/stays/handover', {
      first: g11.id, second: pa.id, date: '2099-02-25', firstVersion: g11.version, secondVersion: pa.version,
    }), refused(400, /גדוד 11 כבר ב'דרום'/));
    const kept = await staysOf('B');
    assert.deepEqual([kept.find((one) => one.id === g11.id)!.end, kept.find((one) => one.id === pa.id)!.start], ['2099-02-09', '2099-02-10']);
    // A running stay (it started today): the editor moves its end to tomorrow or later, never its start, and may not delete it.
    const running = await admin.reopen()('POST', '/api/stays', { plan: 'B', spaceId: south.id, unitId: G12.id, start: today, end: addDays(today, 10) });
    await assert.rejects(edT7.reopen()('PUT', `/api/stays/${running.id}`, { end: today, version: 1 }), refused(400, new RegExp(RUNNING_END_ONLY)));
    await assert.rejects(edT7.reopen()('PUT', `/api/stays/${running.id}`, { start: addDays(today, 1), version: 1 }), refused(403));
    await edT7.reopen()('PUT', `/api/stays/${running.id}`, { end: addDays(today, 1), version: 1 });
    await assert.rejects(edT7.reopen()('DELETE', `/api/stays/${running.id}?version=2`), refused(403, new RegExp(RUNNING_ADMIN_ONLY)));
    // Deleting is on the version the screen has, as a change is: an old one is refused.
    await assert.rejects(admin.reopen()('DELETE', `/api/stays/${running.id}?version=1`), refused(409, /עודכן בינתיים/));
    await assert.rejects(admin.reopen()('DELETE', `/api/stays/${running.id}`), refused(409));
    await admin.reopen()('DELETE', `/api/stays/${running.id}?version=2`);
    // A future stay: deleted by the editor above it; a visitor may not; one already gone is not found.
    await assert.rejects(site.visitor()('DELETE', `/api/stays/${pa.id}?version=${pa.version}`), refused(401));
    await edT7.reopen()('DELETE', `/api/stays/${pa.id}?version=${pa.version}`);
    assert.ok(!(await staysOf('B')).some((one) => one.id === pa.id));
    await assert.rejects(edT7.reopen()('DELETE', `/api/stays/${pa.id}?version=${pa.version}`), refused(404));
    // Moved to another space, as the graph does; not by the editor below, whose unit it is not.
    await assert.rejects(edG14.reopen()('PUT', `/api/stays/${g11.id}`, { spaceId: south.id, start: '2099-03-05', end: '2099-03-20', version: g11.version }), refused(403));
    const moved = await edT7.reopen()('PUT', `/api/stays/${g11.id}`, { spaceId: south.id, start: '2099-04-05', end: '2099-04-20', version: g11.version });
    assert.equal(moved.spaceId, south.id);
  });

  test('an inactive space: nothing changes in it - not placed, changed, moved in or out, handed over or deleted - for the administrator too; its stays stay', async () => {
    const closed = await admin.reopen()('POST', '/api/spaces', { name: 'בסיס ים', unitId: T7.id, classification: 'ציבורי' });
    const one = await admin.reopen()('POST', '/api/stays', { plan: 'A', spaceId: closed.id, unitId: G12.id, start: '2099-08-01', end: '2099-08-31' });
    const two = await admin.reopen()('POST', '/api/stays', { plan: 'A', spaceId: closed.id, unitId: G13.id, start: '2099-09-01', end: '2099-09-30' });
    const outside = await admin.reopen()('POST', '/api/stays', { plan: 'A', spaceId: north.id, unitId: G13.id, start: '2099-11-01', end: '2099-11-30' });
    await admin.reopen()('PUT', `/api/spaces/${closed.id}`, { active: false });
    const inactive = /המרחב 'בסיס ים' לא פעיל/;
    for (const api of [admin, edT7]) {
      await assert.rejects(api.reopen()('POST', '/api/stays', { plan: api === admin ? 'A' : 'B', spaceId: closed.id, unitId: G11.id, start: '2099-10-01', end: '2099-10-31' }), refused(400, inactive));
    }
    await assert.rejects(admin.reopen()('PUT', `/api/stays/${one.id}`, { end: '2099-08-20', version: one.version }), refused(400, inactive));
    await assert.rejects(admin.reopen()('PUT', `/api/stays/${one.id}`, { spaceId: north.id, version: one.version }), refused(400, inactive));
    await assert.rejects(admin.reopen()('PUT', `/api/stays/${outside.id}`, { spaceId: closed.id, start: '2099-10-01', end: '2099-10-31', version: outside.version }), refused(400, inactive));
    await assert.rejects(admin.reopen()('POST', '/api/stays/handover', {
      first: one.id, second: two.id, date: '2099-08-20', firstVersion: one.version, secondVersion: two.version,
    }), refused(400, inactive));
    await assert.rejects(admin.reopen()('DELETE', `/api/stays/${one.id}?version=${one.version}`), refused(400, inactive));
    // Its stays are there as they were.
    const kept = (await staysOf('A')).filter((stay) => stay.spaceId === closed.id);
    assert.deepEqual(kept.map((stay) => [stay.id, stay.start, stay.end, stay.version]), [[one.id, '2099-08-01', '2099-08-31', 1], [two.id, '2099-09-01', '2099-09-30', 1]]);
  });

  test('a visitor sees the approved plan only, and gets the columns: holidays and every marked event (title and dates only), a local one too', async () => {
    const holidays = await admin('POST', '/api/layers', { name: 'חגים', color: '#fec000', kind: 'חגים' });
    await admin.reopen()('POST', '/api/events', { title: 'פסח', startDate: '2099-04-10', endDate: '2099-04-16', layerId: holidays.id, unitId: '', categoryId: '' });
    // A local event of T8, marked by the administrator: everyone gets its column (user, "2").
    await admin.reopen()('POST', '/api/events', {
      title: 'תרגיל אוגדתי', startDate: '2099-06-14', endDate: '2099-06-17', unitId: T8.id, categoryId: 'C-EVENT', internal: true, showInOccupancy: true,
    });
    await admin.reopen()('POST', '/api/events', { title: 'לא מסומן', startDate: '2099-06-01', endDate: '2099-06-01', unitId: T8.id, categoryId: 'C-EVENT' });
    const visitor = site.visitor();
    assert.ok(!(await visitor('GET', '/api/events?from=2099-01-01&to=2099-12-31')).some((event: any) => event.title === 'תרגיל אוגדתי'));
    const columns = await visitor('GET', '/api/occupancy/columns?from=2099-01-01&to=2099-12-31');
    assert.deepEqual(columns.marked.map((column: any) => Object.keys(column).sort()), [['endDate', 'id', 'startDate', 'title']]);
    // Its key is made up, never the event's id: nothing leads from the column to the hidden event.
    const hidden = (await admin.reopen()('GET', '/api/events?from=2099-01-01&to=2099-12-31&internal=1')).find((event: any) => event.title === 'תרגיל אוגדתי');
    assert.equal(columns.marked[0].id, 'M1');
    assert.notEqual(columns.marked[0].id, hidden.id);
    assert.ok(!JSON.stringify(columns).includes(hidden.id));
    await assert.rejects(visitor('GET', `/api/events/${columns.marked[0].id}`), refused(404));
    assert.deepEqual(columns.marked.map((column: any) => column.title), ['תרגיל אוגדתי']);
    assert.deepEqual(columns.holidays.map((column: any) => [column.title, column.color]), [['פסח', '#fec000']]);
    // Another period: none.
    assert.deepEqual((await visitor('GET', '/api/occupancy/columns?from=2098-01-01&to=2098-12-31')).marked, []);
    assert.ok((await visitor('GET', '/api/stays')).every((one: Stay) => one.plan === 'approved'));
  });

  test('"הצגה בתעסוקה": set by an administrator only, kept on an editor\'s save, in the change log, and through a backup and its restore', async () => {
    const marked = await admin.reopen()('POST', '/api/events', {
      title: 'כנס מפקדים', startDate: '2099-02-21', endDate: '2099-02-21', unitId: G11.id, categoryId: 'C-EVENT', showInOccupancy: true,
    });
    assert.equal(marked.showInOccupancy, true);
    // An editor's save (other fields, or the mark itself sent as false) keeps it.
    const edited = await edT7.reopen()('PUT', `/api/events/${marked.id}`, { ...marked, title: 'כנס מפקדים חטיבתי', showInOccupancy: false });
    assert.equal(edited.showInOccupancy, true);
    // An editor's new event never has it.
    const theirs = await edT7.reopen()('POST', '/api/events', {
      title: 'של העורך', startDate: '2099-02-22', endDate: '2099-02-22', unitId: G11.id, categoryId: 'C-EVENT', showInOccupancy: true,
    });
    assert.equal(theirs.showInOccupancy, undefined);
    // The administrator clears it: the change log names it.
    const cleared = await admin.reopen()('PUT', `/api/events/${marked.id}`, { ...edited, showInOccupancy: false });
    assert.equal(cleared.showInOccupancy, undefined);
    const line = (await admin.reopen()('GET', '/api/changes')).find((change: any) => change.eventId === marked.id && change.action === 'עדכון' && change.user === 'admin');
    assert.deepEqual(line.changed, ['הצגה בתעסוקה']);
    await admin.reopen()('PUT', `/api/events/${marked.id}`, { ...cleared, showInOccupancy: true });
    // Backed up, cleared, restored: marked again.
    await admin.reopen()('POST', '/api/backups');
    const backup = (await admin.reopen()('GET', '/api/backups')).find((candidate: any) => candidate.label === 'גיבוי ידני');
    const content = JSON.parse(await fs.readFile(path.join(site.dataDir!, backup.name), 'utf8'));
    assert.equal(content.events.find((event: any) => event.id === marked.id).showInOccupancy, true);
    const now = (await admin.reopen()('GET', `/api/events/${marked.id}`));
    await admin.reopen()('PUT', `/api/events/${marked.id}`, { ...now, showInOccupancy: false });
    await admin.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    assert.equal((await admin.reopen()('GET', `/api/events/${marked.id}`)).showInOccupancy, true);
    // Its events file carries this version of the site (the guard against an older page).
    const files = await fs.readdir(site.dataDir!);
    const holder = [];
    for (const name of files.filter((file) => file.startsWith('calendar-events-'))) {
      const file = JSON.parse(await fs.readFile(path.join(site.dataDir!, name), 'utf8'));
      if (file.events?.some((event: any) => event.id === marked.id)) holder.push(file.siteVersion);
    }
    assert.equal(holder.length, 1);
    assert.ok(holder[0]);
  });
});

describe('"תעסוקה": single-stay saves made again after a missed read-back (SharePoint version)', () => {
  test('a new stay, a change, a handover and a delete: each made once - nothing doubled or lost', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const unitA = await adminApi('POST', '/api/units', { name: 'א', parentId: 'U-ROOT' });
      const unitB = await adminApi('POST', '/api/units', { name: 'ב', parentId: 'U-ROOT' });
      for (const one of [unitA, unitB]) await adminApi('PUT', `/api/units/${one.id}/schedulable`, { schedulable: true });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT' });
      const spacesOnly = { file: (name: string) => name === SPACES_FILE };
      const created = await withMissedCheck(adminApi, () => adminApi('POST', '/api/stays', {
        plan: 'A', spaceId: space.id, unitId: unitA.id, start: '2099-01-01', end: '2099-01-31',
      }), spacesOnly);
      const second = await adminApi('POST', '/api/stays', { plan: 'A', spaceId: space.id, unitId: unitB.id, start: '2099-02-01', end: '2099-02-28' });
      assert.equal((await adminApi('GET', '/api/stays')).length, 2);
      const changed = await withMissedCheck(adminApi, () => adminApi('PUT', `/api/stays/${second.id}`, { end: '2099-03-10', version: second.version }), spacesOnly);
      assert.deepEqual([changed.end, changed.version], ['2099-03-10', 2]);
      const [first, next] = await withMissedCheck(adminApi, () => adminApi('POST', '/api/stays/handover', {
        first: created.id, second: second.id, date: '2099-01-20', firstVersion: created.version, secondVersion: changed.version,
      }), spacesOnly);
      assert.deepEqual([first.end, first.version, next.start, next.version], ['2099-01-19', 2, '2099-01-20', 3]);
      // Deleted on its version; made again after the missed check (the stay already gone): no error.
      await withMissedCheck(adminApi, () => adminApi('DELETE', `/api/stays/${first.id}?version=${first.version}`), spacesOnly);
      const left = await adminApi('GET', '/api/stays');
      assert.deepEqual(left.map((one: Stay) => [one.id, one.start, one.end]), [[second.id, '2099-01-20', '2099-03-10']]);
      // Saves on one stay do not reach "שינויים אחרונים".
      assert.equal((await adminApi('GET', '/api/changes')).length, 0);
      // The stays file through a plain read of the folder too: one copy of each.
      const database = new Database(new FolderStorage(lib.folderUrl));
      assert.equal((await database.read())!.stays.length, 1);
    } finally {
      await lib.close();
    }
  });
});
