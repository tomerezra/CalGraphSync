// SharePoint version only, "תעסוקה" package 1 (the foundation): the rules of spaces, stays and plans
// (occupancyRules.ts) - who may place which מסגרת in which plan, the past, clashes, gaps, compare,
// the lengths of a new stay, a מסגרת deleted, approving, copying and emptying a draft - and the files:
// spaces and the "ניתן לשיבוץ" mark in the settings, the stays in calendar-spaces.txt, backups and
// restores, safety copies, the health check, a damaged file, the version guard and saves made again.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import {
  APPROVED_READ_ONLY, approveDraft, approvalLine, clashes, clashText, compareToApproved, copyPlan, DRAFT_NOT_YOURS,
  draftOwner, draftOwnersProblem, durationChoices, liveDraftOwners, requestDeletionNote, freeUnits, futureStaysOf, holes, HOLES_BLOCK_APPROVAL, idsOnce, mayEditPlan,
  mayResetDraft, maySeePlan, monthsEnd, NOT_BELOW_YOU, NOT_SCHEDULABLE, OCCUPANCY_COLORS, occupancyColorOf, ownerChangeText,
  PAST_ADMIN_ONLY, placeableUnits, placementProblem, removeUnitStays, resetDraft, RUNNING_ADMIN_ONLY, RUNNING_END_ONLY, SAME_DRAFT_OWNER,
  OWNER_NOT_TOP, SPACE_INACTIVE, SPACE_NOT_ALLOWED, STARTS_BEFORE_TODAY, timeProblem, unitDeletionEffect, unitDeletionNote, weeksEnd,
} from '../client/src/occupancyRules.ts';
import { classificationAllows, classificationOf } from '../client/src/locationRules.ts';
import { addDays, israelIsoDate } from '../client/src/dates.ts';
import { decode, decodeSettings, decodeSpaces } from '../client/src/files/dataDecode.ts';
import { wholeText } from '../client/src/files/dataFiles.ts';
import { Database, emptyData, NEWER_VERSION, SPACES_FILE } from '../client/src/files/database.ts';
import { SPACES_DAMAGED_SAVE } from '../client/src/files/rules.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { ADMIN, type Space, type Stay, type Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';

// ---------- fixtures of the pure rules ----------

const unit = (id: string, parentId = '', extra: Partial<Unit> = {}): Unit =>
  ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true, ...extra });
/**
 * Two branches: T1 > A > (A1, A2), and T2 > B. Every one schedulable except A2.
 */
const UNITS: Unit[] = [
  unit('T1'), unit('A', 'T1'), unit('A1', 'A'), unit('A2', 'A', { schedulable: false }), unit('T2'), unit('B', 'T2'),
];
const SETTINGS = { draftOwners: { B: 'T1', C: 'T2' } };
const space = (id: string, unitId: string, classification: Space['classification'] = 'ציבורי', active = true): Space =>
  ({ id, name: id, unitId, classification, active });
const SPACES: Space[] = [space('north', 'T1'), space('south', 'T2', 'משותף'), space('local', 'A', 'מקומי'), space('closed', 'T1', 'ציבורי', false)];
const RULES = { units: UNITS, spaces: SPACES, settings: SETTINGS };
const admin = { role: ADMIN, unitId: '' };
const editorOf = (unitId: string) => ({ role: EDITOR, unitId });
let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const TODAY = '2031-03-10';

describe('occupancy rules (pure, SharePoint version)', () => {
  test('spaces reuse the classification rules of the places of the list: checked against the placed מסגרת', () => {
    const local = SPACES[2];
    // מקומי of A: A and those beneath it; not the one above, not another branch.
    assert.deepEqual(['A', 'A1', 'T1', 'B'].map((id) => classificationAllows(local, id, UNITS)), [true, true, false, false]);
    // משותף of T2: the whole group of T2 only.
    assert.deepEqual(['B', 'T2', 'A'].map((id) => classificationAllows(SPACES[1], id, UNITS)), [true, true, false]);
    assert.ok(['A', 'B', 'T1'].every((id) => classificationAllows(SPACES[0], id, UNITS)));
    // A top מסגרת has no מקומי.
    assert.equal(classificationOf(space('x', 'T1', 'מקומי'), UNITS), 'משותף');
  });

  test('who places what: never in the approved plan; an editor only beneath their own מסגרת, in the draft of their top מסגרת', () => {
    const sorted = (set: Set<string>) => [...set].sort();
    assert.deepEqual(sorted(placeableUnits(admin, UNITS, SETTINGS, 'approved')), []);
    // The administrator: every schedulable מסגרת, in every draft (A2 is not schedulable).
    assert.deepEqual(sorted(placeableUnits(admin, UNITS, SETTINGS, 'A')), ['A', 'A1', 'B', 'T1', 'T2']);
    // The editor of T1 (owner of B): beneath their own - never T1 itself.
    assert.deepEqual(sorted(placeableUnits(editorOf('T1'), UNITS, SETTINGS, 'B')), ['A', 'A1']);
    // The editor of A: beneath A only - not A, not the unit above.
    assert.deepEqual(sorted(placeableUnits(editorOf('A'), UNITS, SETTINGS, 'B')), ['A1']);
    // The editor of A1: nothing beneath - only looks.
    assert.deepEqual(sorted(placeableUnits(editorOf('A1'), UNITS, SETTINGS, 'B')), []);
    assert.equal(mayEditPlan(editorOf('A1'), UNITS, SETTINGS, 'B'), false);
    // Another branch's draft, draft A, and the approved plan: nothing.
    assert.deepEqual(sorted(placeableUnits(editorOf('T1'), UNITS, SETTINGS, 'C')), []);
    assert.deepEqual(sorted(placeableUnits(editorOf('T1'), UNITS, SETTINGS, 'A')), []);
    assert.deepEqual(sorted(placeableUnits(editorOf('T2'), UNITS, SETTINGS, 'C')), ['B']);
    // A visitor: nothing anywhere; sees only the approved plan.
    assert.deepEqual(sorted(placeableUnits(null, UNITS, SETTINGS, 'B')), []);
    assert.deepEqual([maySeePlan(null, 'approved'), maySeePlan(null, 'B'), maySeePlan(editorOf('A1'), 'C')], [true, false, true]);
    assert.deepEqual(['approved', 'A', 'B', 'C'].map((plan: any) => mayEditPlan(admin, UNITS, SETTINGS, plan)), [false, true, true, true]);
    assert.equal(mayResetDraft(editorOf('T1'), UNITS, SETTINGS, 'B'), true);
    assert.equal(mayResetDraft(editorOf('T1'), UNITS, SETTINGS, 'C'), false);
    // An owner deleted (or never chosen): the draft is the administrator's only.
    const gone = { draftOwners: { B: 'T-GONE' } };
    assert.equal(draftOwner(gone, UNITS, 'B'), undefined);
    assert.equal(mayEditPlan(editorOf('T1'), UNITS, gone, 'B'), false);
    assert.equal(mayEditPlan(admin, UNITS, gone, 'B'), true);
    // An owner that is not a top מסגרת counts as none.
    assert.equal(draftOwner({ draftOwners: { B: 'A' } }, UNITS, 'B'), undefined);
  });

  test('placing a stay: the plan, the מסגרת, schedulable, the space active and open to it; a stay kept as it is is not checked again', () => {
    const asEditor = editorOf('T1');
    assert.equal(placementProblem(admin, RULES, stay({ plan: 'approved' })), APPROVED_READ_ONLY);
    assert.equal(placementProblem(asEditor, RULES, stay({ plan: 'C', unitId: 'A1' })), DRAFT_NOT_YOURS);
    assert.equal(placementProblem(asEditor, RULES, stay({ unitId: 'T1' })), NOT_BELOW_YOU);
    assert.equal(placementProblem(editorOf('A'), RULES, stay({ unitId: 'A' })), NOT_BELOW_YOU);
    assert.equal(placementProblem(asEditor, RULES, stay({ unitId: 'B' })), NOT_BELOW_YOU);
    assert.equal(placementProblem(asEditor, RULES, stay({ unitId: 'A1' })), '');
    // Not schedulable - the administrator too.
    assert.equal(placementProblem(admin, RULES, stay({ unitId: 'A2' })), NOT_SCHEDULABLE('A2'));
    assert.equal(placementProblem(admin, RULES, stay({ spaceId: 'closed' })), SPACE_INACTIVE('closed'));
    assert.equal(placementProblem(admin, RULES, stay({ spaceId: 'south', unitId: 'A1' })), SPACE_NOT_ALLOWED('A1', 'south'));
    assert.equal(placementProblem(admin, RULES, stay({ spaceId: 'local', unitId: 'T1' })), SPACE_NOT_ALLOWED('T1', 'local'));
    assert.equal(placementProblem(admin, RULES, stay({ spaceId: 'local', unitId: 'A1' })), '');
    // Kept as it is (only its days change): an inactive or narrowed space, an unmarked מסגרת - allowed.
    const old = stay({ spaceId: 'closed', unitId: 'A2' });
    assert.equal(placementProblem(admin, RULES, { ...old, end: '2031-02-10' }, old), '');
    // Moved to another space: checked like a new one.
    assert.equal(placementProblem(admin, RULES, { ...old, spaceId: 'north' }, old), NOT_SCHEDULABLE('A2'));
    assert.equal(placementProblem(admin, RULES, stay({ end: '2030-12-01' })), 'תאריך הסיום לפני תאריך ההתחלה');
  });

  test('the past: only the administrator changes it; a running stay - only its end, to tomorrow or later', () => {
    const asEditor = editorOf('T1');
    const past = stay({ start: '2031-01-01', end: '2031-03-09' });
    const running = stay({ start: '2031-03-01', end: '2031-04-30' });
    const future = stay({ start: '2031-03-10', end: '2031-04-30' });
    assert.equal(timeProblem(asEditor, past, { ...past, end: '2031-03-20' }, TODAY), PAST_ADMIN_ONLY);
    assert.equal(timeProblem(asEditor, past, null, TODAY), PAST_ADMIN_ONLY);
    assert.equal(timeProblem(asEditor, running, { ...running, end: '2031-03-11' }, TODAY), '');
    assert.equal(timeProblem(asEditor, running, { ...running, end: '2031-05-31' }, TODAY), '');
    assert.equal(timeProblem(asEditor, running, { ...running, end: TODAY }, TODAY), RUNNING_END_ONLY);
    assert.equal(timeProblem(asEditor, running, { ...running, start: '2031-03-02' }, TODAY), RUNNING_ADMIN_ONLY);
    assert.equal(timeProblem(asEditor, running, { ...running, spaceId: 'south' }, TODAY), RUNNING_ADMIN_ONLY);
    assert.equal(timeProblem(asEditor, running, null, TODAY), RUNNING_ADMIN_ONLY);
    // A stay starting today is running (start <= today <= end, as for a deleted מסגרת): an editor may
    // not delete it nor move its start, only lengthen it.
    assert.equal(timeProblem(asEditor, future, null, TODAY), RUNNING_ADMIN_ONLY);
    assert.equal(timeProblem(asEditor, future, { ...future, start: '2031-03-11' }, TODAY), RUNNING_ADMIN_ONLY);
    assert.equal(timeProblem(asEditor, future, { ...future, end: '2031-05-31' }, TODAY), '');
    assert.equal(timeProblem(admin, future, null, TODAY), '');
    assert.equal(unitDeletionEffect([future], future.unitId, TODAY).cut, 1, 'the same meaning of running');
    const tomorrow = stay({ start: '2031-03-11', end: '2031-04-30' });
    assert.equal(timeProblem(asEditor, tomorrow, null, TODAY), '');
    assert.equal(timeProblem(asEditor, null, stay({ start: '2031-03-09' }), TODAY), STARTS_BEFORE_TODAY);
    assert.equal(timeProblem(asEditor, null, stay({ start: TODAY }), TODAY), '');
    assert.equal(timeProblem(asEditor, tomorrow, { ...tomorrow, start: '2031-03-09' }, TODAY), STARTS_BEFORE_TODAY);
    for (const [before, after] of [[past, null], [running, { ...running, start: '2030-01-01' }], [null, stay({ start: '2020-01-01' })]] as const) {
      assert.equal(timeProblem(admin, before, after, TODAY), '');
    }
  });

  test('clashes: one מסגרת per space, a מסגרת in one space at a time; a parent and its child apart; another plan does not count', () => {
    const north = stay({ id: 'N', spaceId: 'north', unitId: 'A', start: '2031-01-01', end: '2031-01-31' });
    const south = stay({ id: 'S', spaceId: 'south', unitId: 'B', start: '2031-01-15', end: '2031-02-15' });
    const other = stay({ id: 'O', plan: 'C', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31' });
    const all = [north, south, other];
    // The same space, on a shared day (both ends count).
    assert.deepEqual(clashes(all, { plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-01-31', end: '2031-02-05' }).map((c) => [c.kind, c.stay.id]), [['space', 'N']]);
    assert.deepEqual(clashes(all, { plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-02-01', end: '2031-02-05' }), []);
    // The same מסגרת elsewhere.
    const elsewhere = clashes(all, { plan: 'B', spaceId: 'local', unitId: 'B', start: '2031-02-01', end: '2031-02-05' });
    assert.deepEqual(elsewhere.map((c) => [c.kind, c.stay.id]), [['unit', 'S']]);
    assert.equal(clashText(elsewhere[0], UNITS, SPACES), "B כבר ב'south' עד 15.02");
    // A1 beneath A: in another space at the same time - allowed.
    assert.deepEqual(clashes(all, { plan: 'B', spaceId: 'local', unitId: 'A1', start: '2031-01-10', end: '2031-01-20' }), []);
    // The stay itself is not a clash.
    assert.deepEqual(clashes(all, { ...north, end: '2031-01-10' }), []);
  });

  test('gaps of a space (they block approval), and a draft compared with the approved plan', () => {
    const list = [
      stay({ id: 'a1', plan: 'A', spaceId: 'north', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'a2', plan: 'A', spaceId: 'north', start: '2031-02-05', end: '2031-02-28' }),
      stay({ id: 'a3', plan: 'A', spaceId: 'south', start: '2031-01-01', end: '2031-01-31', unitId: 'B' }),
      stay({ id: 'a4', plan: 'A', spaceId: 'south', start: '2031-02-01', end: '2031-02-28', unitId: 'B' }),
    ];
    assert.deepEqual(holes(list, 'A'), [{ spaceId: 'north', from: '2031-02-01', to: '2031-02-04' }]);
    assert.deepEqual(holes(list, 'B'), []);
    const approved = [
      stay({ id: 'p1', plan: 'approved', spaceId: 'north', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'p2', plan: 'approved', spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'p3', plan: 'approved', spaceId: 'local', start: '2031-01-01', end: '2031-01-31' }),
    ];
    const draft = [
      stay({ id: 'd1', plan: 'B', originId: 'p1', spaceId: 'north', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'd2', plan: 'B', originId: 'p2', spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-02-20' }),
      stay({ id: 'd3', plan: 'B', spaceId: 'north', start: '2031-02-01', end: '2031-02-20' }),
    ];
    const result = compareToApproved([...approved, ...draft], 'B');
    assert.deepEqual(result.added.map((s) => s.id), ['d3']);
    assert.deepEqual(result.changed.map((c) => [c.before.id, c.after.id]), [['p2', 'd2']]);
    assert.deepEqual(result.removed.map((s) => s.id), ['p3']);
  });

  test('a new stay: 7 weeks, 4 months, cut before the next stay, and disabled with the reason when the מסגרת is elsewhere', () => {
    assert.equal(weeksEnd('2031-03-01', 7), '2031-04-18');
    assert.equal(monthsEnd('2031-03-01', 4), '2031-06-30');
    assert.equal(monthsEnd('2031-10-31', 4), '2032-02-28');
    const units = [...UNITS, unit('G11', 'T2', { name: 'גדוד 11' })];
    const spaces = [...SPACES, { ...space('darom', 'T2'), name: 'דרום' }];
    const list = [
      // The next stay in north starts 2031-05-01: "4 חודשים" is cut to 2031-04-30.
      stay({ plan: 'A', spaceId: 'north', unitId: 'B', start: '2031-05-01', end: '2031-06-30' }),
      // גדוד 11 is in "דרום" from 20.07.
      stay({ plan: 'A', spaceId: 'darom', unitId: 'G11', start: '2031-07-20', end: '2031-09-30' }),
    ];
    const [weeks, months] = durationChoices(list, 'A', 'north', 'G11', '2031-03-01', units, spaces);
    assert.deepEqual(weeks, { kind: 'weeks7', label: '7 שבועות', end: '2031-04-18', cut: false, yearCut: false, disabled: '' });
    assert.deepEqual(months, { kind: 'months4', label: '4 חודשים', end: '2031-04-30', cut: true, yearCut: false, disabled: '' });
    const late = durationChoices(list.slice(1), 'A', 'north', 'G11', '2031-06-01', units, spaces);
    assert.equal(late[0].disabled, '');
    assert.equal(late[1].disabled, "4 חודשים – גדוד 11 ב'דרום' מ־20.07");
    // The list of מסגרות for "+": permitted, open to the space, and free that day.
    const free = freeUnits(admin, { units, spaces, settings: SETTINGS }, list, 'A', 'south', '2031-08-01').map((u) => u.id);
    assert.deepEqual(free, ['T2', 'B']);
  });

  test('a מסגרת deleted: in every plan its running stay ends today, later ones go, earlier ones stay with its name', () => {
    const list = [
      stay({ id: 'past', plan: 'approved', unitId: 'A1', start: '2031-01-01', end: '2031-02-28' }),
      stay({ id: 'run', plan: 'approved', unitId: 'A1', start: '2031-03-01', end: '2031-04-30' }),
      stay({ id: 'later', plan: 'approved', unitId: 'A1', start: '2031-05-01', end: '2031-06-30' }),
      stay({ id: 'draft-run', plan: 'B', unitId: 'A1', start: '2031-03-01', end: '2031-04-30' }),
      stay({ id: 'draft-later', plan: 'C', unitId: 'A1', start: '2031-05-01', end: '2031-06-30' }),
      stay({ id: 'other', plan: 'approved', unitId: 'B', start: '2031-05-01', end: '2031-06-30' }),
    ];
    assert.deepEqual(unitDeletionEffect(list, 'A1', TODAY), { cut: 2, removed: 2 });
    assert.equal(unitDeletionNote({ cut: 1, removed: 2 }), 'בגרף "תעסוקה" (בתוכנית המאושרת ובטיוטות): השיבוץ שלה שנמשך עכשיו יסתיים היום, ו־2 שיבוצים עתידיים שלה יימחקו. שיבוצים שכבר הסתיימו יישארו בגרף עם השם שלה.');
    assert.equal(unitDeletionNote({ cut: 0, removed: 1 }), 'בגרף "תעסוקה" (בתוכנית המאושרת ובטיוטות): שיבוץ עתידי אחד שלה יימחק. שיבוצים שכבר הסתיימו יישארו בגרף עם השם שלה.');
    assert.equal(unitDeletionNote({ cut: 0, removed: 0 }), '');
    const once = removeUnitStays(list, 'A1', 'גדוד', TODAY, 'NOW', 'admin');
    assert.deepEqual(once.map((s) => [s.id, s.end, s.unitName]), [
      ['past', '2031-02-28', 'גדוד'], ['run', TODAY, 'גדוד'], ['draft-run', TODAY, 'גדוד'], ['other', '2031-06-30', undefined],
    ]);
    // Made again: nothing more changes.
    assert.deepEqual(removeUnitStays(once, 'A1', 'גדוד', TODAY, 'NOW', 'admin'), once);
  });

  test('approving a draft: the approved plan becomes the same as it; ids kept by originId; made again, nothing more; gaps refuse it', () => {
    const list = [
      stay({ id: 'p1', plan: 'approved', spaceId: 'north', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'p2', plan: 'approved', spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'd1', plan: 'B', originId: 'p1', spaceId: 'north', start: '2031-01-01', end: '2031-01-31' }),
      stay({ id: 'd2', plan: 'B', spaceId: 'north', start: '2031-02-01', end: '2031-02-28' }),
      stay({ id: 'c1', plan: 'C', originId: 'p2', spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-03-31' }),
    ];
    let made = 0;
    const idFor = idsOnce(() => `NEW${(made += 1)}`);
    const stamp = { now: 'T', by: 'admin' };
    const once = approveDraft(list, 'B', idFor, stamp);
    const approved = once.filter((s) => s.plan === 'approved').sort((a, b) => a.start.localeCompare(b.start));
    assert.deepEqual(approved.map((s) => [s.id, s.spaceId, s.start, s.end]), [['p1', 'north', '2031-01-01', '2031-01-31'], ['NEW1', 'north', '2031-02-01', '2031-02-28']]);
    // Unchanged: the very same stay (its version too).
    assert.equal(approved[0], list[0]);
    // The draft stays linked; draft C is not changed.
    assert.deepEqual(once.filter((s) => s.plan === 'B').map((s) => s.originId).sort(), ['NEW1', 'p1']);
    assert.deepEqual(once.find((s) => s.id === 'c1'), list[4]);
    assert.deepEqual(compareToApproved(once, 'B'), { added: [], changed: [], removed: [] });
    // Made again (a save cut short): the same.
    assert.deepEqual(approveDraft(once, 'B', idFor, stamp), once);
    assert.equal(made, 1);
    assert.equal(approvalLine('B'), "המנהל אישר את טיוטה ב' כתוכנית מאושרת");
    // A gap in a space blocks it.
    const gap = [...list, stay({ id: 'd3', plan: 'B', spaceId: 'north', start: '2031-03-05', end: '2031-03-31' })];
    assert.throws(() => approveDraft(gap, 'B', idFor, stamp), { message: HOLES_BLOCK_APPROVAL });
  });

  test('copy into a draft and "איפוס": a full copy linked to the approved plan; made again, the same', () => {
    const list = [
      stay({ id: 'p1', plan: 'approved', spaceId: 'north' }),
      stay({ id: 'b1', plan: 'B', originId: 'p1', spaceId: 'north', end: '2031-02-15' }),
      stay({ id: 'b2', plan: 'B', spaceId: 'south', unitId: 'B' }),
      stay({ id: 'a1', plan: 'A', spaceId: 'local' }),
    ];
    const idFor = idsOnce((() => { let n = 0; return () => `C${(n += 1)}`; })());
    const fromApproved = copyPlan(list, 'approved', 'B', idFor, { now: 'T', by: 'admin' });
    assert.deepEqual(fromApproved.filter((s) => s.plan === 'B').map((s) => [s.originId, s.spaceId]), [['p1', 'north']]);
    assert.deepEqual(copyPlan(fromApproved, 'approved', 'B', idFor, { now: 'T', by: 'admin' }), fromApproved);
    const intoA = copyPlan(list, 'B', 'A', idsOnce(() => `X${Math.random()}`), { now: 'T', by: 'admin' });
    assert.deepEqual(intoA.filter((s) => s.plan === 'A').map((s) => [s.originId, s.spaceId, s.end]), [['p1', 'north', '2031-02-15'], [undefined, 'south', '2031-01-31']]);
    assert.ok(!intoA.some((s) => s.id === 'a1'));
    assert.deepEqual(resetDraft(list, 'B').map((s) => s.id), ['p1', 'a1']);
  });

  test('colours: every מסגרת has one (those above others too), neighbours apart; an administrator\'s choice wins', () => {
    const colors = UNITS.map((u) => occupancyColorOf(UNITS, u.id));
    assert.ok(colors.every((color) => OCCUPANCY_COLORS.includes(color)));
    assert.equal(new Set(colors).size, colors.length);
    const chosen = UNITS.map((u) => (u.id === 'A' ? { ...u, occupancyColor: '#5C11FF' } : u));
    assert.equal(occupancyColorOf(chosen, 'A'), '#5c11ff');
    // A colour not of the table is not used.
    assert.equal(occupancyColorOf(UNITS.map((u) => (u.id === 'A' ? { ...u, occupancyColor: 'red' } : u)), 'A'), colors[1]);
  });

  test('the owners of drafts B and C: top מסגרות, not the same one; the confirm line', () => {
    assert.equal(draftOwnersProblem(UNITS, { B: 'T1', C: 'T2' }), '');
    assert.equal(draftOwnersProblem(UNITS, { B: 'T1', C: 'T1' }), SAME_DRAFT_OWNER);
    assert.equal(draftOwnersProblem(UNITS, { B: 'A' }), OWNER_NOT_TOP);
    assert.equal(draftOwnersProblem(UNITS, { C: 'GONE' }), OWNER_NOT_TOP);
    // A stored owner no longer a top מסגרת (moved beneath another) counts as none, as the tab shows it,
    // so it does not block saving the other draft's owner.
    const moved = UNITS.map((one) => (one.id === 'T2' ? { ...one, parentId: 'T1' } : one));
    assert.deepEqual(liveDraftOwners(moved, { B: 'T1', C: 'T2' }), { B: 'T1' });
    assert.deepEqual(liveDraftOwners(UNITS, { B: 'T1', C: 'GONE' }), { B: 'T1' });
    assert.equal(draftOwnersProblem(moved, { ...liveDraftOwners(moved, { B: 'T1', C: 'T2' }), B: 'T1' }), '');
    assert.equal(ownerChangeText('B', 3, 'חטיבה 8'), "בטיוטה ב' יש 3 שיבוצים. הם יישארו, והטיוטה תהיה של חטיבה 8.");
    assert.equal(ownerChangeText('C', 1, 'חטיבה 8'), "בטיוטה ג' יש שיבוץ אחד. הוא יישאר, והטיוטה תהיה של חטיבה 8.");
    assert.equal(ownerChangeText('B', 0, 'חטיבה 8'), "טיוטה ב' ריקה. מעכשיו היא תהיה של חטיבה 8.");
    assert.equal(ownerChangeText('C', 0, ''), "טיוטה ג' ריקה. מעכשיו היא תהיה של מנהל המערכת בלבד.");
  });

  test('a request to delete a מסגרת shows the administrator the note of the direct delete, only when it has stays from today on', () => {
    const list = [
      stay({ unitId: 'A1', start: '2031-03-01', end: '2031-04-30' }), stay({ unitId: 'A1', plan: 'approved', start: '2031-05-01', end: '2031-05-31' }),
      stay({ unitId: 'B', start: '2031-01-01', end: '2031-02-28' }),
    ];
    const asked = (targetId: string, action = 'מחיקה', subject = 'מסגרת') => ({ subject, action, targetId });
    const direct = unitDeletionNote(unitDeletionEffect(list, 'A1', TODAY));
    assert.ok(direct);
    assert.equal(requestDeletionNote(asked('A1'), list, TODAY), direct);
    // Stays over only, none, another kind of request: no note.
    assert.equal(requestDeletionNote(asked('B'), list, TODAY), '');
    assert.equal(requestDeletionNote(asked('T2'), list, TODAY), '');
    assert.equal(requestDeletionNote(asked('A1', 'עדכון'), list, TODAY), '');
    assert.equal(requestDeletionNote(asked('A1', 'מחיקה', 'מופע'), list, TODAY), '');
    // The requests window shows it in the style of a request's note, where the request is decided.
    const source = readFileSync(new URL('../client/src/RequestsDialog.tsx', import.meta.url), 'utf8').replace(/\s+/g, ' ');
    assert.match(source, /request\.canDecide && request\.status === PENDING && unitDeletes && requestDeletionNote\(request, stays, today\) && \( <p className="request-step">/);
  });

  test('future stays of a מסגרת (the warning before it is unmarked): from today on, running ones too, in every plan', () => {
    const list = [
      stay({ id: 'old', unitId: 'A1', end: '2031-03-09' }), stay({ id: 'run', unitId: 'A1', start: '2031-03-01', end: TODAY }),
      stay({ id: 'next', plan: 'approved', unitId: 'A1', start: '2031-04-01', end: '2031-04-30' }), stay({ id: 'b', unitId: 'B', end: '2031-12-31' }),
    ];
    assert.deepEqual(futureStaysOf(list, 'A1', TODAY).map((s) => s.id), ['run', 'next']);
  });
});

// ---------- the site: settings, files and actions ----------

const STAYS_FILE = SPACES_FILE;
const sampleStay = (fields: Partial<Stay>): Stay => ({
  id: `ST-${Math.random().toString(36).slice(2)}`, plan: 'approved', spaceId: '', unitId: '', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('"תעסוקה" settings and files (SharePoint version)', () => {
  let site: Site;
  let adminApi: Api;
  let t1: Api;
  let s1: Api;
  let T1: any;
  let S1: any;
  let S1a: any;
  let T2: any;
  let database: Database;
  const stays = async () => adminApi.reopen()('GET', '/api/stays');
  const spacesFile = () => path.join(site.dataDir!, STAYS_FILE);
  /** Puts stays straight into the data (there is no stay editing yet: package 2). */
  const addStays = (list: Stay[]) => database.mutate((draft) => {
    draft.stays = [...draft.stays.filter((stay) => !list.some((added) => added.id === stay.id)), ...list];
  });
  const clearStays = () => database.mutate((draft) => {
    draft.stays = [];
  });

  before(async () => {
    site = await folderSite();
    adminApi = site.admin;
    T1 = await adminApi('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
    S1 = await adminApi('POST', '/api/units', { name: 'גדוד 11', parentId: T1.id });
    S1a = await adminApi('POST', '/api/units', { name: 'פלוגה א', parentId: S1.id });
    T2 = await adminApi('POST', '/api/units', { name: 'חטיבה 8', parentId: '' });
    for (const [username, unitId] of [['top1', T1.id], ['sub1', S1.id]]) {
      await adminApi('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId });
    }
    t1 = site.visitor();
    await t1.login('top1');
    s1 = site.visitor();
    await s1.login('sub1');
    database = new Database(new FolderStorage(site.folderUrl!));
  });
  after(() => site.close());

  test('spaces: an administrator\'s only; a top מסגרת has no מקומי; delete only without stays; the narrowing warning lists the stays', async () => {
    const north = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: T1.id, classification: 'מקומי', active: true });
    assert.deepEqual({ ...north, id: '' }, { id: '', name: 'צפון', unitId: T1.id, classification: 'משותף', active: true });
    await assert.rejects(t1('POST', '/api/spaces', { name: 'x', unitId: T1.id }), refused(403));
    await assert.rejects(site.visitor()('POST', '/api/spaces', { name: 'x', unitId: T1.id }), refused(401));
    await assert.rejects(adminApi('POST', '/api/spaces', { name: 'צפון', unitId: T2.id }), /השם כבר קיים/);
    // Everyone sees the list, a visitor too.
    assert.deepEqual((await site.visitor()('GET', '/api/spaces')).map((space: Space) => space.name), ['צפון']);
    const local = await adminApi('POST', '/api/spaces', { name: 'מקומי', unitId: S1.id, classification: 'ציבורי' });
    await addStays([
      sampleStay({ id: 'ST-T2', plan: 'B', spaceId: local.id, unitId: T2.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'ST-S1a', plan: 'approved', spaceId: local.id, unitId: S1a.id, start: '2099-02-01', end: '2099-02-28' }),
    ]);
    // Narrowed to מקומי of S1: T2 would no longer be let in (the stay stays; a warning only).
    const { stays: narrowed } = await adminApi.reopen()('POST', `/api/spaces/${local.id}/narrowing`, { unitId: S1.id, classification: 'מקומי' });
    assert.deepEqual(narrowed.map((stay: Stay) => stay.id), ['ST-T2']);
    await adminApi.reopen()('PUT', `/api/spaces/${local.id}`, { classification: 'מקומי', active: false });
    assert.equal((await stays()).length, 2);
    await assert.rejects(adminApi.reopen()('DELETE', `/api/spaces/${local.id}`), /אי אפשר למחוק מרחב שיש בו שיבוצים \(2\)/);
    await clearStays();
    await adminApi.reopen()('DELETE', `/api/spaces/${local.id}`);
    assert.deepEqual((await adminApi.reopen()('GET', '/api/spaces')).map((space: Space) => space.id), [north.id]);
    // A מסגרת responsible for a space cannot be deleted.
    const owner = await adminApi.reopen()('POST', '/api/units', { name: 'אחראית', parentId: T2.id });
    const owned = await adminApi.reopen()('POST', '/api/spaces', { name: 'שלה', unitId: owner.id });
    await assert.rejects(adminApi.reopen()('DELETE', `/api/units/${owner.id}`), /היא אחראית על המרחב 'שלה'/);
    await adminApi.reopen()('DELETE', `/api/spaces/${owned.id}`);
    await adminApi.reopen()('DELETE', `/api/units/${owner.id}`);
  });

  test('"ניתן לשיבוץ" and the occupancy colour: an administrator\'s, each on its own, kept through a unit save', async () => {
    const marked = await adminApi.reopen()('PUT', `/api/units/${S1.id}/schedulable`, { schedulable: true });
    assert.equal(marked.schedulable, true);
    // A מסגרת and the one beneath it may both be marked.
    await adminApi.reopen()('PUT', `/api/units/${S1a.id}/schedulable`, { schedulable: true });
    await adminApi.reopen()('PUT', `/api/units/${S1.id}/occupancy-color`, { color: '#5C11FF' });
    await assert.rejects(adminApi.reopen()('PUT', `/api/units/${S1.id}/occupancy-color`, { color: 'red' }), refused(400));
    await assert.rejects(t1.reopen()('PUT', `/api/units/${S1.id}/schedulable`, { schedulable: false }), refused(403));
    await assert.rejects(t1.reopen()('PUT', `/api/units/${S1.id}/occupancy-color`, { color: '#ff4a4b' }), refused(403));
    await adminApi.reopen()('PUT', `/api/units/${S1.id}`, { name: 'גדוד 11 חדש' });
    let units = await adminApi.reopen()('GET', '/api/units');
    const saved = units.find((unit: Unit) => unit.id === S1.id);
    assert.deepEqual([saved.name, saved.schedulable, saved.occupancyColor], ['גדוד 11 חדש', true, '#5c11ff']);
    // Cleared: no field (and the automatic colour).
    await adminApi.reopen()('PUT', `/api/units/${S1a.id}/schedulable`, { schedulable: false });
    await adminApi.reopen()('PUT', `/api/units/${S1.id}/occupancy-color`, { color: null });
    units = await adminApi.reopen()('GET', '/api/units');
    assert.equal('schedulable' in units.find((unit: Unit) => unit.id === S1a.id), false);
    assert.equal('occupancyColor' in units.find((unit: Unit) => unit.id === S1.id), false);
    await adminApi.reopen()('PUT', `/api/units/${S1a.id}/schedulable`, { schedulable: true });
  });

  test('the owners of drafts B and C: top מסגרות, not the same; a change keeps the draft\'s stays', async () => {
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { B: T1.id, C: T2.id });
    assert.deepEqual((await adminApi.reopen()('GET', '/api/settings')).draftOwners, { B: T1.id, C: T2.id });
    await assert.rejects(adminApi.reopen()('PUT', '/api/occupancy/owners', { C: T1.id }), refused(400));
    await assert.rejects(adminApi.reopen()('PUT', '/api/occupancy/owners', { B: S1.id }), refused(400));
    await assert.rejects(t1.reopen()('PUT', '/api/occupancy/owners', { B: T2.id, C: '' }), refused(403));
    const north = (await adminApi.reopen()('GET', '/api/spaces'))[0];
    await addStays([sampleStay({ id: 'ST-OWN', plan: 'B', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' })]);
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { C: '', B: T2.id });
    assert.deepEqual((await adminApi.reopen()('GET', '/api/settings')).draftOwners, { B: T2.id });
    assert.ok((await stays()).some((stay: Stay) => stay.id === 'ST-OWN'));
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { B: T1.id, C: T2.id });
    // An owner moved beneath another מסגרת counts as none: saving the other draft's owner still works.
    const stale = await adminApi.reopen()('POST', '/api/units', { name: 'תעבור', parentId: '' });
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { C: stale.id });
    await adminApi.reopen()('PUT', `/api/units/${stale.id}`, { parentId: T2.id });
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { B: T2.id });
    assert.deepEqual((await adminApi.reopen()('GET', '/api/settings')).draftOwners, { B: T2.id });
    // ...but it cannot be chosen again while it is not a top מסגרת.
    await assert.rejects(adminApi.reopen()('PUT', '/api/occupancy/owners', { C: stale.id }), refused(400));
    await adminApi.reopen()('DELETE', `/api/units/${stale.id}`);
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { B: T1.id, C: T2.id });
    await clearStays();
  });

  test('the stays file: written once there is a stay; a visitor sees the approved plan only; old files without it still read', async () => {
    await clearStays();
    const north = (await adminApi.reopen()('GET', '/api/spaces'))[0];
    await addStays([
      sampleStay({ id: 'ST-OK', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'ST-B', plan: 'B', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-02-28' }),
    ]);
    const file = JSON.parse(await fs.readFile(spacesFile(), 'utf8'));
    assert.deepEqual(file.stays.map((stay: Stay) => stay.id).sort(), ['ST-B', 'ST-OK']);
    assert.ok(file.siteVersion && Array.isArray(file.writes));
    assert.deepEqual((await site.visitor()('GET', '/api/stays')).map((stay: Stay) => stay.id), ['ST-OK']);
    assert.deepEqual((await s1.reopen()('GET', '/api/stays?plan=B')).map((stay: Stay) => stay.id), ['ST-B']);
    // The data panel lists the file once it is there.
    const panel = await adminApi.reopen()('GET', '/api/diagnostics/files');
    assert.deepEqual(panel.files.find((row: any) => row.name === STAYS_FILE)?.events, null);
    // Old data: no spaces, no stays - empty lists.
    const settings = JSON.parse(await fs.readFile(path.join(site.dataDir!, 'calendar-settings.txt'), 'utf8'));
    const { spaces: _spaces, ...old } = settings;
    assert.equal(decodeSettings(JSON.stringify(old)).spaces, undefined);
    assert.deepEqual([decode(JSON.stringify({ ...old, events: [] })).spaces, decode(JSON.stringify({ ...old, events: [] })).stays], [[], []]);
    assert.deepEqual(decodeSpaces(JSON.stringify({ stays: [{ id: 'x', start: '2031-01-01', end: '2031-01-02', plan: 'A' }, { bad: true }] })).stays.length, 1);
    // A backup of a site without spaces and stays has neither field.
    const blank = JSON.parse(wholeText(emptyData()));
    assert.deepEqual(['spaces' in blank, 'stays' in blank, 'locations' in blank], [false, false, false]);
  });

  test('backup and restore bring back spaces, stays and the owners; a backup from before them leaves them as they are', async () => {
    await clearStays();
    const north = (await adminApi.reopen()('GET', '/api/spaces'))[0];
    await addStays([sampleStay({ id: 'ST-KEEP', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' })]);
    await adminApi.reopen()('POST', '/api/backups');
    const backup = (await adminApi.reopen()('GET', '/api/backups')).find((candidate: any) => candidate.label === 'גיבוי ידני');
    const content = JSON.parse(await fs.readFile(path.join(site.dataDir!, backup.name), 'utf8'));
    assert.deepEqual(content.stays.map((stay: Stay) => stay.id), ['ST-KEEP']);
    // Changed after the backup: a stay added, a space added, the owners changed.
    await addStays([sampleStay({ id: 'ST-LATER', plan: 'B', spaceId: north.id, unitId: S1.id, start: '2099-03-01', end: '2099-03-31' })]);
    const later = await adminApi.reopen()('POST', '/api/spaces', { name: 'אחרי הגיבוי', unitId: T2.id });
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { C: '' });
    await adminApi.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    assert.deepEqual((await stays()).map((stay: Stay) => stay.id), ['ST-KEEP']);
    assert.ok(!(await adminApi.reopen()('GET', '/api/spaces')).some((space: Space) => space.id === later.id));
    assert.deepEqual((await adminApi.reopen()('GET', '/api/settings')).draftOwners, { B: T1.id, C: T2.id });
    // A backup from before "תעסוקה": the stays and spaces stay as they are.
    await addStays([sampleStay({ id: 'ST-NOW', plan: 'B', spaceId: north.id, unitId: S1.id, start: '2099-04-01', end: '2099-04-30' })]);
    delete content.spaces;
    delete content.stays;
    await fs.writeFile(path.join(site.dataDir!, backup.name), JSON.stringify(content));
    await adminApi.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    assert.deepEqual((await stays()).map((stay: Stay) => stay.id).sort(), ['ST-KEEP', 'ST-NOW']);
    assert.equal((await adminApi.reopen()('GET', '/api/spaces')).length, 1);
    await clearStays();
  });

  test('a מסגרת deleted: in every plan its running stay ends today, later ones go, earlier ones keep its name; a draft it owned is the administrator\'s', async () => {
    await clearStays();
    // The day as the site counts it (Israel time), not the computer's.
    const today = israelIsoDate(new Date());
    const day = (offset: number) => addDays(today, offset);
    const north = (await adminApi.reopen()('GET', '/api/spaces'))[0];
    const gone = await adminApi.reopen()('POST', '/api/units', { name: 'תימחק', parentId: '' });
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { C: gone.id });
    await addStays([
      sampleStay({ id: 'G-PAST', plan: 'approved', spaceId: north.id, unitId: gone.id, start: day(-60), end: day(-30) }),
      sampleStay({ id: 'G-RUN', plan: 'approved', spaceId: north.id, unitId: gone.id, start: day(-29), end: day(30) }),
      sampleStay({ id: 'G-LATER', plan: 'B', spaceId: north.id, unitId: gone.id, start: day(31), end: day(60) }),
      sampleStay({ id: 'G-DRAFT-RUN', plan: 'C', spaceId: north.id, unitId: gone.id, start: day(-10), end: day(10) }),
    ]);
    await adminApi.reopen()('DELETE', `/api/units/${gone.id}`);
    const left = (await stays()).sort((a: Stay, b: Stay) => a.id.localeCompare(b.id));
    assert.deepEqual(left.map((stay: Stay) => [stay.id, stay.end, stay.unitName]), [
      ['G-DRAFT-RUN', today, 'תימחק'], ['G-PAST', day(-30), 'תימחק'], ['G-RUN', today, 'תימחק'],
    ]);
    assert.deepEqual((await adminApi.reopen()('GET', '/api/settings')).draftOwners, { B: T1.id });
    // A safety copy was kept first.
    assert.ok((await adminApi.reopen()('GET', '/api/backups')).some((backup: any) => backup.label === 'לפני מחיקת מסגרת תימחק'));
    // Through an editor's request, approved by the administrator: the same.
    const asked = await adminApi.reopen()('POST', '/api/units', { name: 'בבקשה', parentId: S1.id });
    await addStays([sampleStay({ id: 'R-LATER', plan: 'approved', spaceId: north.id, unitId: asked.id, start: day(40), end: day(50) })]);
    const request = await s1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: asked.id, note: '' });
    await adminApi.reopen()('POST', `/api/requests/${request.id}/approve`);
    assert.ok(!(await stays()).some((stay: Stay) => stay.id === 'R-LATER'));
    // ...with a safety copy kept first, as for the administrator's own delete.
    const copyOf = (name: string) => async () =>
      (await adminApi.reopen()('GET', '/api/backups')).filter((backup: any) => backup.label === `לפני מחיקת מסגרת ${name}`).length;
    assert.equal(await copyOf('בבקשה')(), 1);
    // And through "אישור הכל": the same.
    const all = await adminApi.reopen()('POST', '/api/units', { name: 'בכולן', parentId: S1.id });
    await addStays([sampleStay({ id: 'A-LATER', plan: 'approved', spaceId: north.id, unitId: all.id, start: day(40), end: day(50) })]);
    const allRequest = await s1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: all.id, note: '' });
    await adminApi.reopen()('POST', '/api/requests/approve-all', { ids: [allRequest.id] });
    assert.ok(!(await stays()).some((stay: Stay) => stay.id === 'A-LATER'));
    assert.equal(await copyOf('בכולן')(), 1);
    // A מסגרת without stays, deleted through a request: no copy.
    const bare = await adminApi.reopen()('POST', '/api/units', { name: 'בלי שיבוצים', parentId: S1.id });
    const bareRequest = await s1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: bare.id, note: '' });
    await adminApi.reopen()('POST', `/api/requests/${bareRequest.id}/approve`);
    assert.ok(!(await adminApi.reopen()('GET', '/api/units')).some((unit: any) => unit.id === bare.id));
    assert.equal(await copyOf('בלי שיבוצים')(), 0);
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { B: T1.id, C: T2.id });
    await clearStays();
  });

  test('approving, emptying and copying a draft: who may, a safety copy first, one line in recent changes, gaps refuse approval', async () => {
    await clearStays();
    const north = (await adminApi.reopen()('GET', '/api/spaces'))[0];
    await addStays([
      sampleStay({ id: 'P1', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'A1', plan: 'A', originId: 'P1', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'A2', plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2099-02-01', end: '2099-02-28' }),
      sampleStay({ id: 'B1', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2099-03-01', end: '2099-03-31' }),
      sampleStay({ id: 'C1', plan: 'C', spaceId: north.id, unitId: S1a.id, start: '2099-05-01', end: '2099-05-31' }),
    ]);
    // Only the administrator approves, and only draft A (user: "אישור טיוטה למאושרת, זה רק מהטיוטה של המנהל").
    await assert.rejects(t1.reopen()('POST', '/api/occupancy/plans/A/approve'), refused(403));
    await assert.rejects(t1.reopen()('POST', '/api/occupancy/plans/B/approve'), refused(403));
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/approved/approve'), refused(404));
    for (const draft of ['B', 'C']) {
      await assert.rejects(adminApi.reopen()('POST', `/api/occupancy/plans/${draft}/approve`), refused(400, /^רק טיוטה א' \(של המנהל\) מאושרת כתוכנית המאושרת$/));
    }
    await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve');
    const approved = (await stays()).filter((stay: Stay) => stay.plan === 'approved').sort((a: Stay, b: Stay) => a.start.localeCompare(b.start));
    assert.deepEqual(approved.map((stay: Stay) => [stay.unitId, stay.start, stay.end]), [[S1.id, '2099-01-01', '2099-01-31'], [S1a.id, '2099-02-01', '2099-02-28']]);
    assert.equal(approved[0].id, 'P1');
    const backups = await adminApi.reopen()('GET', '/api/backups');
    assert.ok(backups.some((backup: any) => backup.label === "לפני אישור טיוטה א'"));
    const lines = (await adminApi.reopen()('GET', '/api/changes')).filter((change: any) => change.action === 'אישור טיוטה');
    assert.deepEqual(lines.map((change: any) => change.title), ["המנהל אישר את טיוטה א' כתוכנית מאושרת"]);
    // A gap blocks it.
    await addStays([sampleStay({ id: 'A3', plan: 'A', spaceId: north.id, unitId: S1.id, start: '2099-04-01', end: '2099-04-30' })]);
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve'), /יש בה רווחים/);
    // "איפוס": the administrator and the editors of the owner (T1 owns B); not draft C (T2's), nor someone with nothing beneath.
    await assert.rejects(t1.reopen()('POST', '/api/occupancy/plans/C/reset'), refused(403));
    await t1.reopen()('POST', '/api/occupancy/plans/B/reset');
    assert.ok(!(await stays()).some((stay: Stay) => stay.plan === 'B'));
    assert.ok((await adminApi.reopen()('GET', '/api/backups')).some((backup: any) => backup.label === "לפני איפוס טיוטה ב'"));
    // "העתק מהמאושרת": the editor of the owner too.
    await t1.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved' });
    const copied = (await stays()).filter((stay: Stay) => stay.plan === 'B');
    assert.deepEqual(copied.map((stay: Stay) => stay.originId).sort(), approved.map((stay: Stay) => stay.id).sort());
    // The part of draft C (T2 and beneath): into A the administrator only; C holds none of it here, so nothing is copied.
    await assert.rejects(t1.reopen()('POST', '/api/occupancy/plans/A/copy', { from: 'C' }), refused(403));
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/C/copy', { from: 'C' }), refused(400));
    const nothing = { changed: false, added: 0, replaced: 0, skipped: 0 };
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'C' }), nothing);
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/copy', { from: 'C' }), nothing);
    assert.deepEqual((await stays()).filter((stay: Stay) => stay.plan === 'A').map((stay: Stay) => stay.id).sort(), ['A1', 'A2', 'A3']);
    // "שינויים אחרונים" got nothing for the reset nor the copies.
    assert.equal((await adminApi.reopen()('GET', '/api/changes')).filter((change: any) => change.action === 'אישור טיוטה').length, 1);
    await clearStays();
  });

  test('the health check reports two stays at the same time (one space, or one מסגרת in two spaces), within a plan', async () => {
    await clearStays();
    const [north] = await adminApi.reopen()('GET', '/api/spaces');
    const south = await adminApi.reopen()('POST', '/api/spaces', { name: 'דרום', unitId: T2.id });
    await addStays([
      sampleStay({ id: 'H1', plan: 'B', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'H2', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2099-01-20', end: '2099-02-10' }),
      sampleStay({ id: 'H3', plan: 'B', spaceId: south.id, unitId: S1.id, start: '2099-01-25', end: '2099-02-10' }),
      // Another plan: not a clash.
      sampleStay({ id: 'H4', plan: 'C', spaceId: north.id, unitId: S1a.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'H5', plan: 'C', spaceId: 'SP-GONE', unitId: S1.id, start: '2099-03-01', end: '2099-03-31' }),
    ]);
    const findings = (await adminApi.reopen()('GET', '/api/diagnostics/health')).findings.map((finding: any) => finding.text);
    const occupancy = findings.filter((text: string) => text.startsWith('בתעסוקה'));
    assert.deepEqual(occupancy.sort(), [
      "בתעסוקה (טיוטה ב'): במרחב 'צפון' יש שני שיבוצים באותו זמן – גדוד 11 חדש (01/01/2099 – 31/01/2099) ופלוגה א (20/01/2099 – 10/02/2099).",
      "בתעסוקה (טיוטה ב'): גדוד 11 חדש משובצת בשני מרחבים באותו זמן – 'צפון' (01/01/2099 – 31/01/2099) ו'דרום' (25/01/2099 – 10/02/2099).",
      "בתעסוקה (טיוטה ג'): השיבוץ של גדוד 11 חדש (01/03/2099 – 31/03/2099) שייך למרחב שאינו קיים.",
    ].sort(), findings.join('\n'));
    await clearStays();
    await adminApi.reopen()('DELETE', `/api/spaces/${south.id}`);
  });

  test('a damaged stays file: the site goes on without stays, saves to it are refused, the health check says so, and a restore writes it again', async () => {
    await clearStays();
    const [north] = await adminApi.reopen()('GET', '/api/spaces');
    await addStays([sampleStay({ id: 'D1', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' })]);
    await adminApi.reopen()('POST', '/api/backups');
    const backup = (await adminApi.reopen()('GET', '/api/backups')).filter((candidate: any) => candidate.label === 'גיבוי ידני')
      .sort((a: any, b: any) => b.savedAt.localeCompare(a.savedAt))[0];
    await fs.writeFile(spacesFile(), '{not json');
    const fresh = adminApi.reopen();
    assert.deepEqual(await fresh('GET', '/api/stays'), []);
    assert.equal((await fresh('GET', '/api/health')).damaged, undefined, 'not one of the damaged events files');
    // Other saves go on; anything that would write the stays is refused.
    await fresh('PUT', '/api/occupancy/owners', { B: T1.id, C: T2.id });
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved' }), (error: any) => error.message === SPACES_DAMAGED_SAVE);
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/reset'), (error: any) => error.message === SPACES_DAMAGED_SAVE);
    // Deleting a מסגרת is refused too (its stays could not be cut), directly and by approving a request.
    const kept = await fresh('POST', '/api/units', { name: 'לא תימחק', parentId: S1.id });
    await assert.rejects(adminApi.reopen()('DELETE', `/api/units/${kept.id}`), (error: any) => error.message === SPACES_DAMAGED_SAVE);
    const keptRequest = await s1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: kept.id, note: '' });
    await assert.rejects(adminApi.reopen()('POST', `/api/requests/${keptRequest.id}/approve`), (error: any) => error.message === SPACES_DAMAGED_SAVE);
    assert.ok((await adminApi.reopen()('GET', '/api/units')).some((one: any) => one.id === kept.id));
    const findings = (await adminApi.reopen()('GET', '/api/diagnostics/health')).findings.map((finding: any) => finding.text);
    assert.ok(findings.includes(`הקובץ ${STAYS_FILE} פגום ולא ניתן לקרוא אותו. אפשר לשחזר גרסה קודמת שלו מהיסטוריית הגרסאות ב-SharePoint.`), findings.join('\n'));
    // A safety copy kept meanwhile says it lacks the stays.
    await adminApi.reopen()('POST', '/api/backups');
    const partial = (await adminApi.reopen()('GET', '/api/backups')).find((candidate: any) => /בלי השיבוצים של התעסוקה/.test(candidate.label));
    assert.ok(partial);
    assert.deepEqual(partial.partial, [STAYS_FILE]);
    // Restoring the good backup writes the file again.
    await adminApi.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    assert.deepEqual((await adminApi.reopen()('GET', '/api/stays')).map((stay: Stay) => stay.id), ['D1']);
    await clearStays();
  });

  test('the version guard: a stays file written by a later version stops saving from this page', async () => {
    await addStays([sampleStay({ id: 'V1', plan: 'A', spaceId: 'x', unitId: S1.id })]);
    const file = JSON.parse(await fs.readFile(spacesFile(), 'utf8'));
    await fs.writeFile(spacesFile(), JSON.stringify({ ...file, siteVersion: '99.0' }));
    await assert.rejects(adminApi.reopen()('PUT', '/api/occupancy/owners', { C: '' }), (error: any) => error.message === NEWER_VERSION);
    assert.equal((await adminApi.reopen()('GET', '/api/health')).newVersion, true);
    await fs.writeFile(spacesFile(), JSON.stringify({ ...file, stays: [] }));
  });
});

describe('"תעסוקה": whole-plan actions made again after a missed read-back (SharePoint version)', () => {
  test('approving, copying and "איפוס": each made once - no stay doubled or lost, one line in recent changes', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'test-password-1' });
      const unitA = await adminApi('POST', '/api/units', { name: 'א', parentId: 'U-ROOT' });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT' });
      const database = new Database(new FolderStorage(lib.folderUrl));
      await database.mutate((draft) => {
        draft.stays = [
          sampleStay({ id: 'P1', plan: 'approved', spaceId: space.id, unitId: unitA.id, start: '2099-01-01', end: '2099-01-31' }),
          sampleStay({ id: 'A1', plan: 'A', originId: 'P1', spaceId: space.id, unitId: unitA.id, start: '2099-01-01', end: '2099-02-15' }),
          sampleStay({ id: 'A2', plan: 'A', spaceId: space.id, unitId: 'U-ROOT', start: '2099-02-16', end: '2099-03-31' }),
        ];
      });
      const spacesOnly = { file: (name: string) => name === SPACES_FILE };
      await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/A/approve'), spacesOnly);
      const after = await adminApi('GET', '/api/stays');
      assert.equal(after.filter((stay: Stay) => stay.plan === 'approved').length, 2);
      assert.equal(after.filter((stay: Stay) => stay.plan === 'A').length, 2);
      assert.equal((await adminApi('GET', '/api/changes')).filter((change: any) => change.action === 'אישור טיוטה').length, 1);
      await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/C/copy', { from: 'approved' }), spacesOnly);
      assert.equal((await adminApi('GET', '/api/stays')).filter((stay: Stay) => stay.plan === 'C').length, 2);
      // "איפוס" of draft C: emptied once, the other plans untouched.
      await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/C/reset'), spacesOnly);
      const reset = await adminApi('GET', '/api/stays');
      assert.equal(reset.filter((stay: Stay) => stay.plan === 'C').length, 0);
      assert.deepEqual([reset.filter((stay: Stay) => stay.plan === 'approved').length, reset.filter((stay: Stay) => stay.plan === 'A').length], [2, 2]);
      // One safety copy for each action.
      const labels = (await adminApi('GET', '/api/backups')).map((backup: any) => backup.label);
      assert.deepEqual(labels.filter((label: string) => /טיוטה/.test(label)).sort(),
        ["לפני איפוס טיוטה ג'", "לפני אישור טיוטה א'", "לפני העתקה אל טיוטה ג'"].sort());
    } finally {
      await lib.close();
    }
  });
});

describe('"תעסוקה": a מסגרת deleted through a request, approved again after a missed read-back (SharePoint version)', () => {
  test('its stays cut once, one safety copy, the request approved once', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const top = await adminApi('POST', '/api/units', { name: 'עליונה', parentId: 'U-ROOT' });
      const gone = await adminApi('POST', '/api/units', { name: 'נמחקת', parentId: top.id });
      await adminApi('POST', '/api/users', { username: 'editor1', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: top.id });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT' });
      const database = new Database(new FolderStorage(lib.folderUrl));
      await database.mutate((draft) => {
        draft.stays = [sampleStay({ id: 'L1', plan: 'approved', spaceId: space.id, unitId: gone.id, start: '2099-01-01', end: '2099-01-31' })];
      });
      const editor = lib.browser();
      await editor.login('editor1');
      const request = await editor('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: gone.id, note: '' });
      await withMissedCheck(adminApi, () => adminApi('POST', `/api/requests/${request.id}/approve`));
      assert.deepEqual(await adminApi('GET', '/api/stays'), []);
      assert.ok(!(await adminApi('GET', '/api/units')).some((unit: Unit) => unit.id === gone.id));
      assert.equal((await adminApi('GET', '/api/requests')).find((one: any) => one.id === request.id).status, 'אושרה');
      const labels = (await adminApi('GET', '/api/backups')).map((backup: any) => backup.label);
      assert.deepEqual(labels.filter((label: string) => /לפני מחיקת/.test(label)), ['לפני מחיקת מסגרת נמחקת']);
    } finally {
      await lib.close();
    }
  });
});

describe('"תעסוקה": the administrator\'s own delete of a מסגרת, made again after a missed read-back (SharePoint version)', () => {
  test('its stays cut once, nothing else lost, one safety copy', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const gone = await adminApi('POST', '/api/units', { name: 'נמחקת', parentId: 'U-ROOT' });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT' });
      const today = israelIsoDate(new Date());
      const database = new Database(new FolderStorage(lib.folderUrl));
      await database.mutate((draft) => {
        draft.stays = [
          sampleStay({ id: 'D-RUN', plan: 'approved', spaceId: space.id, unitId: gone.id, start: addDays(today, -5), end: addDays(today, 5) }),
          sampleStay({ id: 'D-LATER', plan: 'B', spaceId: space.id, unitId: gone.id, start: addDays(today, 10), end: addDays(today, 20) }),
          sampleStay({ id: 'D-OTHER', plan: 'approved', spaceId: space.id, unitId: 'U-ROOT', start: addDays(today, 6), end: addDays(today, 30) }),
        ];
      });
      await withMissedCheck(adminApi, () => adminApi('DELETE', `/api/units/${gone.id}`), { file: (name: string) => name === SPACES_FILE });
      const left = (await adminApi('GET', '/api/stays')).sort((a: Stay, b: Stay) => a.id.localeCompare(b.id));
      assert.deepEqual(left.map((stay: Stay) => [stay.id, stay.end]), [['D-OTHER', addDays(today, 30)], ['D-RUN', today]]);
      assert.ok(!(await adminApi('GET', '/api/units')).some((unit: Unit) => unit.id === gone.id));
      const labels = (await adminApi('GET', '/api/backups')).map((backup: any) => backup.label);
      assert.deepEqual(labels.filter((label: string) => /לפני מחיקת/.test(label)), ['לפני מחיקת מסגרת נמחקת']);
    } finally {
      await lib.close();
    }
  });
});

describe('"תעסוקה" in a folder still on the single data file of an earlier version (SharePoint version)', () => {
  test('no spaces nor stays before the split; the split writes no stays file', async () => {
    const site = await folderSite();
    try {
      const dir = site.dataDir!;
      const settings = JSON.parse(await fs.readFile(path.join(dir, 'calendar-settings.txt'), 'utf8'));
      for (const name of await fs.readdir(dir)) await fs.rm(path.join(dir, name));
      await fs.writeFile(path.join(dir, 'calendar-data.txt'), JSON.stringify({
        format: 1, revision: 3, writes: [], users: settings.users, units: settings.units, categories: settings.categories, events: [], changes: [], backups: [], settings: {},
      }));
      const page = site.admin.reopen();
      assert.equal((await page('GET', '/api/health')).split, true);
      assert.deepEqual([await page('GET', '/api/spaces'), await page('GET', '/api/stays')], [[], []]);
      assert.ok(!(await page('GET', '/api/diagnostics/health')).findings.some((finding: any) => finding.text.includes(SPACES_FILE)));
      await page('POST', '/api/split');
      const files = await fs.readdir(dir);
      assert.ok(files.includes('calendar-settings.txt'));
      assert.ok(!files.includes(SPACES_FILE));
      assert.deepEqual(await site.admin.reopen()('GET', '/api/stays'), []);
    } finally {
      await site.close();
    }
  });
});
