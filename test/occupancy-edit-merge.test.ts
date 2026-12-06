// SharePoint version only, "תעסוקה": editing a stay in its bubble ("עריכה": its מסגרת, start and
// end), copying another draft's part ("שילוב: מטיוטה ב' | מטיוטה ג'" into draft A, "העתקה: מטיוטה
// ג'" into B and back), the mark of a copied stay (read only in B and C for their editors, the administrator may change it), and approving draft A only.
// The pure rules and words first, then the site's routes - who may, in every direction (an
// administrator, the owner's editor, an editor beneath, another branch, a visitor), a clash in a
// public space, a copy made again, a save made again after a missed read-back, and two editors at once.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import fs from 'node:fs/promises';
import {
  copiedNote, copiedSources, draftTools, editChanged, editProblem, editUnits, mergeDoneText, mergeWindowText, savedElsewhereText, skipReason, staysCount, stayRange,
} from '../client/src/occupancyGraph.ts';
import {
  approveDraft, COPIED_READ_ONLY, CROSSES_YEAR, copiedReadOnly, copyPlan, draftPart, idsOnce, isPermissionProblem, mergePlan, NO_DRAFT_OWNER, NOT_BELOW_YOU, planMarks, RUNNING_ADMIN_ONLY, RUNNING_UNIT_ADMIN_ONLY, sameDraft,
  resetDraft, sameAsCopy, stayChangeProblem,
} from '../client/src/occupancyRules.ts';
import { addDays, israelIsoDate } from '../client/src/dates.ts';
import { decodeSpaces } from '../client/src/files/dataDecode.ts';
import { Database, SPACES_FILE } from '../client/src/files/database.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { ADMIN, type Space, type Stay, type Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, type Site } from './sites.ts';
import { library, refused, withMissedCheck } from './retry-helpers.ts';
import { readComponent } from './source.ts';

// ---------- fixtures of the pure rules ----------

const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true });
/** Two branches: T1 > G11 > P1, T1 > G12 (T1 owns draft B); T2 > G21 (T2 owns draft C). */
const UNITS: Unit[] = [unit('T1'), unit('G11', 'T1'), unit('P1', 'G11'), unit('G12', 'T1'), unit('T2'), unit('G21', 'T2')];
const SETTINGS = { draftOwners: { B: 'T1', C: 'T2' } };
const space = (id: string, owner: string): Space => ({ id, name: id, unitId: owner, classification: 'ציבורי', active: true });
const SPACES = [space('north', 'G11'), space('south', 'G21'), space('pub', 'T1'), space('east', 'G12')];
const RULES = { units: UNITS, spaces: SPACES, settings: SETTINGS };
const admin = { role: ADMIN, unitId: '' };
const editorOf = (unitId: string) => ({ role: EDITOR, unitId });
const stay = (id: string, plan: Stay['plan'], spaceId: string, unitId: string, start: string, end: string, extra: Partial<Stay> = {}): Stay => ({
  id, plan, spaceId, unitId, start, end, version: 1, updatedAt: '2098-12-01T00:00:00.000Z', updatedBy: 'admin', ...extra,
});
const TODAY = '2099-01-10';
const stamp = { now: '2098-11-28T08:00:00.000Z', by: 'admin' };

describe('"תעסוקה": editing a stay - the rules and words (pure, SharePoint version)', () => {
  const e1 = stay('e1', 'B', 'north', 'G11', '2099-02-01', '2099-05-15');
  const x1 = stay('x1', 'B', 'north', 'G12', '2099-05-16', '2099-07-31');
  const z1 = stay('z1', 'B', 'south', 'G12', '2099-04-01', '2099-05-10');
  const y1 = stay('y1', 'B', 'south', 'G21', '2099-01-01', '2099-03-31');
  const list = [e1, x1, z1, y1];

  test('a clash in the space says where it can go; the מסגרת elsewhere; into the next year only as a whole', () => {
    assert.equal(editProblem(admin, RULES, list, e1, { unitId: 'G11', start: '2099-02-01', end: '2099-05-31' }, TODAY), 'חופף לG12 (מ־16.05). אפשר עד 15.05.');
    assert.equal(editProblem(admin, RULES, list, x1, { unitId: 'G12', start: '2099-05-10', end: '2099-07-31' }, TODAY), 'חופף לG11 (עד 15.05). אפשר מ־16.05.');
    assert.equal(editProblem(admin, RULES, list, e1, { unitId: 'G12', start: '2099-02-01', end: '2099-05-15' }, TODAY), "G12 כבר ב'south' 01.04–10.05.");
    // Across 31.12: refused (the years are separated); wholly in the next year, the start too: allowed.
    assert.equal(editProblem(admin, RULES, list, x1, { unitId: 'G12', start: '2099-05-16', end: '2100-02-28' }, TODAY), CROSSES_YEAR(2099));
    assert.equal(editProblem(admin, RULES, list, x1, { unitId: 'G12', start: '2100-01-05', end: '2100-02-28' }, TODAY), '');
    // Incomplete or reversed days.
    assert.equal(editProblem(admin, RULES, list, e1, { unitId: 'G11', start: '', end: '2099-05-15' }, TODAY), 'יש לבחור תאריך התחלה ותאריך סיום');
    assert.equal(editProblem(admin, RULES, list, e1, { unitId: 'G11', start: '2099-05-15', end: '2099-02-01' }, TODAY), 'תאריך הסיום לפני תאריך ההתחלה');
    // Another plan's stays do not count.
    assert.equal(editProblem(admin, RULES, [...list, stay('a', 'A', 'north', 'G12', '2099-05-01', '2099-05-31')], e1,
      { unitId: 'G11', start: '2099-02-01', end: '2099-05-15' }, TODAY), '');
    assert.equal(editChanged(e1, { unitId: 'G11', start: '2099-02-01', end: '2099-05-15' }), false);
    assert.equal(editChanged(e1, { unitId: 'P1', start: '2099-02-01', end: '2099-05-15' }), true);
  });

  test('who may change the מסגרת: an administrator any; an editor only beneath their own, in their own branch; not above, nor another branch', () => {
    const to = (unitId: string) => ({ unitId, start: e1.start, end: e1.end });
    assert.equal(editProblem(admin, RULES, list, e1, to('P1'), TODAY), '');
    assert.equal(editProblem(editorOf('T1'), RULES, list, e1, to('P1'), TODAY), '');
    // Another branch's מסגרת, from the owner's editor: refused (not beneath them).
    assert.equal(editProblem(editorOf('T1'), RULES, list, e1, to('G21'), TODAY), NOT_BELOW_YOU);
    // The editor of G11: its own מסגרת is above what it may place - neither the stay of G11 nor a move to it.
    assert.equal(editProblem(editorOf('G11'), RULES, list, e1, to('P1'), TODAY), NOT_BELOW_YOU);
    const ofP1 = { ...e1, unitId: 'P1' };
    assert.equal(editProblem(editorOf('G11'), RULES, [ofP1, x1, z1, y1], ofP1, to('G11'), TODAY), NOT_BELOW_YOU);
    // Another branch's editor in draft B: not their draft.
    assert.equal(editProblem(editorOf('T2'), RULES, list, e1, to('G11'), TODAY), 'אין לך הרשאה לערוך את הטיוטה הזו');
    assert.equal(editProblem(null, RULES, list, e1, to('P1'), TODAY), 'אין לך הרשאה לערוך את הטיוטה הזו');
  });

  test('a running stay: an editor changes only its end; its start or מסגרת - an administrator only', () => {
    // A fixed today (the rules are given it), so the days never cross 31.12.
    const today = '2099-06-15';
    const running = stay('r1', 'B', 'east', 'G12', addDays(today, -5), addDays(today, 30));
    const edit = (changes: Partial<{ unitId: string; start: string; end: string }>) => ({ unitId: running.unitId, start: running.start, end: running.end, ...changes });
    assert.equal(editProblem(editorOf('T1'), RULES, [running], running, edit({ end: addDays(today, 60) }), today), '');
    assert.equal(editProblem(editorOf('T1'), RULES, [running], running, edit({ start: addDays(today, -3) }), today), RUNNING_ADMIN_ONLY);
    assert.equal(editProblem(editorOf('T1'), RULES, [running], running, edit({ unitId: 'P1' }), today), RUNNING_UNIT_ADMIN_ONLY);
    assert.equal(RUNNING_UNIT_ADMIN_ONLY, 'רק מנהל מערכת יכול לשנות מסגרת של שיבוץ שכבר התחיל');
    assert.ok(isPermissionProblem(RUNNING_UNIT_ADMIN_ONLY));
    assert.equal(editProblem(admin, RULES, [running], running, edit({ start: addDays(today, -3), unitId: 'P1' }), today), '');
  });

  test('the chips: the stay\'s own and those the user may place there; one elsewhere on those days greyed out, with why', () => {
    const edit = { unitId: 'G11', start: e1.start, end: e1.end };
    assert.deepEqual(editUnits(admin, RULES, list, e1, edit).map((chip) => [chip.id, chip.busy]), [
      ['T1', ''], ['G11', ''], ['P1', ''], ['G12', "G12 כבר ב'south' עד 10.05"], ['T2', ''], ['G21', "G21 כבר ב'south' עד 31.03"],
    ]);
    // The owner's editor: beneath them only (and the stay's own).
    assert.deepEqual(editUnits(editorOf('T1'), RULES, list, e1, edit).map((chip) => chip.id), ['G11', 'P1', 'G12']);
    // Other days: nobody busy.
    assert.deepEqual(editUnits(editorOf('T1'), RULES, list, e1, { ...edit, start: '2099-08-01', end: '2099-08-31' }).map((chip) => chip.busy), ['', '', '']);
  });

  test('saved in another year: said, the graph stays; the days in full when they leave the year on screen', () => {
    assert.equal(savedElsewhereText({ unitId: 'G11', start: '2100-01-05', end: '2100-02-01' }, '2099-01-01', '2099-12-31'), 'השיבוץ נשמר – הוא מופיע בשנת 2100');
    assert.equal(savedElsewhereText({ unitId: 'G11', start: '2098-01-05', end: '2098-02-01' }, '2099-01-01', '2099-12-31'), 'השיבוץ נשמר – הוא מופיע בשנת 2098');
    assert.equal(savedElsewhereText({ unitId: 'G11', start: '2099-12-01', end: '2100-02-01' }, '2099-01-01', '2099-12-31'), '');
    assert.equal(stayRange({ start: '2099-01-01', end: '2099-03-31' }, 2099), '01.01–31.03');
    assert.equal(stayRange({ start: '2099-12-01', end: '2100-01-31' }, 2099), '01/12/2099 – 31/01/2100');
  });
});

describe('"תעסוקה": copying another draft\'s part, and the copied mark (pure, SharePoint version)', () => {
  // Draft B (T1's): its part is T1, G11, P1, G12. Draft C (T2's): T2, G21.
  const fixture = () => [
    stay('P-a', 'approved', 'north', 'G11', '2099-01-01', '2099-01-31'),
    stay('b1', 'B', 'north', 'G11', '2099-01-01', '2099-02-28', { originId: 'P-a' }),
    stay('b2', 'B', 'north', 'G12', '2099-03-01', '2099-03-31'),
    stay('b3', 'B', 'pub', 'G11', '2099-04-01', '2099-04-30'),
    // B's own copy of C's part: not part of B.
    stay('bC', 'B', 'south', 'G21', '2099-01-01', '2099-01-31', { copiedFrom: 'C', copiedAt: stamp.now }),
    stay('a1', 'A', 'north', 'G11', '2099-01-01', '2099-01-31', { originId: 'P-a' }),
    stay('a4', 'A', 'pub', 'T2', '2099-04-10', '2099-04-20'),
    stay('a5', 'A', 'south', 'G21', '2099-05-01', '2099-05-31'),
    stay('c1', 'C', 'south', 'G21', '2099-01-01', '2099-02-28'),
    stay('c2', 'C', 'pub', 'T2', '2099-04-15', '2099-04-25'),
  ];

  test('the part of a draft: its owner\'s and beneath, in any space; not what it copied itself; none without an owner', () => {
    assert.deepEqual(draftPart(fixture(), UNITS, SETTINGS, 'B')!.stays.map((one) => one.id), ['b1', 'b2', 'b3']);
    assert.deepEqual(draftPart(fixture(), UNITS, SETTINGS, 'C')!.stays.map((one) => one.id), ['c1', 'c2']);
    assert.equal(draftPart(fixture(), UNITS, {}, 'B'), null);
  });

  test('into draft A: its stays of the part go, the part comes in marked; the rest of A stays; a clash is skipped', () => {
    const merge = mergePlan(fixture(), UNITS, SETTINGS, 'B', 'A', idsOnce(() => `N${Math.random()}`), stamp);
    assert.deepEqual(merge.replaced.map((one) => one.id), ['a1']);
    assert.deepEqual(merge.added.map((one) => [one.plan, one.spaceId, one.unitId, one.start, one.end, one.copiedFrom, one.copiedAt, one.originId]), [
      ['A', 'north', 'G11', '2099-01-01', '2099-02-28', 'B', stamp.now, 'P-a'],
      ['A', 'north', 'G12', '2099-03-01', '2099-03-31', 'B', stamp.now, undefined],
    ]);
    // b3 clashes with a4 (C's T2, in the public space): skipped, with why.
    assert.deepEqual(merge.skipped.map((one) => [one.stay.id, one.clash.kind, one.clash.stay.id]), [['b3', 'space', 'a4']]);
    assert.equal(skipReason(merge.skipped[0], UNITS, SPACES), 'חופף לT2');
    const a = merge.stays.filter((one) => one.plan === 'A');
    assert.deepEqual(a.filter((one) => !one.copiedFrom).map((one) => one.id).sort(), ['a4', 'a5']);
    // The other plans are untouched.
    assert.deepEqual(merge.stays.filter((one) => one.plan !== 'A'), fixture().filter((one) => one.plan !== 'A'));
  });

  test('made again on its own result: the same stays (no copy doubled); a copy made again replaces the earlier copies', () => {
    const idFor = idsOnce(() => `N${Math.random()}`);
    const once = mergePlan(fixture(), UNITS, SETTINGS, 'B', 'A', idFor, stamp);
    const twice = mergePlan(once.stays, UNITS, SETTINGS, 'B', 'A', idFor, stamp);
    assert.deepEqual(twice.stays, once.stays);
    assert.deepEqual(twice.added, once.added);
    assert.deepEqual(twice.skipped.map((one) => one.stay.id), ['b3']);
    // Nothing new in B: the same draft (nothing to write).
    const later = mergePlan(once.stays, UNITS, SETTINGS, 'B', 'A', idsOnce(() => `M${Math.random()}`), { ...stamp, now: '2098-12-02T08:00:00.000Z' });
    assert.equal(sameDraft(once.stays, later.stays, 'A'), true);
    // B changed: the earlier copies go, the new ones come; never both.
    const changed = once.stays.map((one) => (one.id === 'b2' ? { ...one, end: '2099-03-20' } : one));
    const again = mergePlan(changed, UNITS, SETTINGS, 'B', 'A', idsOnce(() => `M${Math.random()}`), { ...stamp, now: '2098-12-02T08:00:00.000Z' });
    assert.deepEqual(again.replaced.map((one) => one.copiedFrom), ['B', 'B']);
    const fromB = again.stays.filter((one) => one.plan === 'A' && one.copiedFrom === 'B');
    assert.deepEqual(fromB.map((one) => [one.unitId, one.end]), [['G11', '2099-02-28'], ['G12', '2099-03-20']]);
    assert.equal(sameDraft(once.stays, again.stays, 'A'), false);
    // Then C's part into A as well: both together, each only its own.
    const both = mergePlan(again.stays, UNITS, SETTINGS, 'C', 'A', idsOnce(() => `K${Math.random()}`), stamp);
    assert.deepEqual(both.replaced.map((one) => one.id).sort(), ['a4', 'a5']);
    assert.deepEqual(both.stays.filter((one) => one.plan === 'A').map((one) => `${one.unitId}:${one.copiedFrom ?? ''}`).sort(),
      ['G11:B', 'G12:B', 'G21:C', 'T2:C']);
  });

  test('between B and C: the other\'s part, replacing its earlier copy; a clash in a public space skipped', () => {
    const merge = mergePlan(fixture(), UNITS, SETTINGS, 'C', 'B', idsOnce(() => `N${Math.random()}`), stamp);
    assert.deepEqual(merge.replaced.map((one) => one.id), ['bC']);
    assert.deepEqual(merge.added.map((one) => [one.unitId, one.copiedFrom]), [['G21', 'C']]);
    // c2 (T2 in "pub") clashes with b3 (B's own G11 there).
    assert.deepEqual(merge.skipped.map((one) => [one.stay.id, one.clash.stay.id]), [['c2', 'b3']]);
    // B's own stays are untouched.
    assert.deepEqual(merge.stays.filter((one) => one.plan === 'B' && !one.copiedFrom).map((one) => one.id), ['b1', 'b2', 'b3']);
    // And back: C copies B's part.
    const back = mergePlan(fixture(), UNITS, SETTINGS, 'B', 'C', idsOnce(() => `N${Math.random()}`), stamp);
    assert.deepEqual(back.added.map((one) => one.unitId).sort(), ['G11', 'G12']);
    assert.deepEqual(back.skipped.map((one) => [one.stay.id, one.clash.stay.id]), [['b3', 'c2']]);
  });

  test('refused: a draft with no owner, a draft into itself, from draft A', () => {
    const idFor = idsOnce(() => 'X');
    assert.throws(() => mergePlan(fixture(), UNITS, { draftOwners: { B: 'T1' } }, 'C', 'A', idFor, stamp), { message: NO_DRAFT_OWNER('C'), status: 400 } as any);
    assert.equal(NO_DRAFT_OWNER('C'), "לטיוטה ג' אין מסגרת בעלים – אין ממנה מה להעתיק");
    assert.throws(() => mergePlan(fixture(), UNITS, SETTINGS, 'B', 'B', idFor, stamp), { status: 400 } as any);
    assert.throws(() => mergePlan(fixture(), UNITS, SETTINGS, 'A', 'B', idFor, stamp), { status: 400 } as any);
  });

  test('a copied stay: read only in B and C for their editors, changeable by the administrator; changeable in A; never carried into the approved plan', () => {
    const inB = stay('cb', 'B', 'south', 'G21', '2099-06-01', '2099-06-30', { copiedFrom: 'C', copiedAt: stamp.now });
    const inA = { ...inB, id: 'ca', plan: 'A' as const };
    // An editor of the draft (the owner T2 above G21, and G21 itself), and a visitor: read only.
    for (const who of [editorOf('T2'), editorOf('G21'), null]) assert.equal(copiedReadOnly(inB, who), 'C');
    assert.equal(copiedReadOnly(inB, admin), undefined);
    assert.equal(copiedReadOnly(inA, editorOf('T2')), undefined);
    const move = (one: Stay) => [{ before: one, after: { ...one, end: '2099-06-20' } }];
    assert.equal(stayChangeProblem(editorOf('T2'), RULES, [inB], move(inB), TODAY), COPIED_READ_ONLY('C'));
    assert.equal(stayChangeProblem(editorOf('T2'), RULES, [inB], [{ before: inB, after: null }], TODAY), COPIED_READ_ONLY('C'));
    assert.equal(stayChangeProblem(admin, RULES, [inB], move(inB), TODAY), '');
    assert.equal(stayChangeProblem(admin, RULES, [inB], [{ before: inB, after: null }], TODAY), '');
    assert.ok(isPermissionProblem(COPIED_READ_ONLY('C')) && isPermissionProblem(COPIED_READ_ONLY('B')));
    assert.equal(stayChangeProblem(admin, RULES, [inA], move(inA), TODAY), '');
    assert.equal(COPIED_READ_ONLY('C'), "הועתק מטיוטה ג' – כאן לקריאה בלבד. שינויים עושים בטיוטה ג', ואז מעתיקים שוב.");
    assert.equal(copiedNote(inB), COPIED_READ_ONLY('C'));
    assert.equal(copiedNote(inB, true), "הועתק מטיוטה ג' ב־28.11. אפשר לשנות אותו כאן, אבל העתקה חוזרת מטיוטה ג' תחליף אותו.");
    assert.equal(copiedNote(inA), "שולב מטיוטה ג' ב־28.11. אפשר לשנות אותו כאן, אבל שילוב חוזר מטיוטה ג' יחליף אותו.");
    assert.equal(copiedNote(inA, true), copiedNote(inA));
    assert.equal(copiedNote({ plan: 'A', copiedFrom: undefined }), '');
    // Approving A: the approved stays have no mark.
    const approved = approveDraft([inA], 'A', idsOnce(() => 'AP1'), stamp).filter((one) => one.plan === 'approved');
    assert.equal(approved.length, 1);
    assert.equal('copiedFrom' in approved[0] || 'copiedAt' in approved[0], false);
    // The legend above the graph.
    assert.deepEqual(copiedSources([inB], 'B'), [{ draft: 'C', label: "מטיוטה ג' – קריאה בלבד" }]);
    assert.deepEqual(copiedSources([inB], 'B', true), [{ draft: 'C', label: "מטיוטה ג'" }]);
    assert.deepEqual(copiedSources([inA, { ...inA, id: 'x', copiedFrom: 'B' }], 'A').map((one) => one.label), ["מטיוטה ב'", "מטיוטה ג'"]);
    assert.deepEqual(copiedSources([inB], 'approved'), []);
  });

  test('stays saved before the mark existed read as before; a mark that is not B or C is dropped', () => {
    const old = { id: 'o1', plan: 'B', spaceId: 'north', unitId: 'G11', start: '2099-01-01', end: '2099-01-31', version: 3, updatedAt: 'T', updatedBy: 'admin' };
    const decoded = decodeSpaces(JSON.stringify({ stays: [
      old,
      { ...old, id: 'o2', copiedFrom: 'A', copiedAt: stamp.now },
      { ...old, id: 'o3', copiedFrom: 'C', copiedAt: 5 },
      { ...old, id: 'o4', copiedFrom: 'B', copiedAt: stamp.now },
    ] }));
    assert.deepEqual(decoded.stays[0], old);
    assert.deepEqual(decoded.stays.map((one) => [one.copiedFrom, one.copiedAt]), [[undefined, undefined], [undefined, undefined], ['C', undefined], ['B', stamp.now]]);
    assert.equal('copiedFrom' in decoded.stays[1], false);
  });

  test('"העתק מהמאושרת" and "איפוס" remove the copies\' marks - also when the draft\'s days already equal the approved plan', () => {
    const p1 = stay('P1', 'approved', 'north', 'G11', '2099-01-01', '2099-01-31');
    const plain = stay('b1', 'B', 'north', 'G11', '2099-01-01', '2099-01-31', { originId: 'P1' });
    const marked = { ...plain, copiedFrom: 'C' as const, copiedAt: stamp.now };
    // The same days, linked to the same approved stay, but marked as copied from C: not the same as a copy.
    assert.equal(sameAsCopy([p1, plain], 'approved', 'B'), true);
    assert.equal(sameAsCopy([p1, marked], 'approved', 'B'), false);
    // Another draft's mark does not count.
    assert.equal(sameAsCopy([p1, plain, { ...marked, id: 'c1', plan: 'C' }], 'approved', 'B'), true);
    const copied = copyPlan([p1, marked], 'approved', 'B', idsOnce(() => 'N1'), stamp).filter((one) => one.plan === 'B');
    assert.equal(copied.length, 1);
    assert.equal('copiedFrom' in copied[0] || 'copiedAt' in copied[0], false);
    assert.equal(resetDraft([p1, marked], 'B').some((one) => one.plan === 'B'), false);
  });

  test('the copy window\'s words, and what is said once done', () => {
    const merge = mergePlan(fixture(), UNITS, SETTINGS, 'B', 'A', idsOnce(() => `N${Math.random()}`), stamp);
    const words = mergeWindowText(merge, 'B', 'A', 'חטיבה 7');
    assert.deepEqual(words, {
      title: "שילוב מטיוטה ב'",
      what: "נלקחים מטיוטה ב' רק השיבוצים של חטיבה 7 והמסגרות שמתחתיה. שאר טיוטה א' לא משתנה.",
      replaced: "שיבוץ אחד של חטיבה 7 שכבר נמצא בטיוטה א'",
      replacedNote: "השיבוצים האלה יוצאים, ואלה של טיוטה ב' נכנסים במקומם.",
      after: 'את מה שלא הועתק אפשר לשבץ ידנית אחרי ההעתקה.',
      button: 'שילוב 2 שיבוצים',
    });
    // Made again: the earlier copies are replaced, with their date.
    const again = mergePlan(merge.stays, UNITS, SETTINGS, 'B', 'A', idsOnce(() => `M${Math.random()}`), stamp);
    assert.equal(mergeWindowText(again, 'B', 'A', 'חטיבה 7').replaced, "2 שיבוצים שהועתקו מטיוטה ב' ב־28.11");
    assert.equal(mergeWindowText(again, 'B', 'A', 'חטיבה 7').replacedNote, 'ההעתקה הקודמת יוצאת, והחדשה נכנסת במקומה.');
    // Between B and C.
    const toB = mergeWindowText(mergePlan(fixture(), UNITS, SETTINGS, 'C', 'B', idsOnce(() => 'Q'), stamp), 'C', 'B', 'חטיבה 8');
    assert.equal(toB.title, "העתק מטיוטה ג'");
    assert.equal(toB.what, "נלקחים מטיוטה ג' רק השיבוצים של חטיבה 8 והמסגרות שמתחתיה. בטיוטה ב' הם יסומנו \"מטיוטה ג'\" ויהיו לקריאה בלבד.");
    assert.equal(toB.replaced, "שיבוץ אחד שהועתק מטיוטה ג' ב־28.11");
    assert.equal(toB.button, 'העתקה שיבוץ אחד');
    // Nothing fits.
    const none = mergeWindowText({ stays: [], added: [], replaced: [], skipped: merge.skipped }, 'C', 'B', 'חטיבה 8');
    assert.deepEqual([none.button, none.after, none.replaced], ['אין מה להעתיק', "אין שיבוץ של חטיבה 8 שנכנס לטיוטה ב' בלי התנגשות.", '']);
    // For the admin, the copies are read-only for the draft's editors.
    assert.equal(mergeWindowText(mergePlan(fixture(), UNITS, SETTINGS, 'C', 'B', idsOnce(() => 'Q'), stamp), 'C', 'B', 'חטיבה 8', false, true).what,
      "נלקחים מטיוטה ג' רק השיבוצים של חטיבה 8 והמסגרות שמתחתיה. בטיוטה ב' הם יסומנו \"מטיוטה ג'\" ויהיו לקריאה בלבד לעורכי הטיוטה.");
    // An empty part (after "איפוס"): nothing said to be replaced, and why there is nothing to copy.
    const empty = mergeWindowText({ stays: [], added: [], replaced: again.added, skipped: [] }, 'B', 'A', 'חטיבה 7');
    assert.deepEqual([empty.button, empty.replaced, empty.after], ['אין מה להעתיק', '', "בטיוטה ב' אין שיבוצים של חטיבה 7 – אין מה להעתיק."]);
    // Copied before and nothing changed since: nothing to copy.
    const unchanged = mergeWindowText(again, 'B', 'A', 'חטיבה 7', true);
    assert.deepEqual([unchanged.button, unchanged.replaced, unchanged.after],
      ['אין מה להעתיק', '', "טיוטה א' כבר כוללת את השיבוצים של טיוטה ב' כמו שהם עכשיו – אין מה להעתיק."]);
    assert.deepEqual([staysCount(1), staysCount(7)], ['שיבוץ אחד', '7 שיבוצים']);
    assert.equal(mergeDoneText('B', 'A', { changed: true, added: 7, skipped: 2 }), "שולבו 7 שיבוצים מטיוטה ב'. 2 לא הועתקו בגלל התנגשות.");
    assert.equal(mergeDoneText('C', 'B', { changed: true, added: 1, skipped: 1 }), "הועתק שיבוץ אחד מטיוטה ג'. אחד לא הועתק בגלל התנגשות.");
    assert.equal(mergeDoneText('C', 'B', { changed: true, added: 3, skipped: 0 }), "הועתקו 3 שיבוצים מטיוטה ג'.");
    assert.equal(mergeDoneText('B', 'A', { changed: false }), "לא היה מה להעתיק מטיוטה ב'.");
  });

  test('the draft row: approving in draft A only; the copy group by who edits the draft', () => {
    assert.equal(draftTools(admin, UNITS, SETTINGS, 'A').approve, true);
    for (const plan of ['B', 'C'] as const) assert.equal(draftTools(admin, UNITS, SETTINGS, plan).approve, false);
    assert.deepEqual(draftTools(editorOf('G11'), UNITS, SETTINGS, 'B').copyFrom, ['C']);
    assert.deepEqual(draftTools(editorOf('T2'), UNITS, SETTINGS, 'B').copyFrom, []);
    assert.deepEqual(draftTools(editorOf('T1'), UNITS, SETTINGS, 'A').copyFrom, []);
    assert.deepEqual(draftTools(null, UNITS, SETTINGS, 'A').copyFrom, []);
  });

  test('the edit window (1280x800, 43 מסגרות): a centered window like an event\'s, all the chips at once - no placing by the row, no list made shorter', async () => {
    const source = readComponent('OccupancyGraph.tsx');
    // The edit is a window now (StayDialog), not a bubble: the placement code that only served it is gone.
    const place = source.slice(source.indexOf('function placeBubble()'), source.indexOf('const placeLatest'));
    assert.ok(place.length > 0);
    assert.doesNotMatch(place, /kind === 'edit'|roomBelow|max-height|newSide/);
    assert.doesNotMatch(source, /const floor = i === 0 \? 96 : 48;/);
    assert.match(source, /function editStayDialog\(/);
    const css = await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8');
    // 700px wide; the chips and their reasons are never cut to a scroll of their own.
    assert.match(css, /\.modal:has\(\.stay-dialog\) \{\s*width: min\(700px, calc\(100vw - 32px\)\);\s*\/\*[^*]*\*\/\s*overflow: visible;/);
    assert.doesNotMatch(css, /\.b-units,\s*\.b-form > \.len-why|max-height: 220px/);
  });
});

// ---------- the site ----------

const sampleStay = (fields: Partial<Stay>): Stay => ({
  id: `ST-${Math.random().toString(36).slice(2)}`, plan: 'B', spaceId: '', unitId: '', start: '2099-01-01', end: '2099-01-31',
  version: 1, updatedAt: '2098-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('"תעסוקה": editing a stay and copying drafts on the site, in every direction (SharePoint version)', () => {
  let site: Site;
  let adminApi: Api;
  /** Editors: of T1 (owner of draft B), of G11 beneath it (P1 beneath G11), of T2 (owner of draft C). */
  let top1: Api;
  let g11: Api;
  let top2: Api;
  let guest: Api;
  let database: Database;
  const ids: Record<string, string> = {};
  const sp: Record<string, string> = {};
  const stays = async () => adminApi.reopen()('GET', '/api/stays') as Promise<Stay[]>;
  const setStays = (list: Stay[]) => database.mutate((draft) => {
    draft.stays = list;
  });
  const copies = async () => (await adminApi.reopen()('GET', '/api/backups')).map((backup: any) => backup.label as string);
  const put = (api: Api, id: string, body: unknown) => api.reopen()('PUT', `/api/stays/${id}`, body);
  const copy = (api: Api, plan: string, from: string, seen?: unknown) => api.reopen()('POST', `/api/occupancy/plans/${plan}/copy`, { from, seen });

  before(async () => {
    site = await folderSite();
    adminApi = site.admin;
    const add = async (name: string, parent = '') => (ids[name] = (await adminApi('POST', '/api/units', { name, parentId: parent ? ids[parent] : '' })).id);
    await add('חטיבה 7');
    await add('גדוד 11', 'חטיבה 7');
    await add('פלוגה 1', 'גדוד 11');
    await add('גדוד 12', 'חטיבה 7');
    await add('חטיבה 8');
    await add('גדוד 21', 'חטיבה 8');
    for (const id of Object.values(ids)) await adminApi('PUT', `/api/units/${id}/schedulable`, { schedulable: true });
    await adminApi('PUT', '/api/occupancy/owners', { B: ids['חטיבה 7'], C: ids['חטיבה 8'] });
    for (const [name, owner] of [['צפון', 'גדוד 11'], ['דרום', 'גדוד 21'], ['ציבורי', 'חטיבה 7'], ['מזרח', 'גדוד 12']]) {
      sp[name] = (await adminApi('POST', '/api/spaces', { name, unitId: ids[owner], classification: 'ציבורי' })).id;
    }
    for (const [username, unitName] of [['top1', 'חטיבה 7'], ['g11', 'גדוד 11'], ['top2', 'חטיבה 8']]) {
      await adminApi('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId: ids[unitName] });
    }
    top1 = site.visitor();
    await top1.login('top1');
    g11 = site.visitor();
    await g11.login('g11');
    top2 = site.visitor();
    await top2.login('top2');
    guest = site.visitor();
    database = new Database(new FolderStorage(site.folderUrl!));
  });
  after(() => site.close());

  test('editing: the מסגרת by who may (beneath, not above, not another branch, not a visitor); a clash refused; across 31.12 refused', async () => {
    await setStays([
      sampleStay({ id: 'E1', spaceId: sp['צפון'], unitId: ids['גדוד 11'], start: '2099-02-01', end: '2099-05-15' }),
      sampleStay({ id: 'X1', spaceId: sp['צפון'], unitId: ids['גדוד 12'], start: '2099-05-16', end: '2099-07-31' }),
    ]);
    // The owner's editor: G11 -> P1 (both beneath them).
    const moved = await put(top1, 'E1', { unitId: ids['פלוגה 1'], version: 1 });
    assert.deepEqual([moved.unitId, moved.version, moved.updatedBy], [ids['פלוגה 1'], 2, 'top1']);
    // Not to another branch's מסגרת.
    await assert.rejects(put(top1, 'E1', { unitId: ids['גדוד 21'], version: 2 }), refused(403, /^אפשר לשבץ רק מסגרות שמתחת למסגרת שלך$/));
    // The editor of G11: P1 is beneath it - the days, yes; its own מסגרת, no.
    await put(g11, 'E1', { end: '2099-05-10', version: 2 });
    await assert.rejects(put(g11, 'E1', { unitId: ids['גדוד 11'], version: 3 }), refused(403));
    // Another branch, a visitor: no.
    await assert.rejects(put(top2, 'E1', { end: '2099-05-01', version: 3 }), refused(403));
    await assert.rejects(put(guest, 'E1', { end: '2099-05-01', version: 3 }), refused(401));
    // A clash in the space is refused; so is an end in the next year (the years are separated).
    await assert.rejects(put(top1, 'E1', { end: '2099-05-31', version: 3 }), refused(400, /תפוס על ידי גדוד 12/));
    await assert.rejects(put(top1, 'X1', { end: '2100-02-28', version: 1 }), refused(400, /^שיבוץ לא יכול לחצות את סוף השנה – אפשר עד 31\.12\.2099\./));
    assert.equal((await put(top1, 'X1', { end: '2099-12-31', version: 1 })).end, '2099-12-31');
    // The administrator, the מסגרת and both days at once.
    const done = await put(adminApi, 'E1', { unitId: ids['גדוד 11'], start: '2099-01-15', end: '2099-05-15', version: 3 });
    assert.deepEqual([done.unitId, done.start, done.end, done.version], [ids['גדוד 11'], '2099-01-15', '2099-05-15', 4]);
    assert.equal((await stays()).length, 2);
    // "שינויים אחרונים" gets nothing for an edit.
    assert.equal((await adminApi.reopen()('GET', '/api/changes')).filter((change: any) => /שיבוץ|טיוטה/.test(change.action)).length, 0);
  });

  // The site's today is the real one: the days are kept inside this year (a stay never crosses 31.12);
  // on 31.12 itself there is no later day of the year to move the end to.
  const realToday = israelIsoDate(new Date());
  test('editing a running stay: an editor only its end; the administrator its start and מסגרת too', { skip: realToday.endsWith('-12-31') && 'no later day this year' }, async () => {
    const today = realToday;
    const first = `${today.slice(0, 4)}-01-01`;
    const last = `${today.slice(0, 4)}-12-31`;
    const start = addDays(today, -5) < first ? first : addDays(today, -5);
    const end = addDays(today, 30) > addDays(last, -1) ? addDays(last, -1) : addDays(today, 30);
    const longer = addDays(today, 60) > last ? last : addDays(today, 60);
    await setStays([sampleStay({ id: 'R1', spaceId: sp['מזרח'], unitId: ids['גדוד 12'], start, end })]);
    await assert.rejects(put(top1, 'R1', { start: addDays(start, 1), version: 1 }), refused(403, /^רק מנהל מערכת יכול/));
    await assert.rejects(put(top1, 'R1', { unitId: ids['פלוגה 1'], version: 1 }), refused(403, /^רק מנהל מערכת יכול/));
    assert.equal((await put(top1, 'R1', { end: longer, version: 1 })).end, longer);
    const byAdmin = await put(adminApi, 'R1', { start: addDays(start, 1), unitId: ids['פלוגה 1'], version: 2 });
    assert.deepEqual([byAdmin.start, byAdmin.unitId], [addDays(start, 1), ids['פלוגה 1']]);
  });

  test('two editors at once on one stay: the second is refused, "עודכן בינתיים", nothing lost or doubled', async () => {
    await setStays([sampleStay({ id: 'T1', spaceId: sp['צפון'], unitId: ids['פלוגה 1'], start: '2099-03-01', end: '2099-03-31' })]);
    const [first, second] = await Promise.allSettled([
      put(top1, 'T1', { unitId: ids['גדוד 12'], version: 1 }),
      put(g11, 'T1', { end: '2099-04-15', version: 1 }),
    ]);
    const outcomes = [first.status, second.status].sort();
    assert.deepEqual(outcomes, ['fulfilled', 'rejected']);
    const failed = (first.status === 'rejected' ? first : second) as PromiseRejectedResult;
    assert.ok(refused(409, /עודכן בינתיים/)(failed.reason));
    const [kept] = await stays();
    assert.equal(kept.version, 2);
    assert.equal((await stays()).length, 1);
  });

  // Draft B (T1's) and C (T2's), and the administrator's draft A, with a clash in the public space.
  const drafts = () => [
    sampleStay({ id: 'P-A', plan: 'approved', spaceId: sp['צפון'], unitId: ids['גדוד 11'], start: '2099-01-01', end: '2099-01-31' }),
    sampleStay({ id: 'B1', plan: 'B', originId: 'P-A', spaceId: sp['צפון'], unitId: ids['גדוד 11'], start: '2099-01-01', end: '2099-02-28' }),
    sampleStay({ id: 'B2', plan: 'B', spaceId: sp['צפון'], unitId: ids['גדוד 12'], start: '2099-03-01', end: '2099-03-31' }),
    sampleStay({ id: 'B3', plan: 'B', spaceId: sp['ציבורי'], unitId: ids['גדוד 11'], start: '2099-04-01', end: '2099-04-30' }),
    sampleStay({ id: 'A1', plan: 'A', originId: 'P-A', spaceId: sp['צפון'], unitId: ids['גדוד 11'], start: '2099-01-01', end: '2099-01-31' }),
    sampleStay({ id: 'A2', plan: 'A', spaceId: sp['ציבורי'], unitId: ids['חטיבה 8'], start: '2099-04-10', end: '2099-04-20' }),
    sampleStay({ id: 'C1', plan: 'C', spaceId: sp['דרום'], unitId: ids['גדוד 21'], start: '2099-01-01', end: '2099-02-28' }),
    sampleStay({ id: 'C2', plan: 'C', spaceId: sp['ציבורי'], unitId: ids['חטיבה 8'], start: '2099-04-15', end: '2099-04-25' }),
  ];

  test('merging into draft A: only its part, a clash skipped, the rest of A kept; made again it replaces; a safety copy, no change log line', async () => {
    await setStays(drafts());
    const copiesBefore = (await copies()).length;
    const merged = await copy(adminApi, 'A', 'B', planMarks(drafts(), ['A', 'B']));
    assert.deepEqual(merged, { changed: true, added: 2, replaced: 1, skipped: 1 });
    const inA = (await stays()).filter((one) => one.plan === 'A');
    assert.deepEqual(inA.filter((one) => !one.copiedFrom).map((one) => one.id), ['A2']);
    assert.deepEqual(inA.filter((one) => one.copiedFrom === 'B').map((one) => [one.unitId, one.start, one.end, one.originId ?? '']).sort(), [
      [ids['גדוד 11'], '2099-01-01', '2099-02-28', 'P-A'], [ids['גדוד 12'], '2099-03-01', '2099-03-31', ''],
    ].sort());
    assert.deepEqual((await copies()).length, copiesBefore + 1);
    assert.ok((await copies()).includes("לפני העתקה אל טיוטה א'"));
    // The same again: nothing to change.
    assert.deepEqual(await copy(adminApi, 'A', 'B'), { changed: false, added: 0, replaced: 0, skipped: 1 });
    // B changed meanwhile by its editor; a screen from before is refused; then merged again, replacing.
    const shown = planMarks(await stays(), ['A', 'B']);
    await put(top1, 'B2', { end: '2099-03-20', version: 1 });
    await assert.rejects(copy(adminApi, 'A', 'B', shown), refused(409, /^טיוטה ב' עודכנה בינתיים/));
    assert.deepEqual(await copy(adminApi, 'A', 'B', planMarks(await stays(), ['A', 'B'])), { changed: true, added: 2, replaced: 2, skipped: 1 });
    const fromB = (await stays()).filter((one) => one.plan === 'A' && one.copiedFrom === 'B');
    assert.deepEqual(fromB.map((one) => one.end).sort(), ['2099-02-28', '2099-03-20']);
    // And C's part into A as well: A2 (C's חטיבה 8) is replaced by C's own.
    assert.deepEqual(await copy(adminApi, 'A', 'C'), { changed: true, added: 2, replaced: 1, skipped: 0 });
    assert.deepEqual((await stays()).filter((one) => one.plan === 'A').map((one) => one.copiedFrom).sort(), ['B', 'B', 'C', 'C']);
    // A merged stay may be changed in A (the administrator's), and keeps its mark.
    const [mergedOne] = (await stays()).filter((one) => one.plan === 'A' && one.copiedFrom === 'C' && one.spaceId === sp['דרום']);
    const changed = await put(adminApi, mergedOne.id, { end: '2099-02-20', version: mergedOne.version });
    assert.deepEqual([changed.end, changed.copiedFrom], ['2099-02-20', 'C']);
    // Who may: into A the administrator only.
    for (const [api, status] of [[top1, 403], [g11, 403], [top2, 403], [guest, 401]] as const) await assert.rejects(copy(api, 'A', 'B'), refused(status));
    assert.equal((await adminApi.reopen()('GET', '/api/changes')).filter((change: any) => change.action === 'אישור טיוטה').length, 0);
  });

  test('between B and C: by who edits the draft; read only there for its editors, the administrator may change it; a clash in the public space skipped; approving A drops the mark', async () => {
    await setStays(drafts());
    // Into B: the administrator and B's editors; not C's editor, not a visitor.
    await assert.rejects(copy(top2, 'B', 'C'), refused(403));
    await assert.rejects(copy(guest, 'B', 'C'), refused(401));
    await assert.rejects(copy(top1, 'B', 'B'), refused(400));
    assert.deepEqual(await copy(top1, 'B', 'C'), { changed: true, added: 1, replaced: 0, skipped: 1 });
    const [inB] = (await stays()).filter((one) => one.plan === 'B' && one.copiedFrom === 'C');
    assert.equal(inB.unitId, ids['גדוד 21']);
    // Read only in B for its editors (B's owner and an editor beneath it): no change, no delete; C's editor and a visitor are refused too.
    for (const api of [top1, g11]) {
      await assert.rejects(put(api, inB.id, { end: '2099-02-20', version: 1 }), refused(403, /^הועתק מטיוטה ג' – כאן לקריאה בלבד/));
      await assert.rejects(api.reopen()('DELETE', `/api/stays/${inB.id}?version=1`), refused(403));
    }
    await assert.rejects(put(top2, inB.id, { end: '2099-02-20', version: 1 }), refused(403));
    await assert.rejects(put(guest, inB.id, { end: '2099-02-20', version: 1 }), refused(401));
    // The administrator may change it; it keeps its mark, and a copy again from C replaces the change.
    const changedB = await put(adminApi, inB.id, { end: '2099-02-20', version: 1 });
    assert.deepEqual([changedB.end, changedB.copiedFrom], ['2099-02-20', 'C']);
    assert.deepEqual(await copy(top1, 'B', 'C'), { changed: true, added: 1, replaced: 1, skipped: 1 });
    const [againB] = (await stays()).filter((one) => one.plan === 'B' && one.copiedFrom === 'C');
    assert.equal(againB.end, inB.end);
    // And may delete it; copied once more, it is back.
    await adminApi.reopen()('DELETE', `/api/stays/${againB.id}?version=${againB.version}`);
    assert.equal((await stays()).filter((one) => one.plan === 'B' && one.copiedFrom === 'C').length, 0);
    assert.deepEqual(await copy(top1, 'B', 'C'), { changed: true, added: 1, replaced: 0, skipped: 1 });
    // A new stay in B may not clash with it either.
    await assert.rejects(top1.reopen()('POST', '/api/stays', { plan: 'B', spaceId: sp['דרום'], unitId: ids['גדוד 12'], start: '2099-02-01', end: '2099-02-10' }), refused(400));
    // Into C: C's editor (and back the same way); B's editor may not; the editor of G11 (B's) may copy into B.
    await assert.rejects(copy(top1, 'C', 'B'), refused(403));
    assert.deepEqual(await copy(top2, 'C', 'B'), { changed: true, added: 2, replaced: 0, skipped: 1 });
    assert.deepEqual(await copy(g11, 'B', 'C'), { changed: false, added: 0, replaced: 0, skipped: 1 });
    // A draft with no owner has no part.
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { C: '' });
    await assert.rejects(copy(adminApi, 'A', 'C'), refused(400, /^לטיוטה ג' אין מסגרת בעלים/));
    await adminApi.reopen()('PUT', '/api/occupancy/owners', { C: ids['חטיבה 8'] });
    // Approving draft A: the approved stays carry no mark; B and C cannot be approved.
    await setStays([
      sampleStay({ id: 'AA', plan: 'A', spaceId: sp['דרום'], unitId: ids['גדוד 21'], start: '2099-01-01', end: '2099-01-31', copiedFrom: 'C', copiedAt: '2098-11-28T08:00:00.000Z' }),
    ]);
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/B/approve'), refused(400));
    await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve');
    const approved = (await stays()).filter((one) => one.plan === 'approved');
    assert.equal(approved.length, 1);
    assert.equal(approved[0].copiedFrom, undefined);
    assert.equal((await stays()).find((one) => one.id === 'AA')!.copiedFrom, 'C');
  });

  test('"העתק מהמאושרת" and "איפוס" remove the copied stays and their marks, also when the draft already equals the approved plan', async () => {
    const approvedStay = sampleStay({ id: 'AP1', plan: 'approved', spaceId: sp['מזרח'], unitId: ids['גדוד 12'], start: '2099-01-01', end: '2099-01-31' });
    const mark = { copiedFrom: 'C' as const, copiedAt: '2098-11-28T08:00:00.000Z' };
    // Draft B's days equal the approved plan, but its stay is a marked copy from C (read only for B's editor).
    await setStays([approvedStay, sampleStay({ id: 'MB1', plan: 'B', spaceId: sp['מזרח'], unitId: ids['גדוד 12'], start: '2099-01-01', end: '2099-01-31', originId: 'AP1', ...mark })]);
    assert.deepEqual(await copy(top1, 'B', 'approved'), { changed: true });
    const inB = (await stays()).filter((one) => one.plan === 'B');
    assert.deepEqual(inB.map((one) => [one.originId, one.copiedFrom, one.copiedAt]), [['AP1', undefined, undefined]]);
    // No longer read only for B's editor.
    assert.equal((await put(top1, inB[0].id, { end: '2099-01-20', version: inB[0].version })).end, '2099-01-20');
    // Made again on the plain copy: nothing to do.
    await copy(top1, 'B', 'approved');
    assert.deepEqual(await copy(top1, 'B', 'approved'), { changed: false });
    // A marked copy next to other stays: the copy replaces the whole draft, no mark left.
    await setStays([approvedStay, sampleStay({ id: 'MB2', plan: 'B', spaceId: sp['מזרח'], unitId: ids['גדוד 12'], ...mark }), sampleStay({ id: 'PB', plan: 'B', spaceId: sp['צפון'], unitId: ids['גדוד 11'] })]);
    assert.deepEqual(await copy(top1, 'B', 'approved'), { changed: true });
    assert.deepEqual((await stays()).filter((one) => one.plan === 'B').map((one) => [one.originId, one.copiedFrom]), [['AP1', undefined]]);
    // "איפוס": the draft emptied, its marked copies too.
    await setStays([approvedStay, sampleStay({ id: 'MB3', plan: 'B', spaceId: sp['דרום'], unitId: ids['גדוד 21'], ...mark })]);
    await top1.reopen()('POST', '/api/occupancy/plans/B/reset');
    assert.equal((await stays()).filter((one) => one.plan === 'B').length, 0);
    assert.equal((await stays()).filter((one) => one.plan === 'approved').length, 1);
  });
});

describe('"תעסוקה": an edit and a merge made again after a missed read-back (SharePoint version)', () => {
  test('each made once: no stay doubled or lost, one safety copy for the merge, the same counts', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'test-password-1' });
      const top = await adminApi('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
      const sub = await adminApi('POST', '/api/units', { name: 'גדוד 11', parentId: top.id });
      const other = await adminApi('POST', '/api/units', { name: 'גדוד 12', parentId: top.id });
      for (const id of [sub.id, other.id]) await adminApi('PUT', `/api/units/${id}/schedulable`, { schedulable: true });
      await adminApi('PUT', '/api/occupancy/owners', { B: top.id });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: top.id });
      const database = new Database(new FolderStorage(lib.folderUrl));
      const list = [
        sampleStay({ id: 'B1', plan: 'B', spaceId: space.id, unitId: sub.id, start: '2099-01-01', end: '2099-01-31' }),
        sampleStay({ id: 'B2', plan: 'B', spaceId: space.id, unitId: other.id, start: '2099-02-01', end: '2099-02-28' }),
        sampleStay({ id: 'A1', plan: 'A', spaceId: space.id, unitId: sub.id, start: '2099-01-01', end: '2099-01-20' }),
      ];
      await database.mutate((draft) => {
        draft.stays = list;
      });
      const spacesOnly = { file: (name: string) => name === SPACES_FILE };
      // The edit: the מסגרת and the end, once.
      const edited = await withMissedCheck(adminApi, () => adminApi('PUT', '/api/stays/B2', { unitId: sub.id, start: '2099-03-01', end: '2099-03-31', version: 1 }), spacesOnly);
      assert.deepEqual([edited.unitId, edited.version], [sub.id, 2]);
      const afterEdit = await adminApi('GET', '/api/stays');
      assert.equal(afterEdit.length, 3);
      assert.deepEqual(afterEdit.find((one: Stay) => one.id === 'B2').version, 2);
      // The merge into A, sent with its marks: done once, not refused as stale by its own save.
      const seen = planMarks(afterEdit, ['A', 'B']);
      const outcome = await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/A/copy', { from: 'B', seen }), spacesOnly);
      assert.deepEqual(outcome, { changed: true, added: 2, replaced: 1, skipped: 0 });
      const last = await adminApi('GET', '/api/stays');
      assert.deepEqual(last.filter((one: Stay) => one.plan === 'A').map((one: Stay) => [one.copiedFrom, one.start]).sort(), [['B', '2099-01-01'], ['B', '2099-03-01']]);
      assert.equal(last.filter((one: Stay) => one.plan === 'B').length, 2);
      const labels = (await adminApi('GET', '/api/backups')).map((backup: any) => backup.label);
      assert.deepEqual(labels.filter((label: string) => /טיוטה/.test(label)), ["לפני העתקה אל טיוטה א'"]);
    } finally {
      await lib.close();
    }
  });
});
