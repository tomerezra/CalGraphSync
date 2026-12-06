// SharePoint version only, "תעסוקה": full separation between years (user, 3.12: "אני צריך שתהיה הפרדה
// מלאה בין שנה לשנה"; "3" - every action on the year on screen, with a hard cut at 31.12; "1" - stays
// that crossed the year split once; "1" - a new stay cut at 31.12). The pure rules: a stay never
// crosses 31.12 (drags stop there, the edit window's end, "+" cut with its message, the site refuses
// it); "איפוס", "העתק מהמאושרת", "שילוב" / "העתקה", approving, the gaps, the empty check, the compare
// and the "updated" stamp of the year on screen only; the year named on the buttons, the windows and
// the approval line. The one-time split (every plan, the links to the approved plan kept per year, made
// again changes nothing). On the site: who may split, in every direction; the one line; a save cut
// short and made again neither doubles stays nor lines; approving one year leaves another untouched;
// "איפוס" / copy / merge per year by the administrator and the owner's editor.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import {
  approveBlock, approveNotes, borderDate, draftAskText, draftDoneText, endDate, mergeDoneText, mergeWindowText, movePlacement, planUpdated, startDate, withYear,
} from '../client/src/occupancyGraph.ts';
import {
  approvalLine, approveDraft, compareToApproved, copyPlan, CROSSES_YEAR, crossesYear, DRAFT_APPROVED, durationChoices, EMPTY_DRAFT_YEAR, holes, idsOnce, inPlanYear,
  mergePlan, planCopyLabel, planMarks, resetDraft, sameAsApproved, sameAsCopy, sameDraft, SPLIT_COPY_LABEL, SPLIT_LINE, splitCrossingStays, stayChangeProblem,
  YEAR_CUT, yearEndOf,
} from '../client/src/occupancyRules.ts';
import { Database } from '../client/src/files/database.ts';
import { SPACES_FILE } from '../client/src/files/dataModel.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { ADMIN, type Change, type Stay, type Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';
import { flat, readComponent, readSource } from './source.ts';

// ---------- fixtures of the pure helpers ----------

const unit = (id: string, parentId = '', extra: Partial<Unit> = {}): Unit =>
  ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true, ...extra });
/** Two branches: T1 > A > A1, and T2 > B. Draft B is owned by T1, C by T2. */
const UNITS: Unit[] = [unit('T1'), unit('A', 'T1'), unit('A1', 'A'), unit('T2'), unit('B', 'T2')];
const SETTINGS = { draftOwners: { B: 'T1', C: 'T2' } };
const SPACES = [{ id: 'north', name: 'צפון', unitId: 'T1', classification: 'ציבורי' as const, active: true }, { id: 'south', name: 'דרום', unitId: 'T1', classification: 'ציבורי' as const, active: true }];
const RULES = { units: UNITS, spaces: SPACES, settings: SETTINGS };
const admin = { role: ADMIN, unitId: '' };
const editorOf = (unitId: string) => ({ role: EDITOR, unitId });
const TODAY = '2030-01-01';
let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'A', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const stamp = { now: '2030-12-05T10:00:00.000Z', by: 'admin' };
const ofPlan = (list: Stay[], plan: Stay['plan']) => list.filter((one) => one.plan === plan);
const days = (list: Stay[]) => list.map((one) => `${one.unitId}:${one.start}..${one.end}`).sort();

describe('"תעסוקה" years: a stay never crosses 31.12 (pure, SharePoint version)', () => {
  test('the rule, for the administrator and an editor, a new stay, an edit and a handover; 31.12 itself is fine', () => {
    assert.equal(CROSSES_YEAR(2031), 'שיבוץ לא יכול לחצות את סוף השנה – אפשר עד 31.12.2031. להמשך בינואר יש ליצור שיבוץ ב־2032.');
    assert.equal(crossesYear({ start: '2031-12-25', end: '2032-01-05' }), true);
    assert.equal(crossesYear({ start: '2031-12-25', end: '2031-12-31' }), false);
    assert.equal(yearEndOf('2031-03-04'), '2031-12-31');
    const fresh = (end: string) => [{ before: null, after: { id: '(new)', plan: 'B' as const, spaceId: 'north', unitId: 'A1', start: '2031-12-01', end } }];
    for (const who of [admin, editorOf('T1')]) {
      assert.equal(stayChangeProblem(who, RULES, [], fresh('2032-01-05'), TODAY), CROSSES_YEAR(2031));
      assert.equal(stayChangeProblem(who, RULES, [], fresh('2031-12-31'), TODAY), '');
    }
    const one = stay({ plan: 'B', start: '2031-11-01', end: '2031-11-30' });
    assert.equal(stayChangeProblem(admin, RULES, [one], [{ before: one, after: { ...one, end: '2032-02-01' } }], TODAY), CROSSES_YEAR(2031));
    // A whole stay moved into the next year (its start too) does not cross: allowed.
    assert.equal(stayChangeProblem(admin, RULES, [one], [{ before: one, after: { ...one, start: '2032-01-01', end: '2032-02-01' } }], TODAY), '');
    // A handover that would leave the first running into the next year.
    const first = stay({ plan: 'B', start: '2031-10-01', end: '2031-12-15' });
    const second = stay({ plan: 'B', unitId: 'A', start: '2031-12-16', end: '2032-03-01' });
    assert.equal(stayChangeProblem(admin, RULES, [first, second], [
      { before: first, after: { ...first, end: '2032-01-09' } }, { before: second, after: { ...second, start: '2032-01-10' } },
    ], TODAY), CROSSES_YEAR(2031));
  });

  test('"+": a length that would run past 31.12 is cut there (yearCut) with its message; the next stay\'s cut comes first', () => {
    assert.equal(YEAR_CUT(2026), 'השיבוץ נחתך בסוף השנה. להמשך בינואר יש ליצור שיבוץ ב־2027.');
    const [weeks, months] = durationChoices([], 'A', 'north', 'A1', '2031-11-20', UNITS, SPACES);
    assert.deepEqual([weeks.end, weeks.cut, weeks.yearCut], ['2031-12-31', false, true]);
    assert.deepEqual([months.end, months.cut, months.yearCut], ['2031-12-31', false, true]);
    // Inside the year: not cut.
    assert.equal(durationChoices([], 'A', 'north', 'A1', '2031-03-01', UNITS, SPACES)[0].yearCut, false);
    // A next stay before 31.12 cuts first (its own message); one after 31.12 does not, the year does.
    const next = stay({ start: '2031-12-10', end: '2031-12-31' });
    const [early] = durationChoices([next], 'A', 'north', 'A1', '2031-11-20', UNITS, SPACES);
    assert.deepEqual([early.end, early.cut, early.yearCut], ['2031-12-09', true, false]);
    const later = stay({ start: '2032-01-10', end: '2032-02-01' });
    const [year] = durationChoices([later], 'A', 'north', 'A1', '2031-11-20', UNITS, SPACES);
    assert.deepEqual([year.end, year.cut, year.yearCut], ['2031-12-31', false, true]);
  });

  test('drags stop at 31.12: an end, a start, a border between years, a bar moved', () => {
    const one = stay({ start: '2031-11-01', end: '2031-11-30' });
    // A boundary past the year (the track's left edge is 1.1 of the next year): the end stops at 31.12.
    assert.equal(endDate(one, [one], '2032-03-01'), '2031-12-31');
    assert.equal(endDate(one, [one], '2031-12-15'), '2031-12-14');
    const jan = stay({ start: '2032-01-05', end: '2032-02-01' });
    assert.equal(startDate(jan, [jan], '2031-12-01'), '2032-01-01');
    // Two stays one after the other across the year (a split stay): their border does not move.
    const dec = stay({ start: '2031-12-01', end: '2031-12-31' });
    const janNext = stay({ start: '2032-01-01', end: '2032-01-31' });
    for (const boundary of ['2031-12-10', '2032-01-01', '2032-01-20']) assert.equal(borderDate(dec, janNext, boundary), '2032-01-01');
    // A bar moved after the last stay of a row, its length running past 31.12: cut there.
    const moved = stay({ spaceId: 'south', start: '2031-03-01', end: '2031-03-31' });
    const late = stay({ start: '2031-01-01', end: '2031-12-20' });
    assert.deepEqual(movePlacement(moved, [late], '2031-06-01', { from: '2031-01-01', to: '2031-12-31' }), { start: '2031-12-21', end: '2031-12-31', fitted: false });
  });

  test('the edit window and the new-stay window: the end field cannot go past 31.12; "+" shows the cut message', () => {
    const graph = flat(readComponent('OccupancyGraph.tsx'));
    // The field shows the cut day (31.12), not the typed later day, so it agrees with the summary and the saved stay.
    assert.match(graph, /<DateField label="עד תאריך" value=\{cutAtYear \? end : b\.end\} min=\{start\} max=\{yearEndOf\(start\)\} openOn=\{start\} required/);
    assert.match(graph, /<DateField label="עד תאריך" value=\{b\.end\} required min=\{b\.start \|\| undefined\} max=\{yearEndOf\(b\.start \|\| stay\.start\)\}/);
    // A typed end past 31.12 in "אחר" is cut too, with the same message.
    assert.match(graph, /else if \(end > yearEndOf\(start\)\) \{ end = yearEndOf\(start\); yearCut = true; \}/);
    assert.match(graph, /\{cutAtYear && !problem && <p className="len-cut">\{YEAR_CUT\(Number\(start\.slice\(0, 4\)\)\)\}<\/p>\}/);
    const field = flat(readSource('DateField.tsx'));
    assert.match(field, /const blocked = \(day: string\) => \(!!min && day < min\) \|\| \(!!max && day > max\);/);
  });
});

describe('"תעסוקה" years: every whole-draft action on the year on screen only (pure, SharePoint version)', () => {
  // Draft A and the approved plan, in 2031 and 2032.
  const P31 = stay({ id: 'P31', plan: 'approved', start: '2031-01-01', end: '2031-06-30' });
  const P32 = stay({ id: 'P32', plan: 'approved', start: '2032-01-01', end: '2032-06-30' });
  const A31 = stay({ id: 'A31', originId: 'P31', start: '2031-01-01', end: '2031-07-31' });
  const A31b = stay({ id: 'A31b', unitId: 'A', start: '2031-08-01', end: '2031-12-31' });
  // 2032 of draft A is unfinished: a gap in north.
  const A32 = stay({ id: 'A32', originId: 'P32', start: '2032-01-01', end: '2032-02-28' });
  const A32b = stay({ id: 'A32b', unitId: 'A', start: '2032-04-01', end: '2032-05-31' });
  const all = [P31, P32, A31, A31b, A32, A32b];

  test('the year of a stay is its first day\'s; no year - every stay', () => {
    assert.equal(inPlanYear(2031)(A31), true);
    assert.equal(inPlanYear(2032)(A31), false);
    assert.equal(inPlanYear(2031)({ start: '2031-12-25' }), true);
    assert.equal(inPlanYear()(A32), true);
  });

  test('gaps, the compare, "same as approved", the empty check and the "updated" stamp - per year', () => {
    assert.deepEqual(holes(all, 'A', 2031), []);
    assert.deepEqual(holes(all, 'A', 2032), [{ spaceId: 'north', from: '2032-02-29', to: '2032-03-31' }]);
    const c31 = compareToApproved(all, 'A', 2031);
    assert.deepEqual([c31.added.map((one) => one.id), c31.changed.map(({ after: one }) => one.id), c31.removed.map((one) => one.id)], [['A31b'], ['A31'], []]);
    // A draft stay is matched only to an approved stay of its own year.
    const moved = { ...A32, start: '2031-09-01', end: '2031-09-30' };
    assert.deepEqual(compareToApproved([P31, P32, moved], 'A', 2031).added.map((one) => one.id), ['A32']);
    assert.deepEqual(compareToApproved([P31, P32, moved], 'A', 2032).removed.map((one) => one.id), ['P32']);
    assert.equal(sameAsApproved([P31, { ...A31, end: P31.end }, A32], 'A', 2031), true);
    assert.equal(sameAsApproved([P31, { ...A31, end: P31.end }, A32], 'A'), false);
    assert.equal(approveBlock(all, 'A', 2033), EMPTY_DRAFT_YEAR(2033));
    assert.equal(EMPTY_DRAFT_YEAR(2033), 'אין בטיוטה שיבוצים ב־2033 – אין מה לאשר');
    assert.equal(approveBlock(all, 'A', 2031), '');
    const later = { ...A32b, updatedAt: '2030-12-20T10:00:00.000Z' };
    assert.equal(planUpdated([A31, later], 'A', Date.parse('2031-01-15T00:00:00Z'), 2031), 'עודכנה 01.12');
    assert.equal(planUpdated([A31, later], 'A', Date.parse('2031-01-15T00:00:00Z'), 2032), 'עודכנה 20.12');
    assert.equal(planUpdated([A31], 'A', Date.now(), 2032), 'ריקה');
  });

  test('approving 2031 leaves 2032 of the approved plan as it is, even with 2032 unfinished; approving 2032 is refused for its gap', () => {
    const next = approveDraft(all, 'A', idsOnce(() => 'NEW'), stamp, 2031);
    assert.deepEqual(days(ofPlan(next, 'approved')), days([{ ...A31 }, { ...A31b }, P32]));
    assert.ok(ofPlan(next, 'approved').some((one) => one.id === 'P32' && one === P32));
    // The draft's 2032 stays are untouched.
    assert.ok(next.includes(A32) && next.includes(A32b));
    assert.throws(() => approveDraft(all, 'A', idsOnce(() => 'NEW'), stamp, 2032), /רווחים/);
    assert.throws(() => approveDraft(all, 'A', idsOnce(() => 'NEW'), stamp, 2033), (error: any) => error.message === EMPTY_DRAFT_YEAR(2033));
    // Made again on its own result: nothing more.
    const again = approveDraft(next, 'A', idsOnce(() => 'NEW2'), stamp, 2031);
    assert.deepEqual(days(ofPlan(again, 'approved')), days(ofPlan(next, 'approved')));
    assert.equal(again.length, next.length);
  });

  test('"איפוס", "העתק מהמאושרת" and the copy of another draft\'s part - the year on screen only', () => {
    assert.deepEqual(resetDraft(all, 'A', 2031).map((one) => one.id), ['P31', 'P32', 'A32', 'A32b']);
    const copied = copyPlan(all, 'approved', 'A', idsOnce(() => `C${(seq += 1)}`), stamp, 2032);
    assert.deepEqual(days(ofPlan(copied, 'A')), days([A31, A31b, P32]));
    assert.equal(sameAsCopy(copied, 'approved', 'A', 2032), true);
    assert.equal(sameAsCopy(copied, 'approved', 'A', 2031), false);
    // Draft B's part (T1's) of 2031 merged into A: A's 2031 stays of T1's מסגרות go, 2032 stays.
    const B31 = stay({ id: 'B31', plan: 'B', start: '2031-01-01', end: '2031-12-31' });
    const B32 = stay({ id: 'B32', plan: 'B', start: '2032-01-01', end: '2032-12-31' });
    const merge = mergePlan([...all, B31, B32], UNITS, SETTINGS, 'B', 'A', idsOnce(() => `M${(seq += 1)}`), stamp, 2031);
    assert.deepEqual(merge.added.map((one) => `${one.start}..${one.end}:${one.copiedFrom}`), ['2031-01-01..2031-12-31:B']);
    assert.deepEqual(merge.replaced.map((one) => one.id).sort(), ['A31', 'A31b']);
    assert.ok(merge.stays.includes(A32) && merge.stays.includes(A32b));
    assert.equal(sameDraft(merge.stays, merge.stays, 'A', 2031), true);
    assert.equal(sameDraft(all, merge.stays, 'A', 2032), true);
  });

  test('the words name the year: the buttons, the confirm lines, the windows, the done lines, the approval line', () => {
    assert.equal(withYear("אישור טיוטה א'", 2027), "אישור טיוטה א' – 2027");
    assert.equal(withYear('איפוס'), 'איפוס');
    assert.equal(approvalLine('A', 2027), "המנהל אישר את טיוטה א' לשנת 2027 כתוכנית מאושרת");
    assert.equal(approvalLine('A'), "המנהל אישר את טיוטה א' כתוכנית מאושרת");
    assert.equal(planCopyLabel('approve', 'A', 2027), "לפני אישור טיוטה א' – 2027");
    assert.equal(planCopyLabel('reset', 'B', 2027), "לפני איפוס טיוטה ב' – 2027");
    assert.equal(draftAskText('reset', 'A', all, 2031), "לרוקן את טיוטה א' בשנת 2031? 2 השיבוצים שלה ב־2031 יימחקו מהטיוטה. השנים האחרות והתוכנית המאושרת לא משתנות.");
    assert.equal(draftAskText('copy', 'A', all, 2033), "להחליף את טיוטה א' בשנת 2033 בעותק של התוכנית המאושרת לשנה הזו? השנים האחרות לא משתנות.");
    assert.equal(draftAskText('copy', 'A', [A31], 2031), "להחליף את טיוטה א' בשנת 2031 בעותק של התוכנית המאושרת לשנה הזו? השיבוץ האחד שלה ב־2031 יימחק. השנים האחרות לא משתנות.");
    assert.equal(draftDoneText('approve', 'A', true, 2027), "טיוטה א' לשנת 2027 אושרה. התוכנית המאושרת והלוח החודשי עודכנו לפיה.");
    assert.equal(draftDoneText('reset', 'B', true, 2027), "טיוטה ב' רוקנה בשנת 2027.");
    assert.equal(draftDoneText('approve', 'A', false, 2027), "טיוטה א' זהה לתוכנית המאושרת בשנת 2027 – לא היה מה לאשר.");
    assert.equal(approveNotes('A', 2027)[0], "התוכנית המאושרת לשנת 2027 תהיה זהה לטיוטה א' בשנה הזו, והלוח החודשי והשבועי יתעדכנו לפיה.");
    assert.equal(approveNotes('A', 2027)[2], 'השנים האחרות בתוכנית המאושרת, והטיוטות האחרות, לא משתנות.');
    const merge = { stays: [], added: [stay({})], replaced: [], skipped: [] };
    const words = mergeWindowText(merge, 'B', 'A', 'T1', false, true, 2027);
    assert.equal(words.title, "שילוב מטיוטה ב' – 2027");
    assert.equal(words.button, 'שילוב שיבוץ אחד – 2027');
    assert.equal(words.what, "נלקחים מטיוטה ב' רק השיבוצים של T1 והמסגרות שמתחתיה ב־2027. שאר טיוטה א' לא משתנה.");
    assert.equal(mergeDoneText('B', 'A', { changed: true, added: 2 }, 2027), "שולבו 2 שיבוצים מטיוטה ב' ב־2027.");
  });

  test('the screen: the draft row\'s buttons and windows name the year, and every whole-draft action sends it', () => {
    const graph = flat(readComponent('OccupancyGraph.tsx'));
    assert.match(graph, /\{withYear\('העתק מהמאושרת', year\)\}/);
    assert.match(graph, /\{withYear\('איפוס', year\)\}/);
    assert.match(graph, /\{withYear\(`אישור \$\{planName\(plan\)\}`, year\)\}/);
    assert.match(graph, /\{withYear\(plan === 'A' \? 'שילוב' : 'העתקה', year\)\}:/);
    assert.match(graph, /\{withYear\(ask === 'reset' \? 'איפוס' : 'העתקה', year\)\}/);
    assert.match(graph, /const name = withYear\(planName\(draft\), year\);/);
    assert.match(graph, /approveDraftPlan\(draft, planMarks\(stays, \[draft, APPROVED\]\), year\)/);
    assert.match(graph, /resetDraftPlan\(draft, planMarks\(stays, \[draft\]\), year\)/);
    assert.match(graph, /copyIntoDraft\(draft, APPROVED, planMarks\(stays, \[draft, APPROVED\]\), year\)/);
    assert.match(graph, /copyIntoDraft\(draft, from, planMarks\(stays, \[draft, from\]\), year\)/);
    // The gaps, the compare, the empty check, "איפוס" greyed out, the stamp - of the year on screen.
    assert.match(graph, /const gapsOf = useMemo\(\(\) => holes\(stays, plan, year\), \[stays, plan, year\]\);/);
    assert.match(graph, /compareToApproved\(stays, plan, year\)/);
    assert.match(graph, /approveBlock\(stays, plan, year\)/);
    assert.match(graph, /disabled=\{busy \|\| !yearStays\.length\}/);
    assert.match(graph, /planUpdated\(stays, option, Date\.now\(\), year\)/);
    // Another year on screen closes a confirm line or window of the year before.
    assert.match(graph, /useEffect\(\(\) => \{ setAsk\(null\); setApproveOpen\(false\); setMergeOpen\(null\); setPlanError\(null\); \}, \[year\]\);/);
  });
});

describe('"תעסוקה" years: the one-time split of stays that cross the year (pure, SharePoint version)', () => {
  test('every plan; the first part keeps its id, the others get one per year; the draft copies keep their link per year; made again, nothing', () => {
    const X = stay({ id: 'X', plan: 'approved', start: '2031-12-25', end: '2032-01-05', version: 3 });
    const D = stay({ id: 'D', plan: 'B', originId: 'X', start: '2031-12-25', end: '2032-01-05', copiedFrom: undefined });
    // A draft stay edited into 2032 only, still linked to X: linked to X's 2032 part.
    const E = stay({ id: 'E', plan: 'C', originId: 'X', start: '2032-01-01', end: '2032-01-05' });
    // Three years long; a copy from draft C into B keeps its mark on every part.
    const L = stay({ id: 'L', plan: 'B', spaceId: 'south', start: '2031-11-01', end: '2033-02-01', copiedFrom: 'C', copiedAt: '2030-11-01T00:00:00.000Z', unitName: 'גדוד שנמחק' });
    const inside = stay({ id: 'IN', plan: 'A', start: '2031-03-01', end: '2031-03-31' });
    const idFor = idsOnce(() => `N${(seq += 1)}`);
    const { stays: out, split } = splitCrossingStays([X, D, E, L, inside], idFor, stamp);
    assert.equal(split, 3);
    const byId = new Map(out.map((one) => [one.id, one]));
    assert.deepEqual([byId.get('X')!.start, byId.get('X')!.end, byId.get('X')!.version, byId.get('X')!.updatedAt], ['2031-12-25', '2031-12-31', 4, stamp.now]);
    const x2 = out.find((one) => one.plan === 'approved' && one.start === '2032-01-01')!;
    assert.deepEqual([x2.id, x2.end, x2.version, x2.originId], [idFor('X|2032'), '2032-01-05', 1, undefined]);
    const d2 = out.find((one) => one.plan === 'B' && one.spaceId === 'north' && one.start === '2032-01-01')!;
    assert.deepEqual([byId.get('D')!.end, byId.get('D')!.originId, d2.originId], ['2031-12-31', 'X', x2.id]);
    assert.equal(byId.get('E')!.originId, x2.id);
    const parts = out.filter((one) => one.spaceId === 'south').sort((a, b) => a.start.localeCompare(b.start));
    assert.deepEqual(parts.map((one) => `${one.start}..${one.end}`), ['2031-11-01..2031-12-31', '2032-01-01..2032-12-31', '2033-01-01..2033-02-01']);
    assert.ok(parts.every((one) => one.copiedFrom === 'C' && one.copiedAt === L.copiedAt && one.unitName === 'גדוד שנמחק' && one.plan === 'B'));
    assert.equal(byId.get('IN'), inside);
    assert.ok(!out.some(crossesYear));
    // The compare of each year still matches the copy to its approved part.
    assert.deepEqual(compareToApproved(out, 'B', 2032), { added: [parts[1]], changed: [], removed: [] });
    // Made again (a save cut short): nothing to split, nothing changed.
    const again = splitCrossingStays(out, idFor, stamp);
    assert.deepEqual([again.split, again.changed], [0, false]);
    assert.deepEqual(again.stays, out);
    // A stay with broken days is left as it is.
    const broken = stay({ start: '', end: '2032-01-01' });
    assert.deepEqual(splitCrossingStays([broken], idFor, stamp).stays, [broken]);
  });
});

// ---------- the site ----------

const sampleStay = (fields: Partial<Stay>): Stay => ({
  id: `ST-${Math.random().toString(36).slice(2)}`, plan: 'approved', spaceId: '', unitId: '', start: '2098-01-01', end: '2098-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('"תעסוקה" years on the site (SharePoint version)', () => {
  let site: Site;
  let adminApi: Api;
  /** The editor of T1, which owns draft B. */
  let owner: Api;
  /** The editor of a מסגרת beneath T1 (above nothing schedulable but one). */
  let below: Api;
  /** The editor of T2: another branch. */
  let other: Api;
  let guest: Api;
  let database: Database;
  let north: any;
  let S1: any;
  let S1a: any;
  const stays = async (): Promise<Stay[]> => adminApi.reopen()('GET', '/api/stays');
  const setStays = (list: Stay[]) => database.mutate((draft) => {
    draft.stays = list;
  });
  const lines = async (api: Api) => (await api.reopen()('GET', '/api/changes')).filter((change: Change) => change.action === DRAFT_APPROVED);

  before(async () => {
    site = await folderSite();
    adminApi = site.admin;
    const T1 = await adminApi('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
    S1 = await adminApi('POST', '/api/units', { name: 'גדוד 11', parentId: T1.id });
    S1a = await adminApi('POST', '/api/units', { name: 'פלוגה א', parentId: S1.id });
    const T2 = await adminApi('POST', '/api/units', { name: 'חטיבה 8', parentId: '' });
    for (const id of [S1.id, S1a.id]) await adminApi('PUT', `/api/units/${id}/schedulable`, { schedulable: true });
    await adminApi('PUT', '/api/occupancy/owners', { B: T1.id });
    north = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: T1.id });
    for (const [username, unitId] of [['top1', T1.id], ['mid1', S1.id], ['top2', T2.id]]) {
      await adminApi('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId });
    }
    owner = site.visitor();
    await owner.login('top1');
    below = site.visitor();
    await below.login('mid1');
    other = site.visitor();
    await other.login('top2');
    guest = site.visitor();
    database = new Database(new FolderStorage(site.folderUrl!));
  });
  after(() => site.close());

  test('the split: an administrator only (an editor above, beneath, in another branch, a visitor - refused); every plan; one line; asked again, nothing', async () => {
    await setStays([
      sampleStay({ id: 'X', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2098-12-25', end: '2099-01-05' }),
      sampleStay({ id: 'D', plan: 'B', originId: 'X', spaceId: north.id, unitId: S1.id, start: '2098-12-25', end: '2099-01-05' }),
      sampleStay({ id: 'K', plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2098-03-01', end: '2098-03-31' }),
    ]);
    for (const [api, status] of [[owner, 403], [below, 403], [other, 403], [guest, 401]] as const) {
      await assert.rejects(api.reopen()('POST', '/api/occupancy/split-years'), refused(status));
    }
    assert.equal((await stays()).length, 3);
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/split-years'), { split: 2 });
    const after = await stays();
    assert.equal(after.length, 5);
    assert.ok(!after.some(crossesYear));
    assert.deepEqual(days(ofPlan(after, 'approved')), [`${S1.id}:2098-12-25..2098-12-31`, `${S1.id}:2099-01-01..2099-01-05`]);
    assert.deepEqual(days(ofPlan(after, 'B')), [`${S1.id}:2098-12-25..2098-12-31`, `${S1.id}:2099-01-01..2099-01-05`]);
    const split = await lines(owner);
    assert.deepEqual(split.map((line: Change) => [line.title, line.user]), [[SPLIT_LINE, 'admin']]);
    assert.ok((await adminApi.reopen()('GET', '/api/backups')).some((backup: any) => backup.label === SPLIT_COPY_LABEL));
    // Asked again: nothing to split, no second line.
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/split-years'), { split: 0 });
    assert.equal((await stays()).length, 5);
    assert.equal((await lines(adminApi)).length, 1);
  });

  test('a stay may not be saved across 31.12 - for the administrator and the owner\'s editor; 31.12 is fine', async () => {
    await setStays([]);
    const body = { plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2098-12-01', end: '2099-01-10' };
    for (const api of [adminApi, owner]) {
      await assert.rejects(api.reopen()('POST', '/api/stays', body), refused(400, /^שיבוץ לא יכול לחצות את סוף השנה – אפשר עד 31\.12\.2098\./));
    }
    const made = await owner.reopen()('POST', '/api/stays', { ...body, end: '2098-12-31' });
    await assert.rejects(adminApi.reopen()('PUT', `/api/stays/${made.id}`, { end: '2099-01-02', version: 1 }), refused(400));
    assert.deepEqual((await stays()).map((one) => one.end), ['2098-12-31']);
  });

  test('approving 2098 leaves 2099 of the approved plan untouched, with 2099 of draft A unfinished; the line names the year', async () => {
    const P99 = sampleStay({ id: 'P99', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-12-31' });
    await setStays([
      sampleStay({ id: 'P98', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2098-01-01', end: '2098-12-31' }),
      P99,
      sampleStay({ id: 'A98a', plan: 'A', originId: 'P98', spaceId: north.id, unitId: S1.id, start: '2098-01-01', end: '2098-06-30' }),
      sampleStay({ id: 'A98b', plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2098-07-01', end: '2098-12-31' }),
      // 2099 of draft A: a gap (unfinished).
      sampleStay({ id: 'A99a', plan: 'A', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'A99b', plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2099-03-01', end: '2099-03-31' }),
    ]);
    const before = await lines(adminApi);
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2099 }), refused(409, /רווחים/));
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2097 }), refused(409, /^אין בטיוטה שיבוצים ב־2097/));
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 'שנה' }), refused(400));
    await assert.rejects(owner.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2098 }), refused(403));
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2098 }), { changed: true });
    const after = await stays();
    const approved = ofPlan(after, 'approved');
    assert.deepEqual(days(approved), [`${S1.id}:2098-01-01..2098-06-30`, `${S1a.id}:2098-07-01..2098-12-31`, `${S1.id}:2099-01-01..2099-12-31`].sort());
    assert.deepEqual(approved.find((one) => one.id === 'P99'), P99);
    assert.equal(ofPlan(after, 'A').length, 4);
    const added = (await lines(adminApi)).filter((line: Change) => !before.some((earlier: Change) => earlier.eventId === line.eventId));
    assert.deepEqual(added.map((line: Change) => line.title), ["המנהל אישר את טיוטה א' לשנת 2098 כתוכנית מאושרת"]);
    // The same year again: nothing.
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { year: 2098 }), { changed: false });
  });

  test('"איפוס", "העתק מהמאושרת" and "העתקה" of the year only - by the owner\'s editor and the administrator; another branch refused', async () => {
    await setStays([
      sampleStay({ id: 'P98', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2098-01-01', end: '2098-12-31' }),
      sampleStay({ id: 'P99', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-12-31' }),
      sampleStay({ id: 'B98', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2098-02-01', end: '2098-02-28' }),
      sampleStay({ id: 'B99', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2099-02-01', end: '2099-02-28' }),
      sampleStay({ id: 'A99', plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2099-05-01', end: '2099-05-31' }),
    ]);
    await assert.rejects(other.reopen()('POST', '/api/occupancy/plans/B/reset', { year: 2098 }), refused(403));
    await owner.reopen()('POST', '/api/occupancy/plans/B/reset', { year: 2098 });
    assert.deepEqual(ofPlan(await stays(), 'B').map((one) => one.id), ['B99']);
    assert.deepEqual(await owner.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved', year: 2098 }), { changed: true });
    assert.deepEqual(days(ofPlan(await stays(), 'B')), [`${S1.id}:2098-01-01..2098-12-31`, `${S1a.id}:2099-02-01..2099-02-28`].sort());
    // "שילוב" of draft B's part of 2098 into A: A's 2099 stays as it is.
    const merged = await adminApi.reopen()('POST', '/api/occupancy/plans/A/copy', { from: 'B', year: 2098 });
    assert.deepEqual([merged.changed, merged.added], [true, 1]);
    assert.deepEqual(days(ofPlan(await stays(), 'A')), [`${S1.id}:2098-01-01..2098-12-31`, `${S1a.id}:2099-05-01..2099-05-31`].sort());
    const labels = (await adminApi.reopen()('GET', '/api/backups')).map((backup: any) => backup.label);
    assert.ok(labels.includes("לפני איפוס טיוטה ב' – 2098") && labels.includes("לפני העתקה אל טיוטה א' – 2098"));
  });

  test('the graph asks for the split for an administrator only, once, and loads again after it', () => {
    const graph = flat(readComponent('OccupancyGraph.tsx'));
    assert.match(graph, /if \(!admin \|\| splitAsked\.current \|\| !stays\.some\(crossesYear\)\) return; splitAsked\.current = true; splitYearStays\(\)\.then\(/);
    assert.match(graph, /\(\{ split \}\) => \{ if \(!split\) return; setReloadKey\(\(key\) => key \+ 1\); onChanged\?\.\(\); \}/);
  });
});

describe('"תעסוקה" years: a save cut short and made again (SharePoint version)', () => {
  test('the split and a per-year approval, each made again after a missed read-back: no stay doubled, one line each', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'test-password-1' });
      const unitA = await adminApi('POST', '/api/units', { name: 'א', parentId: 'U-ROOT' });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT' });
      const database = new Database(new FolderStorage(lib.folderUrl));
      await database.mutate((draft) => {
        draft.stays = [
          sampleStay({ id: 'X', plan: 'approved', spaceId: space.id, unitId: unitA.id, start: '2098-12-01', end: '2099-01-31' }),
          sampleStay({ id: 'D', plan: 'A', originId: 'X', spaceId: space.id, unitId: unitA.id, start: '2098-12-01', end: '2099-01-31' }),
        ];
      });
      const linesOf = async () => (await adminApi('GET', '/api/changes')).filter((change: Change) => change.action === DRAFT_APPROVED);
      // The stays file read back missed, then the change log's file.
      const spacesOnly = { file: (name: string) => name === SPACES_FILE };
      assert.deepEqual(await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/split-years'), spacesOnly), { split: 2 });
      let after: Stay[] = await adminApi('GET', '/api/stays');
      assert.equal(after.length, 4);
      assert.deepEqual((await linesOf()).map((line: Change) => line.title), [SPLIT_LINE]);
      // Approving 2099 (draft A's part is the same as the approved one: change it first), made again.
      const d2 = after.find((one) => one.plan === 'A' && one.start === '2099-01-01')!;
      await adminApi('PUT', `/api/stays/${d2.id}`, { end: '2099-02-28', version: d2.version });
      after = await adminApi('GET', '/api/stays');
      const eventsFile = { file: (name: string) => name.startsWith('calendar-events-') };
      assert.deepEqual(await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/A/approve', { year: 2099, seen: planMarks(after, ['A', 'approved']) }), eventsFile), { changed: true });
      const last: Stay[] = await adminApi('GET', '/api/stays');
      assert.deepEqual(days(ofPlan(last, 'approved')), [`${unitA.id}:2098-12-01..2098-12-31`, `${unitA.id}:2099-01-01..2099-02-28`]);
      assert.equal(last.length, 4);
      assert.deepEqual((await linesOf()).map((line: Change) => line.title).sort(), [SPLIT_LINE, "המנהל אישר את טיוטה א' לשנת 2099 כתוכנית מאושרת"].sort());
      // The split asked again: nothing.
      assert.deepEqual(await adminApi('POST', '/api/occupancy/split-years'), { split: 0 });
      assert.equal((await linesOf()).length, 2);
    } finally {
      await lib.close();
    }
  });
});
