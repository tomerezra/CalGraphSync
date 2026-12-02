// SharePoint version only, "תעסוקה" package 4 (the draft tools): who gets which button of the draft
// row, in every direction; the compare view and the approve window drawn from the screen's data;
// the confirm lines and their counts; the marks that refuse an action on a plan changed meanwhile;
// the "updated" stamp after approve, "איפוס" and copy - and the site's whole-plan routes: who may,
// in every direction; approval blocked by gaps; the one line in "שינויים אחרונים", as shown; a
// stale action refused; and actions made again after a missed read-back, sent with their marks.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import {
  approveBlock, approveNotes, changeItems, changeItemText, compareSummary, compareView, draftAskText, draftDoneText, draftTools, holeKey, holesText, planUpdated,
} from '../client/src/occupancyGraph.ts';
import {
  approveDraft, compareToApproved, copyPlan, DRAFT_APPROVED, EMPTY_DRAFT_APPROVAL, sameAsApproved, sameAsCopy, holes, idsOnce, PLAN_CHANGED_MEANWHILE, planChangedProblem, planMark, planMarks,
  resetDraft,
} from '../client/src/occupancyRules.ts';
import { changeLook, PLAN_APPROVAL_VERB } from '../client/src/changeLook.ts';
import { Database } from '../client/src/files/database.ts';
import { SPACES_FILE } from '../client/src/files/dataModel.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import { ADMIN, type Change, type Stay, type Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';

// ---------- fixtures of the pure helpers ----------

const unit = (id: string, parentId = '', extra: Partial<Unit> = {}): Unit =>
  ({ id, name: id, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true, ...extra });
/** Two branches: T1 > A > A1, and T2 > B. B is owned by T1, C by T2. */
const UNITS: Unit[] = [unit('T1'), unit('A', 'T1'), unit('A1', 'A'), unit('T2'), unit('B', 'T2')];
const SETTINGS = { draftOwners: { B: 'T1', C: 'T2' } };
const admin = { role: ADMIN, unitId: '' };
const editorOf = (unitId: string) => ({ role: EDITOR, unitId });
let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'B', spaceId: 'north', unitId: 'A1', start: '2031-01-01', end: '2031-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const NONE = { compare: false, reset: false, copyApproved: false, copyFrom: [], approve: false };

describe('"תעסוקה" draft tools: buttons, compare, confirm lines, approve window (pure, SharePoint version)', () => {
  test('the draft row\'s buttons, in every direction', () => {
    // The administrator: everything; into A "שילוב" from B and C, into B and C "העתקה" from the other; approving in A only.
    assert.deepEqual(draftTools(admin, UNITS, SETTINGS, 'A'), { compare: true, reset: true, copyApproved: true, copyFrom: ['B', 'C'], approve: true });
    assert.deepEqual(draftTools(admin, UNITS, SETTINGS, 'B'), { compare: true, reset: true, copyApproved: true, copyFrom: ['C'], approve: false });
    assert.deepEqual(draftTools(admin, UNITS, SETTINGS, 'C'), { compare: true, reset: true, copyApproved: true, copyFrom: ['B'], approve: false });
    // An editor of the owner (T1 owns B), with מסגרות beneath: "איפוס", "העתק מהמאושרת" and "העתקה: מטיוטה ג'", never approve.
    for (const editor of [editorOf('T1'), editorOf('A')]) {
      assert.deepEqual(draftTools(editor, UNITS, SETTINGS, 'B'), { compare: true, reset: true, copyApproved: true, copyFrom: ['C'], approve: false });
    }
    // The editor of T2 (owner of C), in C: "העתקה: מטיוטה ב'".
    assert.deepEqual(draftTools(editorOf('T2'), UNITS, SETTINGS, 'C'), { compare: true, reset: true, copyApproved: true, copyFrom: ['B'], approve: false });
    // Draft A (the administrator's), another branch's draft, an editor with nothing beneath: compare only.
    const compareOnly = { ...NONE, compare: true };
    assert.deepEqual(draftTools(editorOf('T1'), UNITS, SETTINGS, 'A'), compareOnly);
    assert.deepEqual(draftTools(editorOf('T1'), UNITS, SETTINGS, 'C'), compareOnly);
    assert.deepEqual(draftTools(editorOf('T2'), UNITS, SETTINGS, 'B'), compareOnly);
    assert.deepEqual(draftTools(editorOf('A1'), UNITS, SETTINGS, 'B'), compareOnly);
    // A visitor, and the approved plan: none.
    assert.deepEqual(draftTools(null, UNITS, SETTINGS, 'B'), NONE);
    assert.deepEqual(draftTools(admin, UNITS, SETTINGS, 'approved'), NONE);
    // A draft whose owner is gone is the administrator's only.
    assert.deepEqual(draftTools(editorOf('T1'), UNITS, {}, 'B'), compareOnly);
  });

  test('the compare view: new framed green, changed orange with its approved place, dropped ones "נמחק"; the summary line', () => {
    const p1 = stay({ id: 'P1', plan: 'approved', start: '2031-01-01', end: '2031-01-31' });
    const p2 = stay({ id: 'P2', plan: 'approved', spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-01-31' });
    const p3 = stay({ id: 'P3', plan: 'approved', spaceId: 'east', start: '2031-03-01', end: '2031-03-31' });
    const draft = [
      stay({ id: 'D1', originId: 'P1', start: '2031-01-01', end: '2031-01-31' }), // the same
      stay({ id: 'D2', originId: 'P2', spaceId: 'north', unitId: 'B', start: '2031-02-01', end: '2031-02-28' }), // moved
      stay({ id: 'D3', start: '2031-04-01', end: '2031-04-30' }), // new
    ];
    const comparison = compareToApproved([p1, p2, p3, ...draft], 'B');
    const view = compareView(comparison);
    assert.deepEqual([...view.marks].sort(), [['D2', 'chg'], ['D3', 'add']]);
    assert.deepEqual(view.ghosts.map((ghost) => [ghost.kind, ghost.stay.id, ghost.stay.spaceId]), [['was', 'P2', 'south'], ['del', 'P3', 'east']]);
    assert.equal(compareSummary(comparison), '3 שינויים: אחד חדש, אחד שונה, אחד נמחק');
    assert.equal(compareSummary({ added: [p1, p2], changed: [], removed: [] }), '2 שינויים: 2 חדשים');
    assert.equal(compareSummary({ added: [], changed: [{ before: p1, after: p1 }, { before: p2, after: p2 }], removed: [p3, p3] }), '4 שינויים: 2 שונו, 2 נמחקו');
    assert.equal(compareSummary({ added: [], changed: [], removed: [p3] }), 'שינוי אחד: אחד נמחק');
    assert.equal(compareSummary(compareToApproved([p1, draft[0]], 'B')), 'אין הבדלים מהמאושרת.');
    // A copy of the approved plan compares as the same; draft A copied from B keeps the links.
    const idFor = idsOnce(() => `N${(seq += 1)}`);
    const copied = copyPlan([p1, p2], 'approved', 'C', idFor, { now: 'T', by: 'admin' });
    assert.equal(compareSummary(compareToApproved(copied, 'C')), 'אין הבדלים מהמאושרת.');
    const intoA = copyPlan([p1, p2, p3, ...draft], 'B', 'A', idFor, { now: 'T', by: 'admin' });
    assert.equal(compareSummary(compareToApproved(intoA, 'A')), '3 שינויים: אחד חדש, אחד שונה, אחד נמחק');
  });

  test('the approve window: the list of changes, what approving does, and the gaps that block it', () => {
    const p2 = stay({ id: 'P2', plan: 'approved', spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-01-31' });
    const p3 = stay({ id: 'P3', plan: 'approved', spaceId: 'east', start: '2031-03-01', end: '2031-03-31' });
    const list = [p2, p3, stay({ id: 'D2', originId: 'P2', spaceId: 'north', unitId: 'B', start: '2031-02-01', end: '2031-02-28' }), stay({ id: 'D3', start: '2031-04-01', end: '2031-04-30' })];
    const names: Record<string, string> = { north: 'צפון', south: 'דרום', east: "שטח א'" };
    const items = changeItems(compareToApproved(list, 'B'), (one) => `גדוד ${one.unitId}`, (id) => names[id]);
    assert.deepEqual(items.map((item) => item.ranges), [
      ['01/04/2031 – 30/04/2031'], ['01/01/2031 – 31/01/2031', '01/02/2031 – 28/02/2031'], ['01/03/2031 – 31/03/2031'],
    ]);
    assert.deepEqual(items.map((item) => ({ kind: item.kind, text: changeItemText(item) })), [
      { kind: 'add', text: "גדוד A1 ב'צפון' · 01/04/2031 – 30/04/2031" },
      { kind: 'chg', text: 'גדוד B: דרום ← צפון, 01/01/2031 – 31/01/2031 ← 01/02/2031 – 28/02/2031' },
      { kind: 'del', text: 'גדוד A1 ב"שטח א\'" · 01/03/2031 – 31/03/2031' },
    ]);
    assert.deepEqual(approveNotes('B'), [
      "התוכנית המאושרת תהיה זהה לטיוטה ב', והלוח החודשי והשבועי יתעדכנו לפיה.",
      'היא לקריאה בלבד, כמו תמיד: שינויים עושים בטיוטה.',
      'הטיוטות האחרות לא משתנות.',
    ]);
    // Gaps: each listed with its space and days; one or many.
    const gapped = [
      stay({ spaceId: 'north', start: '2031-01-01', end: '2031-01-31' }), stay({ spaceId: 'north', start: '2031-03-01', end: '2031-03-31' }),
      stay({ spaceId: 'south', unitId: 'B', start: '2031-01-01', end: '2031-01-10' }), stay({ spaceId: 'south', unitId: 'B', start: '2031-01-12', end: '2031-01-20' }),
    ];
    const found = holes(gapped, 'B');
    const words = holesText(found, (id) => names[id]);
    assert.equal(words.intro, 'יש בטיוטה 2 חורים בין שיבוצים. ממלאים אותם ב"+" (או בגרירת קצה), ואז מאשרים.');
    assert.deepEqual(words.lines.map((line) => `${line.lead} ${line.range}`), ["אי אפשר לאשר: ב'צפון' חסר 01/02/2031 – 28/02/2031", "אי אפשר לאשר: ב'דרום' חסר 11/01/2031"]);
    assert.equal(holesText(found.slice(0, 1), (id) => names[id]).intro, 'יש בטיוטה חור בין שיבוצים. ממלאים אותו ב"+" (או בגרירת קצה), ואז מאשרים.');
    assert.deepEqual(found.map(holeKey), ['north:2031-02-01', 'south:2031-01-11']);
    assert.throws(() => approveDraft(gapped, 'B', idsOnce(() => 'X'), { now: 'T', by: 'admin' }), /יש בה רווחים/);
  });

  test('the confirm lines count the stays removed or replaced; what is said once done', () => {
    const of = (plan: Stay['plan'], count: number) => Array.from({ length: count }, () => stay({ plan }));
    assert.equal(draftAskText('reset', 'B', of('B', 3)), "לרוקן את טיוטה ב'? 3 השיבוצים שבה יימחקו מהטיוטה. התוכנית המאושרת לא משתנה.");
    assert.equal(draftAskText('reset', 'B', [...of('B', 1), ...of('C', 4)]), "לרוקן את טיוטה ב'? השיבוץ האחד שבה יימחק מהטיוטה. התוכנית המאושרת לא משתנה.");
    assert.equal(draftAskText('copy', 'C', of('C', 2)), "להחליף את טיוטה ג' בעותק של התוכנית המאושרת? 2 השיבוצים שבה יימחקו.");
    assert.equal(draftAskText('copy', 'C', of('C', 1)), "להחליף את טיוטה ג' בעותק של התוכנית המאושרת? השיבוץ האחד שבה יימחק.");
    assert.equal(draftAskText('copy', 'C', of('approved', 5)), "להחליף את טיוטה ג' בעותק של התוכנית המאושרת?");
    // A copy from another draft has a window of its own (see occupancy-edit-merge.test.ts), not a confirm line.
    assert.deepEqual(['approve', 'reset', 'copy'].map((action: any) => draftDoneText(action, 'A')), [
      "טיוטה א' אושרה. התוכנית המאושרת והלוח החודשי עודכנו לפיה.",
      "טיוטה א' רוקנה.",
      "טיוטה א' הוחלפה בעותק של התוכנית המאושרת.",
    ]);
    // Nothing done by the site.
    assert.deepEqual(['approve', 'copy'].map((action: any) => draftDoneText(action, 'B', false)), [
      "טיוטה ב' זהה לתוכנית המאושרת – לא היה מה לאשר.",
      "טיוטה ב' כבר זהה לתוכנית המאושרת – לא היה מה להעתיק.",
    ]);
  });

  test('an empty draft is not approved: "אישור טיוטה" greyed out with the reason, and the rule refuses it', () => {
    const p1 = stay({ id: 'P1', plan: 'approved' });
    assert.equal(EMPTY_DRAFT_APPROVAL, 'הטיוטה ריקה – אין מה לאשר');
    assert.equal(approveBlock([p1], 'B'), EMPTY_DRAFT_APPROVAL);
    assert.equal(approveBlock([], 'A'), EMPTY_DRAFT_APPROVAL);
    // Another draft's stays do not count; a draft with stays (gaps too) is not greyed out; the approved plan has no button.
    assert.equal(approveBlock([p1, stay({ plan: 'C' })], 'B'), EMPTY_DRAFT_APPROVAL);
    assert.equal(approveBlock([p1, stay({ plan: 'B' }), stay({ plan: 'B', start: '2031-05-01', end: '2031-05-31' })], 'B'), '');
    assert.equal(approveBlock([], 'approved'), '');
    assert.throws(() => approveDraft([p1], 'B', idsOnce(() => 'X'), { now: 'T', by: 'admin' }), { message: EMPTY_DRAFT_APPROVAL, status: 409 } as any);
    assert.throws(() => approveDraft([], 'B', idsOnce(() => 'X'), { now: 'T', by: 'admin' }), { message: EMPTY_DRAFT_APPROVAL });
  });

  test('approving or copying that would change nothing: a draft the same as the approved plan, or already a copy of its source', () => {
    const p1 = stay({ id: 'P1', plan: 'approved' });
    const p2 = stay({ id: 'P2', plan: 'approved', start: '2031-02-01', end: '2031-02-28' });
    const copy = [stay({ originId: 'P1' }), stay({ originId: 'P2', start: '2031-02-01', end: '2031-02-28' })];
    assert.equal(sameAsApproved([p1, p2, ...copy], 'B'), true);
    assert.equal(sameAsApproved([], 'B'), true);
    assert.equal(sameAsApproved([p1, p2, copy[0]], 'B'), false);
    assert.equal(sameAsApproved([p1, p2, copy[0], { ...copy[1], end: '2031-02-27' }], 'B'), false);
    // The same days but not linked to the approved stay: a new one and a dropped one.
    assert.equal(sameAsApproved([p1, p2, copy[0], { ...copy[1], originId: undefined }], 'B'), false);
    assert.equal(sameAsCopy([p1, p2, ...copy], 'approved', 'B'), true);
    assert.equal(sameAsCopy([], 'approved', 'C'), true);
    assert.equal(sameAsCopy([p1, p2, copy[0]], 'approved', 'B'), false);
    assert.equal(sameAsCopy([p1, p2], 'approved', 'B'), false);
    // Draft A from B: the copies keep B's links to the approved plan.
    const intoA = copy.map((one) => ({ ...one, id: `A-${one.id}`, plan: 'A' as const }));
    assert.equal(sameAsCopy([...copy, ...intoA], 'B', 'A'), true);
    assert.equal(sameAsCopy([...copy, intoA[0]], 'B', 'A'), false);
  });

  test('a plan\'s mark changes with any change of its stays, and a whole-plan action on a stale mark is refused', () => {
    const list = [stay({ id: 'M1', plan: 'B' }), stay({ id: 'M2', plan: 'B', start: '2031-02-01', end: '2031-02-28' }), stay({ id: 'M3', plan: 'approved' })];
    const mark = planMark(list, 'B');
    // The same stays in another order: the same mark; another plan's change does not count.
    assert.equal(planMark([...list].reverse(), 'B'), mark);
    assert.equal(planMark([...list, stay({ plan: 'C' })], 'B'), mark);
    for (const changed of [
      list.map((one) => (one.id === 'M1' ? { ...one, version: 2 } : one)),
      list.map((one) => (one.id === 'M1' ? { ...one, end: '2031-01-30' } : one)),
      list.map((one) => (one.id === 'M1' ? { ...one, spaceId: 'south' } : one)),
      list.filter((one) => one.id !== 'M2'),
      [...list, stay({ plan: 'B', start: '2031-03-01', end: '2031-03-31' })],
    ]) assert.notEqual(planMark(changed, 'B'), mark);
    const seen = planMarks(list, ['B', 'approved']);
    assert.equal(planChangedProblem(list, seen, ['B', 'approved']), '');
    const later = list.map((one) => (one.id === 'M3' ? { ...one, version: 2 } : one));
    assert.equal(planChangedProblem(later, seen, ['B', 'approved']), PLAN_CHANGED_MEANWHILE('approved'));
    assert.equal(PLAN_CHANGED_MEANWHILE('approved'), 'התוכנית המאושרת עודכנה בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.');
    assert.equal(PLAN_CHANGED_MEANWHILE('B'), "טיוטה ב' עודכנה בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.");
    // No mark sent, or none for a plan: not checked.
    assert.equal(planChangedProblem(later, undefined, ['B', 'approved']), '');
    assert.equal(planChangedProblem(later, { B: seen.B }, ['B', 'approved']), '');
  });

  test('the "updated" stamp of a draft after approve, "איפוס" and copy', () => {
    const now = new Date('2031-05-05T07:42:00.000Z');
    const list = [
      stay({ id: 'P1', plan: 'approved', updatedAt: '2031-05-01T08:00:00.000Z' }),
      stay({ id: 'B1', plan: 'B', originId: 'P1', end: '2031-02-15', updatedAt: '2031-05-03T08:00:00.000Z' }),
    ];
    assert.equal(planUpdated(list, 'B', now), 'עודכנה 03.05');
    // Copied: every copy is stamped with the copy's time.
    const copied = copyPlan(list, 'approved', 'C', idsOnce(() => 'C1'), { now: now.toISOString(), by: 'admin' });
    assert.equal(planUpdated(copied, 'C', now), 'עודכנה היום 10:42');
    // Approved: the draft itself is not changed, so its stamp stays.
    const approved = approveDraft(list, 'B', idsOnce(() => 'X'), { now: now.toISOString(), by: 'admin' });
    assert.equal(planUpdated(approved, 'B', now), 'עודכנה 03.05');
    // "איפוס": empty.
    assert.equal(planUpdated(resetDraft(list, 'B'), 'B', now), 'ריקה');
  });

  test('"שינויים אחרונים": a draft\'s approval shows as "תעסוקה", with no מסגרת, no dates, and not struck through', () => {
    const line = {
      time: '2031-05-05T07:42:00.000Z', user: 'admin', userName: 'מנהל', action: DRAFT_APPROVED, eventId: 'OCC-1', title: "המנהל אישר את טיוטה ב' כתוכנית מאושרת",
      unitId: '', layerId: '', startDate: '2031-05-05', endDate: '2031-05-05', changed: [], previousDates: null, exists: false,
    } as Change;
    assert.deepEqual(changeLook(line, new Map(), new Map()), { verb: PLAN_APPROVAL_VERB, verbClass: 'verb-occupancy', gone: false, meta: '' });
    assert.equal(PLAN_APPROVAL_VERB, 'תעסוקה');
    // An event's line is as before.
    const units = new Map([['U1', unit('U1')]]);
    assert.deepEqual(changeLook({ ...line, action: 'מחיקה', unitId: 'U1', eventId: 'E1' }, units, new Map()), {
      verb: 'נמחק', verbClass: 'verb-מחיקה', gone: true, meta: 'U1 · 05/05/2031',
    });
  });
});

// ---------- the site ----------

const sampleStay = (fields: Partial<Stay>): Stay => ({
  id: `ST-${Math.random().toString(36).slice(2)}`, plan: 'approved', spaceId: '', unitId: '', start: '2099-01-01', end: '2099-01-31',
  version: 1, updatedAt: '2030-12-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});

describe('"תעסוקה" whole-plan routes: who may, gaps, the change log line, stale actions (SharePoint version)', () => {
  let site: Site;
  let adminApi: Api;
  /** The editor of T1, which owns draft B, with מסגרות beneath. */
  let owner: Api;
  /** The editor of T2: another branch. */
  let other: Api;
  /** The editor of a מסגרת with nothing beneath, inside T1. */
  let leaf: Api;
  let guest: Api;
  let database: Database;
  let north: any;
  let S1: any;
  let S1a: any;
  const stays = async () => adminApi.reopen()('GET', '/api/stays');
  const setStays = (list: Stay[]) => database.mutate((draft) => {
    draft.stays = list;
  });
  const approvalLines = async (api: Api) => (await api.reopen()('GET', '/api/changes')).filter((change: Change) => change.action === DRAFT_APPROVED);
  const copies = async () => (await adminApi.reopen()('GET', '/api/backups')).map((backup: any) => backup.label);

  before(async () => {
    site = await folderSite();
    adminApi = site.admin;
    const T1 = await adminApi('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
    S1 = await adminApi('POST', '/api/units', { name: 'גדוד 11', parentId: T1.id });
    S1a = await adminApi('POST', '/api/units', { name: 'פלוגה א', parentId: S1.id });
    const T2 = await adminApi('POST', '/api/units', { name: 'חטיבה 8', parentId: '' });
    const S2 = await adminApi('POST', '/api/units', { name: 'גדוד 21', parentId: T2.id });
    for (const id of [S1.id, S1a.id, S2.id]) await adminApi('PUT', `/api/units/${id}/schedulable`, { schedulable: true });
    await adminApi('PUT', '/api/occupancy/owners', { B: T1.id, C: T2.id });
    north = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: T1.id });
    for (const [username, unitId] of [['top1', T1.id], ['top2', T2.id], ['leaf1', S1a.id]]) {
      await adminApi('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId });
    }
    owner = site.visitor();
    await owner.login('top1');
    other = site.visitor();
    await other.login('top2');
    leaf = site.visitor();
    await leaf.login('leaf1');
    guest = site.visitor();
    database = new Database(new FolderStorage(site.folderUrl!));
  });
  after(() => site.close());

  const base = () => [
    sampleStay({ id: 'P1', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
    sampleStay({ id: 'B1', plan: 'B', originId: 'P1', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-02-15' }),
    sampleStay({ id: 'B2', plan: 'B', spaceId: north.id, unitId: S1a.id, start: '2099-02-16', end: '2099-03-31' }),
    sampleStay({ id: 'C1', plan: 'C', spaceId: north.id, unitId: S1a.id, start: '2099-05-01', end: '2099-05-31' }),
  ];
  /** The same stays with draft B's in draft A instead (only draft A is approved): B1 becomes A1, and so on. */
  const inA = (list: Stay[]) => list.map((one) => (one.plan === 'B' ? { ...one, id: one.id.replace(/^B/, 'A'), plan: 'A' as const } : one));

  test('each route, in every direction: the administrator; the owner\'s editor; another branch; nothing beneath; a visitor', async () => {
    await setStays(base());
    const post = (api: Api, url: string, body?: unknown) => api.reopen()('POST', `/api/occupancy/plans/${url}`, body);
    // "איפוס" and "העתק מהמאושרת" of draft B (T1's).
    for (const [api, status] of [[other, 403], [leaf, 403], [guest, 401]] as const) {
      await assert.rejects(post(api, 'B/reset'), refused(status));
      await assert.rejects(post(api, 'B/copy', { from: 'approved' }), refused(status));
    }
    // Draft A is the administrator's: the owner's editor neither empties nor copies into it, nor from B/C.
    await assert.rejects(post(owner, 'A/reset'), refused(403));
    await assert.rejects(post(owner, 'A/copy', { from: 'approved' }), refused(403));
    await assert.rejects(post(owner, 'A/copy', { from: 'B' }), refused(403));
    // Draft C (T2's): its own editor may, T1's may not.
    await assert.rejects(post(owner, 'C/copy', { from: 'approved' }), refused(403));
    // Approving: the administrator only.
    for (const [api, status] of [[owner, 403], [other, 403], [leaf, 403], [guest, 401]] as const) await assert.rejects(post(api, 'B/approve'), refused(status));
    // ...and only draft A (user: "אישור טיוטה למאושרת, זה רק מהטיוטה של המנהל").
    await assert.rejects(post(adminApi, 'B/approve'), refused(400, /^רק טיוטה א' \(של המנהל\) מאושרת כתוכנית המאושרת$/));
    await assert.rejects(post(adminApi, 'C/approve'), refused(400));
    assert.deepEqual(await approvalLines(adminApi), []);
    // Nothing changed by any refusal.
    assert.deepEqual((await stays()).map((one: Stay) => one.id).sort(), ['B1', 'B2', 'C1', 'P1']);
    // Allowed: the owner's editor in B, the other editor in C, the administrator in A.
    await post(owner, 'B/copy', { from: 'approved' });
    assert.deepEqual((await stays()).filter((one: Stay) => one.plan === 'B').map((one: Stay) => one.originId), ['P1']);
    await post(owner, 'B/reset');
    await post(other, 'C/reset');
    await post(adminApi, 'A/copy', { from: 'approved' });
    await post(adminApi, 'A/reset');
    assert.deepEqual((await stays()).map((one: Stay) => one.id), ['P1']);
  });

  test('approving: blocked by gaps (no copy, no line); then one line in "שינויים אחרונים" that everyone sees as it is', async () => {
    const gapped = [...inA(base()), sampleStay({ id: 'A3', plan: 'A', spaceId: north.id, unitId: S1.id, start: '2099-05-01', end: '2099-05-31' })];
    await setStays(gapped);
    const before = (await copies()).length;
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { seen: planMarks(gapped, ['A', 'approved']) }), refused(409, /יש בה רווחים/));
    assert.equal((await copies()).length, before);
    assert.deepEqual(await approvalLines(adminApi), []);
    // Without the gap: approved, a safety copy first, the approved plan shown in the calendar.
    const list = inA(base());
    await setStays(list);
    await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { seen: planMarks(list, ['A', 'approved']) });
    const approved = (await stays()).filter((one: Stay) => one.plan === 'approved').sort((a: Stay, b: Stay) => a.start.localeCompare(b.start));
    assert.deepEqual(approved.map((one: Stay) => [one.id === 'P1', one.unitId, one.start, one.end]), [[true, S1.id, '2099-01-01', '2099-02-15'], [false, S1a.id, '2099-02-16', '2099-03-31']]);
    assert.ok((await copies()).includes("לפני אישור טיוטה א'"));
    // Draft C is unchanged.
    assert.deepEqual((await stays()).filter((one: Stay) => one.plan === 'C').map((one: Stay) => one.id), ['C1']);
    // One line, the same for the administrator, every editor and a visitor (it has no מסגרת).
    for (const api of [adminApi, owner, other, leaf, guest]) {
      const lines = await approvalLines(api);
      assert.equal(lines.length, 1);
      const [line] = lines;
      assert.deepEqual([line.title, line.unitId, line.layerId, line.userName], ["המנהל אישר את טיוטה א' כתוכנית מאושרת", '', '', 'מנהל']);
      assert.deepEqual(changeLook(line, new Map(), new Map()), { verb: 'תעסוקה', verbClass: 'verb-occupancy', gone: false, meta: '' });
    }
    // Not one for each stay, nor for the copies and resets of the test before.
    assert.equal((await adminApi.reopen()('GET', '/api/changes')).filter((change: Change) => change.eventId.startsWith('OCC')).length, 1);
  });

  test('an empty draft is refused (409, "הטיוטה ריקה – אין מה לאשר"): no safety copy, no line; an editor still gets 403', async () => {
    const list = [sampleStay({ id: 'P1', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' })];
    await setStays(list);
    const copiesBefore = (await copies()).length;
    const linesBefore = (await approvalLines(adminApi)).length;
    for (const body of [undefined, { seen: planMarks(list, ['A', 'approved']) }]) {
      await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', body), refused(409, /^הטיוטה ריקה – אין מה לאשר$/));
    }
    // An empty approved plan too (a draft "the same" as it is still refused).
    await setStays([]);
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve'), refused(409, /^הטיוטה ריקה – אין מה לאשר$/));
    // Who may comes first.
    await assert.rejects(owner.reopen()('POST', '/api/occupancy/plans/B/approve'), refused(403));
    await assert.rejects(guest.reopen()('POST', '/api/occupancy/plans/B/approve'), refused(401));
    assert.equal((await copies()).length, copiesBefore);
    assert.equal((await approvalLines(adminApi)).length, linesBefore);
    assert.deepEqual(await stays(), []);
  });

  test('approving or copying that would change nothing: no safety copy, no line, "changed: false"', async () => {
    const copiesBefore = (await copies()).length;
    const linesBefore = (await approvalLines(adminApi)).length;
    // An empty approved plan into an empty draft.
    await setStays([]);
    assert.deepEqual(await owner.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved', seen: planMarks([], ['B', 'approved']) }), { changed: false });
    // Merging the part of an empty draft C into A: nothing to copy.
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/copy', { from: 'C' }), { changed: false, added: 0, replaced: 0, skipped: 0 });
    // Drafts A and B the same as the approved plan: approving A and copying into B change nothing.
    const list = [
      sampleStay({ id: 'P1', plan: 'approved', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'A1', plan: 'A', originId: 'P1', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
      sampleStay({ id: 'B1', plan: 'B', originId: 'P1', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-01-31' }),
    ];
    await setStays(list);
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { seen: planMarks(list, ['A', 'approved']) }), { changed: false });
    assert.deepEqual(await owner.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved' }), { changed: false });
    assert.deepEqual((await stays()).map((one: Stay) => [one.id, one.version, one.updatedAt]), list.map((one) => [one.id, one.version, one.updatedAt]));
    assert.equal((await copies()).length, copiesBefore);
    assert.equal((await approvalLines(adminApi)).length, linesBefore);
    // Who may is still checked first, and a stale screen is not asked about when there is nothing to do.
    await assert.rejects(owner.reopen()('POST', '/api/occupancy/plans/A/approve'), refused(403));
    await assert.rejects(other.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved' }), refused(403));
    // One change, and both act again: a safety copy each, one line.
    const changed = [...list, sampleStay({ id: 'A2', plan: 'A', spaceId: north.id, unitId: S1a.id, start: '2099-02-01', end: '2099-02-28' })];
    await setStays(changed);
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { seen: planMarks(changed, ['A', 'approved']) }), { changed: true });
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/C/copy', { from: 'approved' }), { changed: true });
    assert.equal((await copies()).length, copiesBefore + 2);
    assert.equal((await approvalLines(adminApi)).length, linesBefore + 1);
    // Approving A again now changes nothing.
    assert.deepEqual(await adminApi.reopen()('POST', '/api/occupancy/plans/A/approve'), { changed: false });
    assert.equal((await approvalLines(adminApi)).length, linesBefore + 1);
  });

  test('a stale action is refused, "עודכנה בינתיים": the draft or the approved plan changed after the screen showed them', async () => {
    const list = [...base(), sampleStay({ id: 'A1', plan: 'A', originId: 'P1', spaceId: north.id, unitId: S1.id, start: '2099-01-01', end: '2099-02-15' })];
    await setStays(list);
    const seen = planMarks(list, ['A', 'B', 'C', 'approved']);
    const copiesBefore = (await copies()).length;
    const linesBefore = (await approvalLines(adminApi)).length;
    // Someone changed draft B meanwhile.
    await adminApi.reopen()('PUT', '/api/stays/B2', { end: '2099-04-15', version: 1 });
    const stale = (pattern: RegExp) => refused(409, pattern);
    await assert.rejects(owner.reopen()('POST', '/api/occupancy/plans/B/reset', { seen }), stale(/^טיוטה ב' עודכנה בינתיים/));
    await assert.rejects(owner.reopen()('POST', '/api/occupancy/plans/B/copy', { from: 'approved', seen }), stale(/^טיוטה ב' עודכנה בינתיים/));
    // Merging B's part into A reads B too.
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/copy', { from: 'B', seen }), stale(/^טיוטה ב' עודכנה בינתיים/));
    // Someone changed draft A meanwhile: approving it is refused.
    await adminApi.reopen()('PUT', '/api/stays/A1', { end: '2099-01-25', version: 1 });
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { seen }), stale(/^טיוטה א' עודכנה בינתיים/));
    // Nothing was done, and no safety copy left behind.
    assert.deepEqual((await stays()).filter((one: Stay) => one.plan !== 'C').map((one: Stay) => [one.id, one.end]).sort(),
      [['A1', '2099-01-25'], ['B1', '2099-02-15'], ['B2', '2099-04-15'], ['P1', '2099-01-31']]);
    assert.equal((await approvalLines(adminApi)).length, linesBefore);
    assert.equal((await copies()).length, copiesBefore);
    // The approved plan changed meanwhile: approving A on a screen from before is refused.
    const shown = planMarks(await stays(), ['A', 'B', 'C', 'approved']);
    await database.mutate((draft) => {
      draft.stays = draft.stays.map((one) => (one.id === 'P1' ? { ...one, end: '2099-01-20', version: one.version + 1 } : one));
    });
    await assert.rejects(adminApi.reopen()('POST', '/api/occupancy/plans/A/approve', { seen: shown }), stale(/^התוכנית המאושרת עודכנה בינתיים/));
    // With the marks of what is there now: done.
    await owner.reopen()('POST', '/api/occupancy/plans/B/reset', { seen: planMarks(await stays(), ['B']) });
    assert.equal((await stays()).filter((one: Stay) => one.plan === 'B').length, 0);
  });
});

describe('"תעסוקה": whole-plan actions with their marks, made again after a missed read-back (SharePoint version)', () => {
  test('approve, copy and "איפוס" sent with the marks: each made once, none refused as stale by its own save', async () => {
    const lib = await library();
    try {
      const adminApi = lib.browser();
      await adminApi('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'test-password-1' });
      const unitA = await adminApi('POST', '/api/units', { name: 'א', parentId: 'U-ROOT' });
      const space = await adminApi('POST', '/api/spaces', { name: 'צפון', unitId: 'U-ROOT' });
      const database = new Database(new FolderStorage(lib.folderUrl));
      const list = [
        sampleStay({ id: 'P1', plan: 'approved', spaceId: space.id, unitId: unitA.id, start: '2099-01-01', end: '2099-01-31' }),
        sampleStay({ id: 'A1', plan: 'A', originId: 'P1', spaceId: space.id, unitId: unitA.id, start: '2099-01-01', end: '2099-02-15' }),
        sampleStay({ id: 'A2', plan: 'A', spaceId: space.id, unitId: 'U-ROOT', start: '2099-02-16', end: '2099-03-31' }),
      ];
      await database.mutate((draft) => {
        draft.stays = list;
      });
      const spacesOnly = { file: (name: string) => name === SPACES_FILE };
      // The marks of the stays as a screen loaded them (read through a fresh browser on the folder).
      const marks = async (plans: Stay['plan'][]) => {
        const reader = lib.browser();
        await reader.login('admin');
        return planMarks(await reader('GET', '/api/stays'), plans);
      };
      const seenApprove = await marks(['A', 'approved']);
      assert.deepEqual(seenApprove, planMarks(list, ['A', 'approved']));
      assert.deepEqual(await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/A/approve', { seen: seenApprove }), spacesOnly), { changed: true });
      const after = await adminApi('GET', '/api/stays');
      assert.equal(after.filter((one: Stay) => one.plan === 'approved').length, 2);
      assert.equal(after.filter((one: Stay) => one.plan === 'A').length, 2);
      assert.equal((await adminApi('GET', '/api/changes')).filter((change: Change) => change.action === DRAFT_APPROVED).length, 1);
      const seenCopy = await marks(['B', 'approved']);
      assert.deepEqual(await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/B/copy', { from: 'approved', seen: seenCopy }), spacesOnly), { changed: true });
      assert.equal((await adminApi('GET', '/api/stays')).filter((one: Stay) => one.plan === 'B').length, 2);
      const seenReset = await marks(['B']);
      await withMissedCheck(adminApi, () => adminApi('POST', '/api/occupancy/plans/B/reset', { seen: seenReset }), spacesOnly);
      const last = await adminApi('GET', '/api/stays');
      assert.deepEqual(['approved', 'A', 'B'].map((plan) => last.filter((one: Stay) => one.plan === plan).length), [2, 2, 0]);
      const labels = (await adminApi('GET', '/api/backups')).map((backup: any) => backup.label);
      assert.deepEqual(labels.filter((label: string) => /טיוטה/.test(label)).sort(),
        ["לפני איפוס טיוטה ב'", "לפני אישור טיוטה א'", "לפני העתקה אל טיוטה ב'"].sort());
    } finally {
      await lib.close();
    }
  });
});
