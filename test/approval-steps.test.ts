// A מסגרת that needs approval (SharePoint version, package B stage B2): every add, change (drag
// included), delete and restore of an event of a marked מסגרת, by someone outside the reach of the
// מסגרת above it, is refused with NeedsApprovalError and sent as an "אישור" request instead. The
// request is decided step by step: blocked dates first (if any), then the מסגרת above; an
// administrator's approval completes it at any step. Internal events are exempt only when internal
// both before and after.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import fs from 'node:fs/promises';
import path from 'node:path';
import { approvalSteps, mayMarkUnit, NeedsApprovalError, stepNote } from '../client/src/files/approval.ts';
import { approvalQuestion, ASK_APPROVAL, blockedDatesRequest, hasPendingApproval, pastBlockQuestion, REPLACES_PENDING } from '../client/src/notices.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const needsApproval = (error: any) => error instanceof NeedsApprovalError && error.status === 403;
const nothingChanged = (error: any) => refused(400)(error) && error.message === 'לא שונה דבר במופע.';
const blocked = (error: any) => refused(403)(error) && /^התאריכים חסומים/.test(error.message);

describe('a מסגרת that needs approval (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** Editor of the top unit "הארגון" (U-ROOT): higher than everyone. */
  let root: Api;
  /** Editor of "אגף" (A), the parent of the marked B and D. */
  let a: Api;
  /** Editor of the marked "מחלקה" (B). */
  let b: Api;
  /** Editor of "צוות" (C), beneath B (not marked itself). */
  let c: Api;
  /** Editor of "אגף אחר" (X), another branch. */
  let x: Api;
  /** Editor of "מחלקה יתומה" (F), marked, beneath "אגף ריק" (E) that has no editor. */
  let f: Api;
  let A: any;
  let B: any;
  let C: any;
  let D: any;
  let X: any;
  let Y: any;
  let E: any;
  let F: any;
  let day = 0;
  /** Dates of their own for each event, so that the tests do not meet. */
  const dates = () => {
    day += 1;
    const date = new Date(Date.UTC(2031, 0, 1 + day * 3)).toISOString().slice(0, 10);
    return { startDate: date, endDate: date };
  };
  const event = (unitId: string, extra: Record<string, unknown> = {}) => ({ title: `מופע ${day + 1}`, ...dates(), unitId, categoryId: 'C-EVENT', ...extra });
  const events = async (api: Api = admin) => api.reopen()('GET', '/api/events?internal=1');
  const findEvent = async (id: string) => (await events()).find((candidate: any) => candidate.id === id);
  const requestsOf = async (api: Api) => api.reopen()('GET', '/api/requests');
  const requestOf = async (api: Api, id: string) => (await requestsOf(api)).find((request: any) => request.id === id);
  const editor = async (username: string, unitId: string) => {
    await admin('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId });
    const api = site.visitor();
    await api.login(username);
    return api;
  };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    A = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
    B = await admin('POST', '/api/units', { name: 'מחלקה', parentId: A.id });
    C = await admin('POST', '/api/units', { name: 'צוות', parentId: B.id });
    D = await admin('POST', '/api/units', { name: 'מחלקה ב', parentId: A.id });
    X = await admin('POST', '/api/units', { name: 'אגף אחר', parentId: 'U-ROOT' });
    Y = await admin('POST', '/api/units', { name: 'מחלקה אחרת', parentId: X.id });
    E = await admin('POST', '/api/units', { name: 'אגף ריק', parentId: 'U-ROOT' });
    F = await admin('POST', '/api/units', { name: 'מחלקה יתומה', parentId: E.id });
    root = await editor('root', 'U-ROOT');
    a = await editor('aaa', A.id);
    b = await editor('bbb', B.id);
    c = await editor('ccc', C.id);
    x = await editor('xxx', X.id);
    f = await editor('fff', F.id);
    // B and F by an administrator; D and Y by the editor of the top unit.
    await admin('PUT', `/api/units/${B.id}/approval`, { needsApproval: true });
    await admin('PUT', `/api/units/${F.id}/approval`, { needsApproval: true });
    await root('PUT', `/api/units/${D.id}/approval`, { needsApproval: true });
    await root('PUT', `/api/units/${Y.id}/approval`, { needsApproval: true });
  });
  after(() => site.close());

  test('who may mark a מסגרת: an administrator, and an editor of the top מסגרת for those beneath it', async () => {
    const units = await admin.reopen()('GET', '/api/units');
    const flag = (id: string) => units.find((unit: any) => unit.id === id).needsApproval === true;
    assert.deepEqual([flag(B.id), flag(D.id), flag(Y.id), flag(F.id), flag(A.id), flag(C.id)], [true, true, true, true, false, false]);
    // Not the parent's editor, not the marked מסגרת's own, not another branch, not the top editor's own.
    for (const [api, id] of [[a, B.id], [b, B.id], [b, C.id], [x, Y.id], [root, 'U-ROOT']] as const) {
      await assert.rejects(api('PUT', `/api/units/${id}/approval`, { needsApproval: false }), refused(403));
    }
    // Not logged in.
    await assert.rejects(site.visitor()('PUT', `/api/units/${B.id}/approval`, { needsApproval: false }), refused(401));
    await assert.rejects(admin('PUT', `/api/units/${B.id}/approval`, { needsApproval: 'yes' }), refused(400));
    await assert.rejects(admin('PUT', '/api/units/U-NONE/approval', { needsApproval: true }), refused(404));
    // An administrator marks a top מסגרת too, and clears it.
    assert.equal((await admin('PUT', '/api/units/U-ROOT/approval', { needsApproval: true })).needsApproval, true);
    assert.equal((await admin('PUT', '/api/units/U-ROOT/approval', { needsApproval: false })).needsApproval, false);
  });

  test('the flag stays through a unit edit and a move, and is never set with the unit\'s other fields or by a request', async () => {
    assert.equal((await admin('PUT', `/api/units/${B.id}`, { name: 'מחלקה', icon: '', needsApproval: false })).needsApproval, true);
    const extra = await admin('POST', '/api/units', { name: 'זמנית', parentId: A.id, needsApproval: true });
    assert.equal(extra.needsApproval, undefined);
    // Moved, it keeps the flag.
    await admin('PUT', `/api/units/${extra.id}/approval`, { needsApproval: true });
    assert.equal((await admin('PUT', `/api/units/${extra.id}`, { parentId: X.id })).needsApproval, true);
    // An editor's unit request does not carry it.
    const asked = await a('POST', '/api/requests', { subject: 'מסגרת', action: 'עדכון', targetId: D.id, changes: { name: 'מחלקה ב2', needsApproval: false }, note: '' });
    assert.deepEqual(Object.keys(asked.changes), ['name']);
    await admin('POST', `/api/requests/${asked.id}/approve`);
    const units = await admin.reopen()('GET', '/api/units');
    assert.equal(units.find((unit: any) => unit.id === D.id).needsApproval, true);
    await admin('PUT', `/api/units/${D.id}`, { name: 'מחלקה ב' });
    await admin('DELETE', `/api/units/${extra.id}`);
  });

  test('approvalSteps: by direction, internal before and after, moves in and out, merged steps', () => {
    const units = [
      { id: 'R', parentId: '' }, { id: 'A', parentId: 'R' }, { id: 'B', parentId: 'A', needsApproval: true },
      { id: 'C', parentId: 'B' }, { id: 'D', parentId: 'A', needsApproval: true }, { id: 'X', parentId: 'R' },
      { id: 'Y', parentId: 'X', needsApproval: true }, { id: 'T', parentId: '', needsApproval: true },
    ].map((unit) => ({ name: unit.id, color: '#000000', order: 1, icon: '', ...unit }));
    const ed = (unitId: string) => ({ role: EDITOR, unitId });
    const at = (unitId: string, internal = false) => ({ unitId, layerId: '', internal });
    const unitsOf = (steps: any[]) => steps.map((step) => step.unitId);
    // The marked מסגרת's own editor and one beneath it: the parent decides.
    assert.deepEqual(approvalSteps(ed('B'), units, null, at('B')), [{ unitId: 'A', kinds: ['unit'] }]);
    assert.deepEqual(unitsOf(approvalSteps(ed('C'), units, at('B'), null)), ['A']);
    // The parent's editor, a higher editor, an administrator: directly.
    for (const user of [ed('A'), ed('R'), { role: 'מנהל מערכת', unitId: '' }]) assert.deepEqual(approvalSteps(user, units, null, at('B')), []);
    // Only the marked מסגרת, not those beneath it.
    assert.deepEqual(approvalSteps(ed('C'), units, null, at('C')), []);
    // Internal before AND after: exempt; ticking "פנימי" on the way in or out is not.
    assert.deepEqual(approvalSteps(ed('B'), units, null, at('B', true)), []);
    assert.deepEqual(approvalSteps(ed('B'), units, at('B', true), at('B', true)), []);
    assert.deepEqual(approvalSteps(ed('B'), units, at('B', true), null), []);
    assert.deepEqual(unitsOf(approvalSteps(ed('B'), units, at('B', false), at('B', true))), ['A']);
    assert.deepEqual(unitsOf(approvalSteps(ed('B'), units, at('B', true), at('B', false))), ['A']);
    // Moving out of, or into, a marked מסגרת.
    assert.deepEqual(unitsOf(approvalSteps(ed('B'), units, at('B'), at('C'))), ['A']);
    assert.deepEqual(unitsOf(approvalSteps(ed('B'), units, at('C'), at('B'))), ['A']);
    // Between two marked ones: the old one's parent, then the new one's; one step for the same parent.
    assert.deepEqual(unitsOf(approvalSteps(ed('C'), units, at('B'), at('Y'))), ['A', 'X']);
    assert.deepEqual(approvalSteps(ed('C'), units, at('B'), at('D')), [{ unitId: 'A', kinds: ['unit'] }]);
    // A step within the sender's reach is skipped: the other stays.
    assert.deepEqual(unitsOf(approvalSteps(ed('X'), units, at('B'), at('Y'))), ['A']);
    // A marked top מסגרת: an administrator ('').
    assert.deepEqual(unitsOf(approvalSteps(ed('T'), units, null, at('T'))), ['']);
    // A layer's event never needs it.
    assert.deepEqual(approvalSteps(ed('B'), units, null, { unitId: '', layerId: 'L' }), []);
    assert.deepEqual(unitsOf(approvalSteps(ed('B'), units, at('B'), { unitId: '', layerId: 'L' })), ['A']);
  });

  test('every save path checks it: add, change, drag, delete and restore - by direction', async () => {
    // The editor of the marked מסגרת and one beneath it: refused, with who will approve.
    const refusedAdd = await b('POST', '/api/events', event(B.id)).catch((error) => error);
    assert.ok(needsApproval(refusedAdd));
    assert.equal(refusedAdd.message, 'המסגרת מחלקה דורשת אישור, ולכן השינוי צריך את אישור מסגרת אגף.');
    // The editor of the מסגרת beneath cannot edit the one above it at all.
    await assert.rejects(c('POST', '/api/events', event(B.id)), (error: any) => refused(403)(error) && !needsApproval(error));
    // The parent's editor, a higher editor and an administrator save directly.
    const byA = await a('POST', '/api/events', event(B.id));
    const byRoot = await root('POST', '/api/events', event(B.id));
    await admin('POST', '/api/events', event(B.id));
    // Another branch cannot edit it at all; a visitor is not logged in.
    await assert.rejects(x('POST', '/api/events', event(B.id)), (error: any) => refused(403)(error) && !needsApproval(error));
    await assert.rejects(site.visitor()('POST', '/api/events', event(B.id)), refused(401));
    // Beneath the marked מסגרת: no approval.
    await c('POST', '/api/events', event(C.id));
    // Change and drag (dates only), delete.
    await assert.rejects(b('PUT', `/api/events/${byA.id}`, { title: 'שונה', version: byA.version }), needsApproval);
    await assert.rejects(b('PUT', `/api/events/${byA.id}`, { ...dates(), version: byA.version }), needsApproval);
    await assert.rejects(b('DELETE', `/api/events/${byA.id}`), needsApproval);
    // Moving an event out of the marked מסגרת, or into it.
    await assert.rejects(b('PUT', `/api/events/${byA.id}`, { unitId: C.id, version: byA.version }), needsApproval);
    const inC = await c('POST', '/api/events', event(C.id));
    await assert.rejects(b('PUT', `/api/events/${inC.id}`, { unitId: B.id, version: inC.version }), needsApproval);
    // Nothing changed.
    assert.equal((await findEvent(byA.id)).title, byA.title);
    assert.equal((await findEvent(inC.id)).unitId, C.id);
    // Restore: the administrator deletes nothing of b's; b's own deletion happens by the parent's approval.
    const asked = await b('POST', '/api/requests', { subject: 'אישור', action: 'מחיקה', targetId: byRoot.id, note: '' });
    await a('POST', `/api/requests/${asked.id}/approve`);
    assert.equal(await findEvent(byRoot.id), undefined);
    // In the bin of whoever asked; restoring it needs approval too.
    assert.ok((await b.reopen()('GET', '/api/deleted')).some((record: any) => record.event.id === byRoot.id));
    await assert.rejects(b('POST', `/api/deleted/${byRoot.id}/restore`, {}), needsApproval);
    const restore = await b('POST', '/api/requests', { subject: 'אישור', action: 'שחזור', targetId: byRoot.id, note: '' });
    assert.equal(restore.subject, 'אישור');
    await a('POST', `/api/requests/${restore.id}/approve`);
    assert.equal((await findEvent(byRoot.id)).title, byRoot.title);
  });

  test('a new event: sent, not shown, decided by the parent\'s editors only, then made with both names in the log', async () => {
    const asked = await b('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(B.id), note: 'בבקשה' });
    assert.deepEqual([asked.subject, asked.steps, asked.step], ['אישור', [{ unitId: A.id, kinds: ['unit'] }], 0]);
    // Not in the calendar while pending.
    assert.equal(await findEvent(asked.targetId), undefined);
    const mine = await requestOf(b, asked.id);
    assert.equal(mine.stepNote, 'ממתין לאישור מסגרת אגף');
    assert.equal(mine.canDecide, false);
    assert.equal((await requestOf(a, asked.id)).canDecide, true);
    // A higher editor saves directly but does not decide; another branch does not even see it.
    assert.equal(await requestOf(root, asked.id), undefined);
    await assert.rejects(root('POST', `/api/requests/${asked.id}/approve`), refused(403));
    assert.equal(await requestOf(x, asked.id), undefined);
    await assert.rejects(c('POST', `/api/requests/${asked.id}/approve`), refused(403));
    await a('POST', `/api/requests/${asked.id}/approve`);
    const made = await findEvent(asked.targetId);
    assert.equal(made.unitId, B.id);
    const log = (await admin.reopen()('GET', '/api/changes?internal=1')).find((change: any) => change.eventId === asked.targetId);
    assert.deepEqual([log.user, log.approvedFor, log.action], ['aaa', 'bbb', 'יצירה']);
    // Decided once.
    await assert.rejects(a('POST', `/api/requests/${asked.id}/approve`), (error: any) => refused(409)(error) || refused(403)(error));
    // Kept in the files: read fresh, the steps are there, the approved one with who and when.
    const kept = await requestOf(b, asked.id);
    assert.equal(kept.status, 'אושרה');
    assert.equal(kept.steps[0].approvedBy, 'aaa');
  });

  test('a drag: the event stays until approved, and a newer request of the same person replaces the pending one', async () => {
    const original = await a('POST', '/api/events', event(B.id));
    const first = dates();
    const second = dates();
    await assert.rejects(b('PUT', `/api/events/${original.id}`, { ...first, version: original.version }), needsApproval);
    const one = await b('POST', '/api/requests', { subject: 'אישור', action: 'עדכון', targetId: original.id, changes: first, note: '' });
    const two = await b('POST', '/api/requests', { subject: 'אישור', action: 'עדכון', targetId: original.id, changes: second, note: '' });
    const pending = (await requestsOf(b)).filter((request: any) => request.targetId === original.id && request.status === 'ממתינה');
    assert.deepEqual(pending.map((request: any) => request.id), [two.id]);
    assert.equal(one.id !== two.id, true);
    assert.equal((await findEvent(original.id)).startDate, original.startDate);
    await a('POST', `/api/requests/${two.id}/approve`);
    const moved = await findEvent(original.id);
    assert.deepEqual([moved.startDate, moved.updatedBy], [second.startDate, 'aaa']);
  });

  test('a change that changes nothing is refused, as for a locked event', async () => {
    const original = await a('POST', '/api/events', event(B.id));
    const same = { startDate: original.startDate, endDate: original.endDate, title: original.title };
    await assert.rejects(
      b('POST', '/api/requests', { subject: 'אישור', action: 'עדכון', targetId: original.id, changes: same, note: '' }),
      nothingChanged,
    );
    await assert.rejects(
      b('POST', '/api/requests', { subject: 'אישור', action: 'עדכון', targetId: original.id, changes: {}, note: '' }),
      nothingChanged,
    );
    assert.equal((await requestsOf(b)).filter((request: any) => request.targetId === original.id).length, 0);
  });

  test('a pending deletion leaves the event in the calendar; rejecting it keeps the event', async () => {
    const kept = await a('POST', '/api/events', event(B.id));
    const asked = await b('POST', '/api/requests', { subject: 'אישור', action: 'מחיקה', targetId: kept.id, note: '' });
    assert.ok(await findEvent(kept.id));
    await a('POST', `/api/requests/${asked.id}/reject`, { reason: 'עדיין נחוץ' });
    const decided = await requestOf(b, asked.id);
    assert.deepEqual([decided.status, decided.reason, decided.decidedBy], ['נדחתה', 'עדיין נחוץ', 'aaa']);
    assert.ok(await findEvent(kept.id));
  });

  test('internal: exempt only when internal before and after', async () => {
    const internal = await b('POST', '/api/events', event(B.id, { internal: true }));
    const renamed = await b('PUT', `/api/events/${internal.id}`, { title: 'פנימי שונה', version: internal.version });
    assert.equal(renamed.title, 'פנימי שונה');
    // Ticking "פנימי" off, or on, is a change that needs approval.
    await assert.rejects(b('PUT', `/api/events/${internal.id}`, { internal: false, version: renamed.version }), needsApproval);
    const open = await a('POST', '/api/events', event(B.id));
    await assert.rejects(b('PUT', `/api/events/${open.id}`, { internal: true, version: open.version }), needsApproval);
    // An internal event is deleted directly.
    await b('DELETE', `/api/events/${internal.id}`);
    assert.equal(await findEvent(internal.id), undefined);
    // Restored directly too (internal as it was).
    await b('POST', `/api/deleted/${internal.id}/restore`, {});
    assert.ok(await findEvent(internal.id));
  });

  test('blocked dates and the parent: two steps, in order, the next approver sees it only after the first', async () => {
    // An administrator's block in the top מסגרת, on B: decided by the top מסגרת's editors.
    const block = await admin('POST', '/api/events', { ...event('U-ROOT'), blockedUnits: [B.id] });
    const wanted = event(B.id, { startDate: block.startDate, endDate: block.endDate });
    // Blocked first (as today), then sent as a block request: it becomes an "אישור" with both steps.
    await assert.rejects(b('POST', '/api/events', wanted), blocked);
    const asked = await b('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: wanted, note: '' });
    assert.equal(asked.subject, 'אישור');
    assert.deepEqual(asked.steps, [{ unitId: 'U-ROOT', kinds: ['block'] }, { unitId: A.id, kinds: ['unit'] }]);
    assert.match(asked.blockedBy, /^מופע/);
    assert.equal((await requestOf(b, asked.id)).stepNote, 'ממתין לאישור מסגרת הארגון (שלב 1 מתוך 2)');
    // The parent does not see it yet.
    assert.equal(await requestOf(a, asked.id), undefined);
    await assert.rejects(a('POST', `/api/requests/${asked.id}/approve`), refused(403));
    await root('POST', `/api/requests/${asked.id}/approve`);
    assert.equal(await findEvent(asked.targetId), undefined, 'not made before the last step');
    const halfway = await requestOf(b, asked.id);
    assert.deepEqual([halfway.status, halfway.step], ['ממתינה', 1]);
    assert.equal(halfway.stepNote, 'אושר במסגרת הארגון, ממתין לאישור מסגרת אגף (שלב 2 מתוך 2)');
    // The first approver still sees it, but no longer decides it; now the parent does.
    assert.equal((await requestOf(root, asked.id)).canDecide, false);
    assert.equal((await requestOf(a, asked.id)).canDecide, true);
    await a('POST', `/api/requests/${asked.id}/approve`);
    assert.equal((await findEvent(asked.targetId)).unitId, B.id);
    const log = (await admin.reopen()('GET', '/api/changes?internal=1')).find((change: any) => change.eventId === asked.targetId);
    assert.deepEqual([log.user, log.approvedFor], ['aaa', 'bbb']);

    // Rejected at the first step: it ends there, with the reason; the parent never decides it.
    const again = event(B.id, { startDate: block.startDate, endDate: block.endDate, title: 'עוד אחד' });
    const rejected = await b('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: again, note: '' });
    assert.equal(rejected.steps.length, 2, 'blocked dates are a step of an "אישור" request too');
    await root('POST', `/api/requests/${rejected.id}/reject`, { reason: 'חסום' });
    const ended = await requestOf(b, rejected.id);
    assert.deepEqual([ended.status, ended.reason], ['נדחתה', 'חסום']);
    await assert.rejects(a('POST', `/api/requests/${rejected.id}/approve`), refused(403));

    // Blocked dates where the blocking מסגרת is the parent: one step for both.
    const parentBlock = await a('POST', '/api/events', { ...event(A.id), blockedUnits: [B.id] });
    const merged = await b('POST', '/api/requests', {
      subject: 'חסימה', action: 'הוספה', changes: event(B.id, { startDate: parentBlock.startDate, endDate: parentBlock.endDate }), note: '',
    });
    assert.deepEqual(merged.steps, [{ unitId: A.id, kinds: ['block', 'unit'] }]);
    assert.equal((await requestOf(b, merged.id)).stepNote, 'ממתין לאישור מסגרת אגף');
    await a('POST', `/api/requests/${merged.id}/approve`);
    assert.ok(await findEvent(merged.targetId));

    // In a מסגרת that is not marked, blocked dates are a block request as before (no steps).
    const cBlock = await admin('POST', '/api/events', { ...event('U-ROOT'), blockedUnits: [C.id] });
    const plain = await c('POST', '/api/requests', {
      subject: 'חסימה', action: 'הוספה', changes: event(C.id, { startDate: cBlock.startDate, endDate: cBlock.endDate }), note: '',
    });
    assert.deepEqual([plain.subject, plain.steps, plain.toUnit], ['חסימה', undefined, 'U-ROOT']);
  });

  test('the form, blocked dates in a marked מסגרת: one "אישור" request on the first click, the block its first step', async () => {
    const units = await admin.reopen()('GET', '/api/units');
    const block = await admin('POST', '/api/events', { ...event('U-ROOT'), blockedUnits: [B.id, C.id] });
    const at = { startDate: block.startDate, endDate: block.endDate };
    // What the form decides (needsApproval as in EventForm): B's editor in marked B says "אישור"
    // up front, so the refusal as blocked sends the "אישור" request at once.
    const wanted = event(B.id, at);
    const formSaysApproval = approvalSteps({ role: EDITOR, unitId: B.id, username: 'bbb' } as any, units, null, wanted).length > 0;
    assert.equal(formSaysApproval, true);
    await assert.rejects(b('POST', '/api/events', wanted), blocked);
    const subject = blockedDatesRequest(formSaysApproval);
    assert.equal(subject, 'אישור');
    const asked = await b('POST', '/api/requests', { subject, action: 'הוספה', changes: wanted, note: '' });
    assert.equal(asked.subject, 'אישור');
    assert.deepEqual(asked.steps, [{ unitId: 'U-ROOT', kinds: ['block'] }, { unitId: A.id, kinds: ['unit'] }]);
    // C is not marked: no approval up front, so the block note shows and the next click sends "חסימה".
    const plain = event(C.id, at);
    const cSaysApproval = approvalSteps({ role: EDITOR, unitId: C.id, username: 'ccc' } as any, units, null, plain).length > 0;
    assert.equal(cSaysApproval, false);
    await assert.rejects(c('POST', '/api/events', plain), blocked);
    assert.equal(blockedDatesRequest(cSaysApproval), 'חסימה');
  });

  test('a drag and a restore into blocked dates in a marked מסגרת: the approval question, one "אישור" request', async () => {
    const units = await admin.reopen()('GET', '/api/units');
    const bUser = { role: EDITOR, unitId: B.id, username: 'bbb' } as any;
    // A drag (dates only) of an event of B into dates blocked for B.
    const dragged = await a('POST', '/api/events', event(B.id));
    const block = await admin('POST', '/api/events', { ...event('U-ROOT'), blockedUnits: [B.id] });
    const at = { startDate: block.startDate, endDate: block.endDate };
    const refusal = await b('PUT', `/api/events/${dragged.id}`, { ...at, version: dragged.version }).catch((error) => error);
    assert.ok(blocked(refusal));
    // What the drag decides (as in App.moveEvent): approval needed, so the approval question and an "אישור" request.
    const dragNeeds = approvalSteps(bUser, units, dragged, dragged).length > 0;
    assert.equal(dragNeeds, true);
    assert.equal(pastBlockQuestion(refusal.message, dragNeeds, ASK_APPROVAL, 'להזזה'), `${refusal.message}\n${ASK_APPROVAL}`);
    const moved = await b('POST', '/api/requests', { subject: blockedDatesRequest(dragNeeds), action: 'עדכון', targetId: dragged.id, changes: at, note: '' });
    assert.equal(moved.subject, 'אישור');
    assert.deepEqual(moved.steps, [{ unitId: 'U-ROOT', kinds: ['block'] }, { unitId: A.id, kinds: ['unit'] }]);
    // A restore (as in the recycle bin): b's deletion approved by the parent, then the dates blocked for B.
    const gone = await a('POST', '/api/events', event(B.id));
    const deletion = await b('POST', '/api/requests', { subject: 'אישור', action: 'מחיקה', targetId: gone.id, note: '' });
    await a('POST', `/api/requests/${deletion.id}/approve`);
    await admin('POST', '/api/events', { ...event('U-ROOT'), startDate: gone.startDate, endDate: gone.endDate, blockedUnits: [B.id] });
    const restoreRefusal = await b('POST', `/api/deleted/${gone.id}/restore`, {}).catch((error) => error);
    assert.ok(blocked(restoreRefusal));
    const restoreNeeds = approvalSteps(bUser, units, null, gone).length > 0;
    assert.equal(restoreNeeds, true);
    const restore = await b('POST', '/api/requests', { subject: blockedDatesRequest(restoreNeeds), action: 'שחזור', targetId: gone.id, note: '' });
    assert.equal(restore.subject, 'אישור');
    assert.deepEqual(restore.steps, [{ unitId: 'U-ROOT', kinds: ['block'] }, { unitId: A.id, kinds: ['unit'] }]);
    // Another restore request of b's on it: the question says it replaces the pending one.
    const seen = await requestsOf(b);
    assert.equal(approvalQuestion(seen, gone.id, 'bbb'), `${REPLACES_PENDING}\n${ASK_APPROVAL}`);
    // An editor of an unmarked מסגרת: the block question, as before.
    const inC = await c('POST', '/api/events', event(C.id));
    assert.equal(approvalSteps({ role: EDITOR, unitId: C.id, username: 'ccc' } as any, units, inC, inC).length, 0);
  });

  test('an administrator\'s approval completes every step at once', async () => {
    const block = await admin('POST', '/api/events', { ...event('U-ROOT'), blockedUnits: [B.id] });
    const asked = await b('POST', '/api/requests', {
      subject: 'אישור', action: 'הוספה', changes: event(B.id, { startDate: block.startDate, endDate: block.endDate }), note: '',
    });
    assert.equal(asked.steps.length, 2);
    await admin('POST', `/api/requests/${asked.id}/approve`);
    const done = await requestOf(b, asked.id);
    assert.deepEqual([done.status, done.decidedBy], ['אושרה', 'admin']);
    assert.ok(await findEvent(asked.targetId));
  });

  test('a parent without an active editor: an administrator decides, worked out on each look', async () => {
    const refusedAdd = await f('POST', '/api/events', event(F.id)).catch((error) => error);
    assert.equal(refusedAdd.message, 'המסגרת מחלקה יתומה דורשת אישור, ולכן השינוי צריך את אישור מנהל מערכת.');
    const asked = await f('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(F.id), note: '' });
    assert.deepEqual(asked.steps, [{ unitId: E.id, kinds: ['unit'] }]);
    let listed = await requestOf(admin, asked.id);
    assert.deepEqual([listed.adminOnly, listed.stepNote], [true, 'ממתין לאישור מנהל מערכת']);
    // An editor joins E: now theirs.
    const eUser = await admin('POST', '/api/users', { username: 'eee', fullName: 'עורך eee', password: PASSWORD, role: EDITOR, unitId: E.id });
    const e = site.visitor();
    await e.login('eee');
    listed = await requestOf(admin, asked.id);
    assert.deepEqual([listed.adminOnly, listed.stepNote], [false, 'ממתין לאישור מסגרת אגף ריק']);
    assert.equal((await requestOf(e, asked.id)).canDecide, true);
    // Deactivated: back to an administrator.
    await admin('PUT', `/api/users/${eUser.id}`, { active: false });
    assert.equal((await requestOf(admin, asked.id)).adminOnly, true);
    await admin('POST', `/api/requests/${asked.id}/approve`);
    assert.ok(await findEvent(asked.targetId));
  });

  test('a marked top מסגרת: an administrator approves, its own editor cannot save directly', async () => {
    await admin('PUT', '/api/units/U-ROOT/approval', { needsApproval: true });
    try {
      await assert.rejects(root('POST', '/api/events', event('U-ROOT')), needsApproval);
      const asked = await root('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event('U-ROOT'), note: '' });
      assert.deepEqual(asked.steps, [{ unitId: '', kinds: ['unit'] }]);
      assert.equal((await requestOf(admin, asked.id)).adminOnly, true);
      await admin('POST', `/api/requests/${asked.id}/approve`);
      assert.ok(await findEvent(asked.targetId));
      // Beneath it (not marked itself): directly.
      await a('POST', '/api/events', event(A.id));
    } finally {
      await admin('PUT', '/api/units/U-ROOT/approval', { needsApproval: false });
    }
  });

  test('"אשר הכל" approves only the approver\'s own step, and leaves a request with a warning', async () => {
    const block = await admin('POST', '/api/events', { ...event('U-ROOT'), blockedUnits: [B.id] });
    const twoSteps = await b('POST', '/api/requests', {
      subject: 'אישור', action: 'הוספה', changes: event(B.id, { startDate: block.startDate, endDate: block.endDate }), note: '',
    });
    const oneStep = await b('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(B.id), note: '' });
    const target = await a('POST', '/api/events', event(B.id));
    const stale = await b('POST', '/api/requests', { subject: 'אישור', action: 'עדכון', targetId: target.id, changes: { title: 'ישן' }, note: '' });
    await a('PUT', `/api/events/${target.id}`, { title: 'השתנה', version: target.version });
    assert.equal((await requestOf(a, stale.id)).warning, 'המופע השתנה מאז הבקשה');
    // The parent: its own one-step request only (the two-step one is not theirs yet; the stale one is left).
    const byA = await a('POST', '/api/requests/approve-all', { ids: [twoSteps.id, oneStep.id, stale.id] });
    assert.deepEqual(byA, { approved: 1, left: 1 });
    assert.ok(await findEvent(oneStep.targetId));
    assert.equal((await requestOf(b, twoSteps.id)).step, 0);
    // The top מסגרת: its step only - the request moves on, nothing is made.
    const byRoot = await root('POST', '/api/requests/approve-all', { ids: [twoSteps.id] });
    assert.equal(byRoot.approved, 1);
    const moved = await requestOf(b, twoSteps.id);
    assert.deepEqual([moved.status, moved.step], ['ממתינה', 1]);
    assert.equal(await findEvent(twoSteps.targetId), undefined);
    assert.deepEqual(await a('POST', '/api/requests/approve-all', { ids: [twoSteps.id] }), { approved: 1, left: 0 });
    assert.ok(await findEvent(twoSteps.targetId));
    await a('POST', `/api/requests/${stale.id}/reject`, {});
  });

  test('a locked event still goes to an administrator, and a twin above to an administrator as before', async () => {
    const locked = await admin('POST', '/api/events', event(B.id, { locked: true }));
    await assert.rejects(b('PUT', `/api/events/${locked.id}`, { title: 'x', version: locked.version }), (error: any) => refused(403)(error) && !needsApproval(error));
    const lockedAsk = await b('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'נעול שונה' }, note: '' });
    assert.deepEqual([lockedAsk.subject, lockedAsk.steps], ['מופע', undefined]);
    // Not to be sent as "אישור".
    await assert.rejects(b('POST', '/api/requests', { subject: 'אישור', action: 'עדכון', targetId: locked.id, changes: { title: 'y' }, note: '' }), refused(400));
    await assert.rejects(b('POST', '/api/requests', { subject: 'אישור', action: 'מחיקה', targetId: locked.id, note: '' }), refused(400));
    await assert.rejects(a('POST', `/api/requests/${lockedAsk.id}/approve`), refused(403));
    await admin('POST', `/api/requests/${lockedAsk.id}/approve`);
    assert.equal((await findEvent(locked.id)).title, 'נעול שונה');

    // The same event in the מסגרת above: refused as a twin first; the "כפילות" request goes to an administrator.
    const twin = await a('POST', '/api/events', event(A.id, { title: 'כפול' }));
    const copy = { ...event(B.id), title: 'כפול', startDate: twin.startDate, endDate: twin.endDate };
    await assert.rejects(b('POST', '/api/events', copy), (error: any) => refused(409)(error) && error.ancestor === true);
    const dup = await b('POST', '/api/requests', { subject: 'כפילות', action: 'הוספה', changes: copy, note: '' });
    assert.deepEqual([dup.subject, dup.steps], ['כפילות', undefined]);
    assert.equal(await requestOf(a, dup.id), undefined);
    await admin('POST', `/api/requests/${dup.id}/approve`);
    assert.ok(await findEvent(dup.targetId));
  });

  test('no approval needed: the request is refused; removing the flag leaves pending requests to be decided', async () => {
    await assert.rejects(a('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(B.id), note: '' }), refused(400));
    await assert.rejects(c('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(C.id), note: '' }), refused(400));
    const asked = await b('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(B.id), note: '' });
    await admin('PUT', `/api/units/${B.id}/approval`, { needsApproval: false });
    try {
      // Saved directly now; the pending one stays, and is still decided by the parent.
      await b('POST', '/api/events', event(B.id));
      assert.equal((await requestOf(a, asked.id)).canDecide, true);
      await a('POST', `/api/requests/${asked.id}/approve`);
      assert.ok(await findEvent(asked.targetId));
    } finally {
      await admin('PUT', `/api/units/${B.id}/approval`, { needsApproval: true });
    }
  });

  test('saved in the files, kept by a backup and its restore; old units without the field need nothing', async () => {
    const asked = await b('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', changes: event(B.id), note: '' });
    const files = await fs.readdir(site.dataDir!);
    const texts = await Promise.all(files.filter((name) => name.startsWith('calendar-')).map((name) => fs.readFile(path.join(site.dataDir!, name), 'utf8')));
    const stored = texts.map((text) => { try { return JSON.parse(text); } catch { return {}; } })
      .flatMap((content) => content.requests ?? []).find((request: any) => request.id === asked.id);
    assert.deepEqual(stored.steps, [{ unitId: A.id, kinds: ['unit'] }]);
    assert.equal(stored.stepNote, undefined, 'the step note is never saved');
    // A backup and its restore.
    await admin('POST', '/api/backups');
    const backup = (await admin.reopen()('GET', '/api/backups')).find((candidate: any) => candidate.label === 'גיבוי ידני');
    await admin('PUT', `/api/units/${B.id}/approval`, { needsApproval: false });
    await admin('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    const fresh = site.visitor();
    await fresh.login('bbb');
    assert.equal((await fresh('GET', '/api/units')).find((unit: any) => unit.id === B.id).needsApproval, true);
    assert.deepEqual((await fresh('GET', '/api/requests')).find((request: any) => request.id === asked.id).steps, [{ unitId: A.id, kinds: ['unit'] }]);
    // The health check finds nothing wrong in them.
    assert.deepEqual((await admin.reopen()('GET', '/api/diagnostics/health')).findings, []);
    // A unit saved before the field existed (none in the file): no approval.
    const settingsFile = path.join(site.dataDir!, 'calendar-settings.txt');
    const settings = JSON.parse(await fs.readFile(settingsFile, 'utf8'));
    const unit = settings.units.find((candidate: any) => candidate.id === B.id);
    delete unit.needsApproval;
    await fs.writeFile(settingsFile, JSON.stringify(settings));
    const reread = site.visitor();
    await reread.login('bbb');
    await reread('POST', '/api/events', event(B.id));
    await admin.reopen()('PUT', `/api/units/${B.id}/approval`, { needsApproval: true });
  });

  test('the Excel units sheet has a yes/no column "דורשת אישור", last', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.reopen().backend!.exportFile(new URLSearchParams()));
    const sheet = workbook.getWorksheet('מסגרות')!;
    const headers = sheet.getRow(1).values as string[];
    const column = headers.indexOf('דורשת אישור');
    assert.equal(column, headers.length - 1);
    const rows = new Map<string, unknown>();
    sheet.eachRow((row, number) => {
      if (number > 1) rows.set(String(row.getCell(headers.indexOf('מזהה')).value), row.getCell(column).value);
    });
    assert.deepEqual([rows.get(B.id), rows.get(A.id)], ['כן', 'לא']);
  });

  test('stepNote for old requests and edge cases', () => {
    const data = { units: [{ id: 'P', name: 'אב', parentId: '', color: '#000000', order: 1, icon: '' }], users: [] as any[] };
    assert.equal(stepNote({}, data), '');
    assert.equal(stepNote({ steps: [{ unitId: 'P', kinds: ['unit'] }], step: 0 }, data), 'ממתין לאישור מנהל מערכת');
    assert.equal(
      stepNote({ steps: [{ unitId: 'GONE', kinds: ['block'], approvedBy: 'u' }, { unitId: '', kinds: ['unit'] }], step: 1 }, data),
      'אושר במסגרת שנמחקה, ממתין לאישור מנהל מערכת (שלב 2 מתוך 2)',
    );
  });

  test('the screens: who may tick the box, and whether a new request replaces a pending one', () => {
    const units = [
      { id: 'R', parentId: '' }, { id: 'A', parentId: 'R' }, { id: 'B', parentId: 'A' }, { id: 'T', parentId: '' },
    ].map((unit) => ({ name: unit.id, color: '#000000', order: 1, icon: '', ...unit }));
    const ed = (unitId: string) => ({ role: EDITOR, unitId });
    assert.deepEqual(['R', 'A', 'B', 'T'].map((id) => mayMarkUnit(ed('R'), units, id)), [false, true, true, false]);
    assert.deepEqual(['R', 'A', 'B'].map((id) => mayMarkUnit(ed('A'), units, id)), [false, false, false]);
    assert.deepEqual(['R', 'T', 'GONE'].map((id) => mayMarkUnit({ role: 'מנהל מערכת', unitId: '' }, units, id)), [true, true, false]);
    const request = (changes: Record<string, unknown>) => ({ subject: 'אישור', targetId: 'E1', status: 'ממתינה', user: 'bbb', ...changes }) as any;
    assert.equal(hasPendingApproval([request({})], 'E1', 'bbb'), true);
    for (const other of [{ user: 'ccc' }, { status: 'אושרה' }, { subject: 'חסימה' }, { targetId: 'E2' }]) {
      assert.equal(hasPendingApproval([request(other)], 'E1', 'bbb'), false);
    }
    assert.equal(hasPendingApproval([request({})], undefined, 'bbb'), false);
    // The approval question says so; a drag or a restore into blocked dates asks it when approval is needed too.
    assert.equal(approvalQuestion([request({})], 'E1', 'bbb'), `${REPLACES_PENDING}\n${ASK_APPROVAL}`);
    assert.equal(approvalQuestion([request({ user: 'ccc' })], 'E1', 'bbb'), ASK_APPROVAL);
    const block = 'התאריכים חסומים להוספת מופעים בגלל "כנס" (מסגרת אגף).';
    assert.equal(pastBlockQuestion(block, true, ASK_APPROVAL, 'להזזה'), `${block}\n${ASK_APPROVAL}`);
    assert.equal(pastBlockQuestion(block, false, ASK_APPROVAL, 'להזזה'), `${block}\nלשלוח בקשה להזזה למסגרת שקבעה את החסימה?`);
    assert.equal(pastBlockQuestion(block, false, ASK_APPROVAL, 'לשחזור'), `${block}\nלשלוח בקשה לשחזור למסגרת שקבעה את החסימה?`);
  });
});
