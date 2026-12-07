// "למי מוצג" (SharePoint version, package B): three levels instead of the "מופע פנימי" box -
// internal (the event's מסגרת and those beneath it), the parent level (the whole group: the event's
// top מסגרת and everything beneath it, at any depth; `audience: 'parent'`; user, 25.11) and everyone. On screen (10.11): "מקומי",
// "משותף" and "ציבורי (כולם)" - and an internal event of a top מסגרת is "משותף". Anyone else sees a
// local event only with the tick "מקומי" of the "סיווג" button (local=1) and a shared one only with
// its tick "משותף" (shared=1); internal=1 (old links) is both. The parent level needs approval in a marked
// מסגרת like a regular event; internal keeps its exemption. A parent-level event needs a מסגרת above.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import fs from 'node:fs/promises';
import path from 'node:path';
import { approvalSteps, NeedsApprovalError } from '../client/src/files/approval.ts';
import { fileOf } from '../client/src/files/database.ts';
import { recordChange } from '../client/src/files/rules.ts';
import { AUDIENCE_REQUIRED, audienceMark, audienceName, audienceShown, type ShownOthers, shownLevel } from '../client/src/audience.ts';
import { requestLevel, shownChanges } from '../client/src/requestsList.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';

const needsApproval = (error: any) => error instanceof NeedsApprovalError && error.status === 403;
const audienceRequired = (error: any) => refused(400)(error) && error.message === AUDIENCE_REQUIRED;

describe('למי מוצג (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  // The tree: הארגון (U-ROOT) > אגף (A) > מחלקה (B) > צוות (C); A > מחלקה ב (D) > צוות ב (D2);
  // הארגון > אגף ב (E). Another group: אגף אחר (X), a top מסגרת > מחלקה אחרת (X2).
  let A: any;
  let B: any;
  let C: any;
  let D: any;
  let D2: any;
  let E: any;
  let X: any;
  let X2: any;
  const users: Record<string, Api> = {};
  let day = 0;
  const dates = () => {
    day += 1;
    const date = new Date(Date.UTC(2032, 0, 1 + day * 2)).toISOString().slice(0, 10);
    return { startDate: date, endDate: date };
  };
  const event = (unitId: string, extra: Record<string, unknown> = {}) => ({ title: `מופע ${day + 1}`, ...dates(), unitId, categoryId: 'C-EVENT', ...extra });
  const seen = async (api: Api, id: string, query = '') =>
    (await api.reopen()('GET', `/api/events?from=2032-01-01&to=2032-12-31${query}`)).some((candidate: any) => candidate.id === id);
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
    C = await admin('POST', '/api/units', { name: 'צוות', parentId: B.id });
    D = await admin('POST', '/api/units', { name: 'מחלקה ב', parentId: A.id });
    D2 = await admin('POST', '/api/units', { name: 'צוות ב', parentId: D.id });
    E = await admin('POST', '/api/units', { name: 'אגף ב', parentId: 'U-ROOT' });
    X = await admin('POST', '/api/units', { name: 'אגף אחר', parentId: '' });
    X2 = await admin('POST', '/api/units', { name: 'מחלקה אחרת', parentId: X.id });
    await editor('root', 'U-ROOT');
    await editor('aaa', A.id);
    await editor('bbb', B.id);
    await editor('ccc', C.id);
    await editor('ddd', D.id);
    await editor('dd2', D2.id);
    await editor('eee', E.id);
    await editor('xxx', X.id);
    await editor('xx2', X2.id);
  });
  after(() => site.close());

  test('a parent-level event is shown to the whole group of its top מסגרת; others only with the filter', async () => {
    const shown = await users.bbb('POST', '/api/events', event(B.id, { title: 'לאגף', audience: 'parent' }));
    assert.equal(shown.audience, 'parent');
    assert.equal(shown.internal, false);
    const who = async (id: string, query = '') => {
      const result: Record<string, boolean> = {};
      for (const [name, api] of Object.entries(users)) result[name] = await seen(api, id, query);
      result.visitor = await seen(site.visitor(), id, query);
      result.admin = await seen(admin, id, query);
      return result;
    };
    // The whole group (user, 25.11): own מסגרת, beneath it, the parent, the top מסגרת, a sibling
    // and its child, another branch under the same top: yes. Another top מסגרת and what is beneath
    // it, a visitor and an administrator without a מסגרת: no.
    const group = { root: true, aaa: true, bbb: true, ccc: true, ddd: true, dd2: true, eee: true, xxx: false, xx2: false, visitor: false, admin: false };
    assert.deepEqual(await who(shown.id), group);
    // Level 4 (צוות) and level 2 (אגף): the same whole group.
    const deep = await users.ccc('POST', '/api/events', event(C.id, { title: 'מהצוות', audience: 'parent' }));
    assert.deepEqual(await who(deep.id), group);
    const second = await users.aaa('POST', '/api/events', event(A.id, { title: 'מהאגף', audience: 'parent' }));
    assert.deepEqual(await who(second.id), group);
    // A level-3 event of the other group: only that group.
    const otherGroup = await users.xx2('POST', '/api/events', event(X2.id, { title: 'מהקבוצה האחרת', audience: 'parent' }));
    assert.deepEqual(await who(otherGroup.id), {
      root: false, aaa: false, bbb: false, ccc: false, ddd: false, dd2: false, eee: false, xxx: true, xx2: true, visitor: false, admin: false,
    });
    // With the "סיווג" tick "משותף" (or both, as old links say): everyone; "מקומי" alone: no change.
    assert.ok(Object.values(await who(shown.id, '&internal=1')).every(Boolean));
    assert.ok(Object.values(await who(shown.id, '&shared=1')).every(Boolean));
    assert.deepEqual(await who(shown.id, '&local=1'), await who(shown.id));

    // "מקומי" stays as it was: the מסגרת and those beneath it.
    const internal = await users.bbb('POST', '/api/events', event(B.id, { title: 'פנימי', internal: true, audience: 'parent' }));
    assert.equal(internal.internal, true);
    assert.equal(internal.audience, undefined, 'never both');
    assert.deepEqual(await who(internal.id), {
      root: false, aaa: false, bbb: true, ccc: true, ddd: false, dd2: false, eee: false, xxx: false, xx2: false, visitor: false, admin: false,
    });
    // Only the "סיווג" tick "מקומי" shows it to the others.
    assert.ok(Object.values(await who(internal.id, '&local=1')).every(Boolean));
    assert.deepEqual(await who(internal.id, '&shared=1'), await who(internal.id));
    // "ציבורי (כולם)": everyone.
    const all = await users.bbb('POST', '/api/events', event(B.id, { title: 'לכולם' }));
    assert.equal(all.audience, undefined);
    assert.ok(Object.values(await who(all.id)).every(Boolean));

    // Recent changes and the event's history follow the same rule (by the event as it is).
    const inChanges = async (api: Api, query = '') =>
      (await api.reopen()('GET', `/api/changes${query}`)).some((change: any) => change.eventId === shown.id);
    assert.equal(await inChanges(users.ddd), true);
    assert.equal(await inChanges(users.eee), true);
    assert.equal(await inChanges(users.xxx), false);
    assert.equal(await inChanges(users.root), true);
    assert.equal(await inChanges(site.visitor()), false);
    assert.equal(await inChanges(site.visitor(), '?internal=1'), true);
    assert.equal(await inChanges(site.visitor(), '?shared=1'), true);
    assert.equal(await inChanges(site.visitor(), '?local=1'), false);
    assert.equal((await users.xxx.reopen()('GET', `/api/events/${shown.id}/history?shared=1`)).length, 1);
    assert.equal((await users.xxx.reopen()('GET', `/api/events/${shown.id}/history?local=1`)).length, 0);
    assert.equal((await users.dd2.reopen()('GET', `/api/events/${shown.id}/history`)).length, 1);
    assert.equal((await users.root.reopen()('GET', `/api/events/${shown.id}/history`)).length, 1);
    assert.equal((await users.xxx.reopen()('GET', `/api/events/${shown.id}/history`)).length, 0);
    // The change log keeps the level, so that a deleted event's entries are shown the same way.
    await users.bbb.reopen()('DELETE', `/api/events/${shown.id}`);
    assert.equal(await inChanges(users.ddd), true);
    assert.equal(await inChanges(users.xxx), false);
    const logged = (await users.ddd.reopen()('GET', '/api/changes')).filter((change: any) => change.eventId === shown.id);
    assert.ok(logged.every((change: any) => change.audience === 'parent'));
  });

  test('the rule on its own: every direction, and a מסגרת with no מסגרת above', () => {
    // R > A > B > C; A > D > D2; R > X. Another group: Y > Y1 > Y2.
    const units = [
      { id: 'R', parentId: '' }, { id: 'A', parentId: 'R' }, { id: 'B', parentId: 'A' }, { id: 'C', parentId: 'B' },
      { id: 'D', parentId: 'A' }, { id: 'D2', parentId: 'D' }, { id: 'X', parentId: 'R' },
      { id: 'Y', parentId: '' }, { id: 'Y1', parentId: 'Y' }, { id: 'Y2', parentId: 'Y1' },
    ].map((unit) => ({ ...unit, name: unit.id === 'A' ? 'אגף' : unit.id === 'R' ? 'פיקוד' : unit.id, color: '#000000', order: 1, icon: '' }));
    const parent = { unitId: 'B', internal: false, audience: 'parent' as const };
    const shownTo = (event: any, showAll: boolean | ShownOthers = false) =>
      ['R', 'A', 'B', 'C', 'D', 'D2', 'X', 'Y', 'Y1', 'Y2', ''].filter((unitId) => audienceShown(event, unitId || undefined, units, showAll));
    const group = ['R', 'A', 'B', 'C', 'D', 'D2', 'X'];
    // Shared, at levels 2, 3 and 4: the whole group of R - above, beneath, sibling branches - and
    // not the other group.
    assert.deepEqual(shownTo(parent), group);
    assert.deepEqual(shownTo({ unitId: 'C', audience: 'parent' }), group);
    assert.deepEqual(shownTo({ unitId: 'D2', audience: 'parent' }), group);
    assert.deepEqual(shownTo({ unitId: 'A', audience: 'parent' }), group);
    assert.deepEqual(shownTo({ unitId: 'Y2', audience: 'parent' }), ['Y', 'Y1', 'Y2']);
    assert.deepEqual(shownTo(parent, true), ['R', 'A', 'B', 'C', 'D', 'D2', 'X', 'Y', 'Y1', 'Y2', '']);
    assert.deepEqual(shownTo(parent, { local: true, shared: false }), group);
    assert.deepEqual(shownTo(parent, { local: false, shared: true }), ['R', 'A', 'B', 'C', 'D', 'D2', 'X', 'Y', 'Y1', 'Y2', '']);
    // Local: unchanged - its own מסגרת and those beneath it.
    assert.deepEqual(shownTo({ unitId: 'B', internal: true }), ['B', 'C']);
    assert.deepEqual(shownTo({ unitId: 'Y1', internal: true }), ['Y1', 'Y2']);
    assert.deepEqual(shownTo({ unitId: 'B' }), ['R', 'A', 'B', 'C', 'D', 'D2', 'X', 'Y', 'Y1', 'Y2', '']);
    // A top מסגרת (or one moved to the top): shown as an internal event.
    assert.equal(shownLevel({ unitId: 'R', audience: 'parent' }, units), 'internal');
    assert.deepEqual(shownTo({ unitId: 'R', audience: 'parent' }), group);
    assert.deepEqual(shownTo({ unitId: 'X', audience: 'parent' }), group);
    // A layer's event is everyone's.
    assert.equal(shownLevel({ unitId: '', layerId: 'L1', audience: 'parent' }, units), 'all');
    // In words, and the marks.
    assert.deepEqual([audienceName({ unitId: 'B', internal: true }, units), audienceName(parent, units), audienceName({ unitId: 'B' }, units)], ['מקומי', 'משותף', 'ציבורי (כולם)']);
    // The marks name the top מסגרת of the group, at any level.
    assert.deepEqual(audienceMark(parent, units), { className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה" });
    assert.deepEqual(audienceMark({ unitId: 'C', audience: 'parent' }, units), { className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה" });
    assert.deepEqual(audienceMark({ unitId: 'A', audience: 'parent' }, units), { className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה" });
    assert.deepEqual(audienceMark({ unitId: 'B', internal: true }, units), { className: 'internal-mark', label: "מופע מקומי – מוצג למסגרת 'B' ולמסגרות שמתחתיה" });
    // A top מסגרת's own branch (internal, or the parent level left by a move to the top): "משותף".
    assert.deepEqual(audienceMark({ unitId: 'R', audience: 'parent' }, units), { className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה" });
    assert.deepEqual(audienceMark({ unitId: 'R', internal: true }, units), { className: 'parent-mark', label: "מופע משותף – מוצג למסגרת 'פיקוד' ולמסגרות שמתחתיה" });
    assert.equal(audienceName({ unitId: 'R', internal: true }, units), 'משותף');
    assert.equal(audienceMark({ unitId: 'B' }, units), null);
  });

  test('approval in a marked מסגרת: the parent level needs it like a regular event, "פנימי" both ways does not', async () => {
    const M = await admin('POST', '/api/units', { name: 'מסומנת', parentId: A.id });
    const N = await admin('POST', '/api/units', { name: 'לא מסומנת', parentId: A.id });
    await admin('PUT', `/api/units/${M.id}/approval`, { needsApproval: true });
    const m = await editor('mmm', M.id);
    const n = await editor('nnn', N.id);
    // New: "פנימי" saves; the parent level and "כולם" need approval.
    const internal = await m('POST', '/api/events', event(M.id, { internal: true }));
    await assert.rejects(m.reopen()('POST', '/api/events', event(M.id, { audience: 'parent' })), needsApproval);
    await assert.rejects(m.reopen()('POST', '/api/events', event(M.id)), needsApproval);
    // פנימי -> parent: needs approval; פנימי -> פנימי: not.
    await assert.rejects(m.reopen()('PUT', `/api/events/${internal.id}`, { internal: false, audience: 'parent', version: internal.version }), needsApproval);
    const renamed = await m.reopen()('PUT', `/api/events/${internal.id}`, { title: 'פנימי בשם חדש', version: internal.version });
    assert.equal(renamed.internal, true);
    // parent -> parent: needs approval.
    const byAdmin = await admin('POST', '/api/events', event(M.id, { audience: 'parent' }));
    await assert.rejects(m.reopen()('PUT', `/api/events/${byAdmin.id}`, { title: 'שם חדש', version: byAdmin.version }), needsApproval);
    // The editor above saves directly.
    await users.aaa.reopen()('PUT', `/api/events/${byAdmin.id}`, { title: 'שם חדש', version: byAdmin.version });
    // An unmarked מסגרת: none.
    const free = await n('POST', '/api/events', event(N.id, { audience: 'parent' }));
    assert.equal(free.audience, 'parent');

    // Sent for approval: the request keeps the level, the approver sees it, and the event gets it.
    const asked = await m.reopen()('POST', '/api/requests', {
      subject: 'אישור', action: 'הוספה', note: '', changes: { ...event(M.id, { title: 'לאישור' }), internal: false, audience: 'parent' },
    });
    assert.equal(asked.changes.audience, 'parent');
    assert.deepEqual(shownChanges(asked, true).filter((key) => ['internal', 'audience'].includes(key)), ['audience']);
    const units = await admin('GET', '/api/units');
    assert.equal(requestLevel(asked, 'after', units), 'משותף');
    await users.aaa.reopen()('POST', `/api/requests/${asked.id}/approve`, {});
    const made = (await admin.reopen()('GET', '/api/events?internal=1')).find((candidate: any) => candidate.title === 'לאישור');
    assert.equal(made.audience, 'parent');
    assert.equal(made.internal, false);

    // A change of level only, sent for approval: one field, "למי מוצג", before and after.
    const change = await m.reopen()('POST', '/api/requests', {
      subject: 'אישור', action: 'עדכון', targetId: renamed.id, note: '', changes: { ...renamed, internal: false, audience: 'parent' },
    });
    assert.deepEqual(change.changes, { internal: false, audience: 'parent' });
    assert.deepEqual(change.before, { internal: true, audience: '' });
    assert.deepEqual(shownChanges(change, true), ['audience']);
    assert.deepEqual([requestLevel(change, 'before', units), requestLevel(change, 'after', units)], ['מקומי', 'משותף']);
    // The server version's list keeps the box as it was.
    assert.deepEqual(shownChanges(change), ['internal', 'audience']);
    // Requests made before the levels: `internal` alone.
    const old = { unitId: M.id, changes: { internal: false }, before: { internal: true } };
    assert.deepEqual([requestLevel(old, 'before', units), requestLevel(old, 'after', units)], ['מקומי', 'ציבורי (כולם)']);
  });

  test('a place of the list still needs its מסגרת, whatever the level', () => {
    const units = [{ id: 'R', parentId: '' }, { id: 'A', parentId: 'R' }, { id: 'B', parentId: 'A' }, { id: 'P', parentId: 'R' }]
      .map((unit) => ({ ...unit, name: unit.id, color: '#000000', order: 1, icon: '' }));
    const locations = [{ id: 'L1', name: 'אולם', unitId: 'P', order: 1 }];
    const user = { role: EDITOR, unitId: 'B' };
    for (const level of [{ internal: true }, { internal: false, audience: 'parent' as const }, { internal: false }]) {
      assert.deepEqual(approvalSteps(user, units, null, { unitId: 'B', locationId: 'L1', ...level }, locations), [{ unitId: 'P', kinds: ['location'] }]);
    }
  });

  test('a parent-level event needs a מסגרת above: refused at the top, kept when its מסגרת is moved there', async () => {
    // New, or moved, to a top מסגרת with the parent level: the level must be chosen again.
    await assert.rejects(admin.reopen()('POST', '/api/events', event('U-ROOT', { audience: 'parent' })), audienceRequired);
    const low = await admin.reopen()('POST', '/api/events', event(C.id, { audience: 'parent' }));
    await assert.rejects(admin.reopen()('PUT', `/api/events/${low.id}`, { unitId: 'U-ROOT', version: low.version }), audienceRequired);
    // Moved elsewhere with a מסגרת above: the level stays (shown to the new מסגרת's whole group).
    const moved = await admin.reopen()('PUT', `/api/events/${low.id}`, { unitId: D2.id, version: low.version });
    assert.equal(moved.audience, 'parent');
    assert.equal(await seen(users.ddd, moved.id), true);
    assert.equal(await seen(users.bbb, moved.id), true);
    assert.equal(await seen(users.xxx, moved.id), false);
    // Moved into the other group: shown there only.
    const across = await admin.reopen()('PUT', `/api/events/${low.id}`, { unitId: X2.id, version: moved.version });
    assert.equal(await seen(users.xxx, across.id), true);
    assert.equal(await seen(users.bbb, across.id), false);
    const top = await admin.reopen()('PUT', `/api/events/${low.id}`, { unitId: 'U-ROOT', internal: true, audience: '', version: across.version });
    assert.deepEqual([top.internal, top.audience], [true, undefined]);
    // Through a request too.
    await assert.rejects(users.root.reopen()('POST', '/api/requests', {
      subject: 'אישור', action: 'הוספה', note: '', changes: event('U-ROOT', { audience: 'parent' }),
    }), audienceRequired);

    // A whole מסגרת moved to the top by an administrator: its parent-level events are shown as
    // internal ones, may still be dragged, and still need approval when it is marked.
    const T = await admin.reopen()('POST', '/api/units', { name: 'תעבור', parentId: A.id });
    const t = await editor('ttt', T.id);
    const left = await t('POST', '/api/events', event(T.id, { audience: 'parent' }));
    assert.equal(await seen(users.ddd, left.id), true);
    await admin.reopen()('PUT', `/api/units/${T.id}`, { parentId: '' });
    assert.equal(await seen(users.ddd, left.id), false);
    assert.equal(await seen(users.aaa, left.id), false);
    assert.equal(await seen(t, left.id), true);
    assert.equal(await seen(users.ddd, left.id, '&internal=1'), true);
    // Now "משותף" (its own branch): the shared box shows it, the local one does not.
    assert.equal(await seen(users.ddd, left.id, '&shared=1'), true);
    assert.equal(await seen(users.ddd, left.id, '&local=1'), false);
    const dragged = await t.reopen()('PUT', `/api/events/${left.id}`, { ...dates(), version: left.version });
    assert.equal(dragged.audience, 'parent');
    // Saving it as it is keeps it; the form asks for a level again (see EventForm).
    const kept = await t.reopen()('PUT', `/api/events/${left.id}`, { title: 'נשאר', internal: false, audience: 'parent', version: dragged.version });
    assert.equal(kept.audience, 'parent');
    await admin.reopen()('PUT', `/api/units/${T.id}/approval`, { needsApproval: true });
    await assert.rejects(t.reopen()('PUT', `/api/events/${left.id}`, { ...dates(), version: kept.version }), needsApproval);
  });

  test("a layer's event has no level", async () => {
    const layer = await admin.reopen()('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
    const made = await admin.reopen()('POST', '/api/events', { ...event('', { layerId: layer.id }), audience: 'parent' });
    assert.deepEqual([made.internal, made.audience], [false, undefined]);
    const changed = await admin.reopen()('PUT', `/api/events/${made.id}`, { audience: 'parent', version: made.version });
    assert.equal(changed.audience, undefined);
    const own = await admin.reopen()('POST', '/api/events', event(B.id, { audience: 'parent' }));
    const intoLayer = await admin.reopen()('PUT', `/api/events/${own.id}`, { layerId: layer.id, unitId: '', version: own.version });
    assert.deepEqual([intoLayer.internal, intoLayer.audience], [false, undefined]);
    assert.equal(await seen(users.xxx, intoLayer.id), true);
  });

  test('the change log: one field, "למי מוצג"; a locked event asked to change level', async () => {
    const base = await admin.reopen()('POST', '/api/events', event(B.id, { title: 'ביומן' }));
    const changedFields = async () =>
      (await admin.reopen()('GET', '/api/changes?internal=1')).find((change: any) => change.eventId === base.id).changed;
    const toParent = await admin.reopen()('PUT', `/api/events/${base.id}`, { internal: false, audience: 'parent', version: base.version });
    assert.deepEqual(await changedFields(), ['למי מוצג']);
    const toInternal = await admin.reopen()('PUT', `/api/events/${base.id}`, { internal: true, audience: 'parent', version: toParent.version });
    assert.deepEqual([toInternal.internal, toInternal.audience], [true, undefined]);
    assert.deepEqual(await changedFields(), ['למי מוצג']);
    // The same level sent again: nothing changed.
    await admin.reopen()('PUT', `/api/events/${base.id}`, { title: 'ביומן 2', internal: true, audience: '', version: toInternal.version });
    assert.deepEqual(await changedFields(), ['כותרת']);
    // On its own: "פנימי" -> "פנימי" with a stray parent level is no change.
    const data: any = { changes: [], users: [] };
    recordChange(data, 'admin', 'עדכון', { ...base, internal: true }, { ...base, internal: true, audience: 'parent' });
    recordChange(data, 'admin', 'עדכון', { ...base }, { ...base, audience: 'parent' });
    assert.deepEqual(data.changes.map((entry: any) => entry.changed), [[], ['למי מוצג']]);
    assert.deepEqual(data.changes.map((entry: any) => entry.audience), [undefined, 'parent']);

    // A locked event: asking only for another level is a change of that field.
    const locked = await admin.reopen()('POST', '/api/events', event(B.id, { title: 'נעול', locked: true }));
    const request = await users.bbb.reopen()('POST', '/api/requests', {
      subject: 'מופע', action: 'עדכון', targetId: locked.id, note: '', changes: { ...locked, audience: 'parent' },
    });
    assert.deepEqual(request.changes, { audience: 'parent' });
    await admin.reopen()('POST', `/api/requests/${request.id}/approve`, {});
    assert.equal((await admin.reopen()('GET', `/api/events/${locked.id}`)).audience, 'parent');
  });

  test('Excel: a "סוג מופע" column in words, read back by an import', async () => {
    const internal = await admin.reopen()('POST', '/api/events', event(C.id, { title: 'אקסל פנימי', internal: true }));
    await admin.reopen()('POST', '/api/events', event(C.id, { title: 'אקסל למחלקה', audience: 'parent' }));
    await admin.reopen()('POST', '/api/events', event(C.id, { title: 'אקסל לכולם' }));
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.reopen().backend!.exportFile({ from: internal.startDate, to: '2099-12-31', units: [C.id], layers: [] }));
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    assert.equal(headers.indexOf('סוג מופע'), 8);
    assert.ok(!headers.includes('פנימי') && !headers.includes('למי מוצג'));
    const levels = new Map<string, unknown>();
    sheet.eachRow((row, number) => {
      if (number > 1) levels.set(String(row.getCell(1).value), row.getCell(8).value);
    });
    assert.deepEqual([levels.get('אקסל פנימי'), levels.get('אקסל למחלקה'), levels.get('אקסל לכולם')], ['מקומי', 'משותף', 'ציבורי (כולם)']);

    // Back in as new rows: the level is read from the column.
    sheet.addRow(['מיובא למחלקה', '10/06/2032', '', '', '', 'הארגון / אגף / מחלקה / צוות', 'אירוע', 'משותף']);
    const report = await admin.reopen().backend!.importFile((await workbook.xlsx.writeBuffer()) as ArrayBuffer, false);
    assert.equal(report.added, 1);
    const imported = (await admin.reopen()('GET', '/api/events?internal=1')).find((candidate: any) => candidate.title === 'מיובא למחלקה');
    assert.deepEqual([imported.internal, imported.audience], [false, 'parent']);
  });

  test('old files: events without the field are shown by "internal" alone', async () => {
    const plain = await admin.reopen()('POST', '/api/events', event(C.id, { title: 'ישן' }));
    const hidden = await admin.reopen()('POST', '/api/events', event(C.id, { title: 'ישן פנימי', internal: true }));
    const file = path.join(site.dataDir!, fileOf({ unitId: C.id }, await admin.reopen()('GET', '/api/units')));
    const content = JSON.parse(await fs.readFile(file, 'utf8'));
    content.events = content.events.map((candidate: any) => {
      if (candidate.id !== plain.id && candidate.id !== hidden.id) return candidate;
      const { audience, ...rest } = candidate;
      return candidate.id === plain.id ? (({ internal, ...older }) => older)(rest) : rest;
    });
    await fs.writeFile(file, JSON.stringify(content));
    assert.equal(await seen(users.xxx, plain.id), true);
    assert.equal(await seen(users.xxx, hidden.id), false);
    assert.equal(await seen(users.ccc, hidden.id), true);
    const edited = await admin.reopen()('PUT', `/api/events/${plain.id}`, { title: 'ישן שעודכן', version: plain.version });
    assert.equal(edited.audience, undefined);
  });
});

describe('למי מוצג: saves made again after a missed read-back (SharePoint version)', () => {
  test('a parent-level event added and changed once each', async () => {
    const lib = await library();
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: wing.id });
      const events = (name: string) => (name.startsWith('calendar-events-'));
      const made = await withMissedCheck(admin, () => admin('POST', '/api/events', {
        title: 'פעם אחת', startDate: '2032-03-01', endDate: '2032-03-01', unitId: team.id, categoryId: 'C-EVENT', audience: 'parent',
      }), { file: events });
      const all = async () => (await lib.browser()('GET', '/api/events?internal=1')).filter((candidate: any) => candidate.title === 'פעם אחת');
      assert.equal((await all()).length, 1);
      assert.equal((await all())[0].audience, 'parent');
      await withMissedCheck(admin, () => admin('PUT', `/api/events/${made.id}`, { internal: true, audience: '', version: made.version }), { file: events });
      const [after] = await all();
      assert.deepEqual([after.internal, after.audience, after.version], [true, undefined, made.version + 1]);
    } finally {
      await lib.close();
    }
  });
});
