// Places of the list (SharePoint version, package B stage B3): managed by administrators and by
// editors of a top מסגרת (for the מסגרות of their branch); a category that needs a place; a place
// of the list needs both times and always the approval of the מסגרת responsible for it (merged with
// the step of the מסגרת above when it is the same מסגרת); a warning when the place is taken at
// that time; deleting a place; a מסגרת responsible for one cannot be deleted; Excel; the files,
// backups, old files and the health check; saves made again.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import fs from 'node:fs/promises';
import path from 'node:path';
import { approvalSteps, NeedsApprovalError } from '../client/src/files/approval.ts';
import { decode, decodeSettings } from '../client/src/files/dataDecode.ts';
import { deleteLocationWarning, LOCATION_NEEDS_HOURS, LOCATION_REQUIRED, locationProblem, overlaps, stretchOf } from '../client/src/locationRules.ts';
import { shownChanges } from '../client/src/requestsList.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';

const needsApproval = (error: any) => error instanceof NeedsApprovalError && error.status === 403;
const refusedWith = (status: number, message: string | RegExp) => (error: any) =>
  refused(status)(error) && (typeof message === 'string' ? error.message === message : message.test(error.message));

describe('places of the list (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** Editor of the top מסגרת T1. */
  let t1: Api;
  /** Editor of S1 (beneath T1), responsible for the place "אולם". */
  let s1: Api;
  /** Editor of S1a (beneath S1). */
  let s1a: Api;
  /** Editor of the top מסגרת T2 (another branch). */
  let t2: Api;
  /** Editor of S2 (beneath T2). */
  let s2: Api;
  let T1: any;
  let S1: any;
  let S1a: any;
  let T2: any;
  let S2: any;
  /** A category that needs a place. */
  let room: any;
  /** "אולם", of S1; "חדר 2", of T2. */
  let hall: any;
  let room2: any;
  let day = 0;
  /** A day of its own for each event, so that the tests do not meet. */
  const date = () => {
    day += 1;
    return new Date(Date.UTC(2031, 0, 1 + day * 3)).toISOString().slice(0, 10);
  };
  const booking = (unitId: string, extra: Record<string, unknown> = {}) => {
    const startDate = date();
    return {
      title: `הזמנה ${day}`, startDate, endDate: startDate, startTime: '10:00', endTime: '12:00', unitId, categoryId: room.id,
      locationId: hall.id, location: '', ...extra,
    };
  };
  const events = async () => admin.reopen()('GET', '/api/events?internal=1');
  const findEvent = async (id: string) => (await events()).find((candidate: any) => candidate.id === id);
  const requestOf = async (api: Api, id: string) => (await api.reopen()('GET', '/api/requests')).find((request: any) => request.id === id);
  const ask = (api: Api, action: string, extra: Record<string, unknown>) => api.reopen()('POST', '/api/requests', { subject: 'אישור', action, note: '', ...extra });
  const editor = async (username: string, unitId: string) => {
    await admin('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId });
    const api = site.visitor();
    await api.login(username);
    return api;
  };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    T1 = await admin('POST', '/api/units', { name: 'עליונה 1', parentId: '' });
    S1 = await admin('POST', '/api/units', { name: 'מחלקה 1', parentId: T1.id });
    S1a = await admin('POST', '/api/units', { name: 'צוות 1', parentId: S1.id });
    T2 = await admin('POST', '/api/units', { name: 'עליונה 2', parentId: '' });
    S2 = await admin('POST', '/api/units', { name: 'מחלקה 2', parentId: T2.id });
    t1 = await editor('ttt1', T1.id);
    s1 = await editor('sss1', S1.id);
    s1a = await editor('sss1a', S1a.id);
    t2 = await editor('ttt2', T2.id);
    s2 = await editor('sss2', S2.id);
    room = await admin('POST', '/api/categories', { name: 'חדרים', color: '#953800', needsLocation: true });
    hall = await t1('POST', '/api/locations', { name: 'אולם', unitId: S1.id });
    room2 = await t2('POST', '/api/locations', { name: 'חדר 2', unitId: T2.id });
  });
  after(() => site.close());

  test('who manages places: an administrator any; a top editor those of their branch; nobody else', async () => {
    assert.equal(hall.unitId, S1.id);
    // A top editor: their own top מסגרת and any beneath it, never another branch.
    const own = await t1('POST', '/api/locations', { name: 'מרפסת', unitId: T1.id });
    await assert.rejects(t1('POST', '/api/locations', { name: 'זר', unitId: S2.id }), refused(403));
    await assert.rejects(t1('PUT', `/api/locations/${own.id}`, { unitId: S2.id }), refused(403));
    await assert.rejects(t2('PUT', `/api/locations/${hall.id}`, { name: 'שלי' }), refused(403));
    await assert.rejects(t2('DELETE', `/api/locations/${hall.id}`), refused(403));
    await assert.rejects(t2('GET', `/api/locations/${hall.id}/usage`), refused(403));
    // An editor beneath a top מסגרת - not even for their own.
    await assert.rejects(s1('POST', '/api/locations', { name: 'שלי', unitId: S1.id }), refused(403));
    await assert.rejects(s1('PUT', `/api/locations/${hall.id}`, { name: 'אולם 2' }), refused(403));
    await assert.rejects(s1a('DELETE', `/api/locations/${own.id}`), refused(403));
    // Not logged in: may look at the list, not change it.
    const visitor = site.visitor();
    assert.ok((await visitor('GET', '/api/locations')).some((location: any) => location.id === hall.id));
    await assert.rejects(visitor('POST', '/api/locations', { name: 'אורח', unitId: T1.id }), refused(401));
    // Checks: name, uniqueness (regardless of spaces and case), an existing מסגרת, order.
    await assert.rejects(t1('POST', '/api/locations', { name: '', unitId: T1.id }), refusedWith(400, 'חובה למלא שם'));
    await assert.rejects(t1('POST', '/api/locations', { name: '  אולם ', unitId: T1.id }), refusedWith(400, 'השם כבר קיים'));
    await assert.rejects(admin('POST', '/api/locations', { name: 'חדש', unitId: 'U-NONE' }), refused(400));
    await assert.rejects(admin('POST', '/api/locations', { name: 'חדש', unitId: '' }), refused(400));
    await assert.rejects(admin('POST', '/api/locations', { name: 'חדש', unitId: T1.id, order: 'x' }), refused(400));
    // The top editor renames and reorders their own; an administrator moves it to another branch.
    assert.equal((await t1('PUT', `/api/locations/${own.id}`, { name: 'מרפסת גדולה', order: 0 })).order, 0);
    assert.equal((await admin('PUT', `/api/locations/${own.id}`, { unitId: S2.id })).unitId, S2.id);
    // Now it is the other branch's: t2 deletes it, t1 no longer may.
    await assert.rejects(t1.reopen()('DELETE', `/api/locations/${own.id}`), refused(403));
    await t2.reopen()('DELETE', `/api/locations/${own.id}`);
    // The list is in its order.
    const list = await admin.reopen()('GET', '/api/locations');
    assert.deepEqual(list.map((location: any) => location.name), ['אולם', 'חדר 2']);
  });

  test('a category that needs a place is set by an administrator only, and old categories need none', async () => {
    await assert.rejects(t1('PUT', `/api/categories/${room.id}`, { needsLocation: false }), refused(403));
    const plain = await admin('POST', '/api/categories', { name: 'רגילה', color: '#0a3069' });
    assert.equal(plain.needsLocation, undefined, 'saved without the field when not set');
    assert.equal((await admin('PUT', `/api/categories/${plain.id}`, { needsLocation: true })).needsLocation, true);
    // Kept when not sent; cleared leaves no field.
    assert.equal((await admin('PUT', `/api/categories/${plain.id}`, { name: 'רגילה 2' })).needsLocation, true);
    assert.equal((await admin('PUT', `/api/categories/${plain.id}`, { needsLocation: false })).needsLocation, undefined);
    await admin('DELETE', `/api/categories/${plain.id}`);
    const categories = await admin.reopen()('GET', '/api/categories');
    assert.equal(categories.find((category: any) => category.id === 'C-EVENT').needsLocation, undefined);
  });

  test('the place a category needs: on a new event, and on a change of category, place or מסגרת only', async () => {
    // None at all: refused, for an administrator too.
    await assert.rejects(admin('POST', '/api/events', booking(S1.id, { locationId: '', location: '' })), refusedWith(400, LOCATION_REQUIRED));
    await assert.rejects(admin('POST', '/api/events', booking(S1.id, { locationId: '', location: '   ' })), refusedWith(400, LOCATION_REQUIRED));
    // A place of the list without both times: refused (a whole day is not a booking).
    await assert.rejects(admin('POST', '/api/events', booking(S1.id, { startTime: '', endTime: '' })), refusedWith(400, LOCATION_NEEDS_HOURS));
    await assert.rejects(admin('POST', '/api/events', booking(S1.id, { endTime: '' })), refusedWith(400, LOCATION_NEEDS_HOURS));
    // "אחר": a place typed in, no times needed.
    const other = await s2('POST', '/api/events', booking(S2.id, { locationId: '', location: 'בחוץ', startTime: '', endTime: '' }));
    assert.equal(other.location, 'בחוץ');
    assert.equal(other.locationId, undefined, 'saved without the id');
    // At a place of the list: the id and the name.
    const booked = await admin('POST', '/api/events', booking(S1.id, { location: 'שם ישן' }));
    assert.equal(booked.locationId, hall.id);
    assert.equal(booked.location, 'אולם');
    // An event saved before the category needed a place keeps working: a change of its title is saved.
    const old = await s2('POST', '/api/events', { title: 'ישן', startDate: date(), unitId: S2.id, categoryId: 'C-EVENT' });
    await admin('PUT', '/api/categories/C-EVENT', { needsLocation: true });
    try {
      const renamed = await s2.reopen()('PUT', `/api/events/${old.id}`, { title: 'ישן 2', version: old.version });
      // ...but not a change of its מסגרת, or of its category to one that needs a place.
      await assert.rejects(t2.reopen()('PUT', `/api/events/${old.id}`, { unitId: T2.id, version: renamed.version }), refusedWith(400, LOCATION_REQUIRED));
      const moved = await s2.reopen()('PUT', `/api/events/${old.id}`, { categoryId: room.id, location: 'פה', version: renamed.version });
      assert.equal(moved.location, 'פה');
      // Its place removed: refused.
      await assert.rejects(s2.reopen()('PUT', `/api/events/${old.id}`, { location: '', version: moved.version }), refusedWith(400, LOCATION_REQUIRED));
    } finally {
      await admin.reopen()('PUT', '/api/categories/C-EVENT', { needsLocation: false });
    }
    // A booking whose times are taken off: refused.
    await assert.rejects(admin.reopen()('PUT', `/api/events/${booked.id}`, { startTime: '', endTime: '', version: booked.version }), refusedWith(400, LOCATION_NEEDS_HOURS));
    // Several days with times: one stretch, the end time before the start time is fine.
    const nights = booking(S1.id, { startTime: '22:00', endTime: '08:00' });
    nights.endDate = date();
    assert.equal((await admin.reopen()('POST', '/api/events', nights)).locationId, hall.id);
  });

  test('locationProblem (shared by the form and the rules): when it checks, and what', () => {
    const categories = [{ id: 'R', name: 'חדרים', color: '#000000', edgesOnly: false, colorsDay: false, needsLocation: true }, { id: 'P', name: 'רגילה', color: '#000000', edgesOnly: false, colorsDay: false }];
    const locations = [{ id: 'L1', name: 'אולם', unitId: 'U', order: 1 }];
    const event = (extra: Record<string, unknown> = {}) => ({ categoryId: 'R', unitId: 'U', layerId: '', location: '', startTime: '', endTime: '', ...extra });
    assert.equal(locationProblem(categories, locations, event()), LOCATION_REQUIRED);
    assert.equal(locationProblem(categories, locations, event({ location: 'בחוץ' })), '');
    assert.equal(locationProblem(categories, locations, event({ locationId: 'L1', location: 'אולם' })), LOCATION_NEEDS_HOURS);
    assert.equal(locationProblem(categories, locations, event({ locationId: 'L1', startTime: '10:00', endTime: '11:00' })), '');
    // A place of the list deleted since counts as none.
    assert.equal(locationProblem(categories, locations, event({ locationId: 'L-GONE' })), LOCATION_REQUIRED);
    // An existing event without a place: only a change of category, place or owner checks it.
    assert.equal(locationProblem(categories, locations, event({ title: 'x' }), event()), '');
    for (const changed of [{ categoryId: 'P' }, { unitId: 'V' }, { layerId: 'Y' }]) {
      const before = event(changed);
      assert.equal(locationProblem(categories, locations, event(), before), LOCATION_REQUIRED, JSON.stringify(changed));
    }
    // A category that needs no place: none needed; a place of the list still needs its times.
    assert.equal(locationProblem(categories, locations, event({ categoryId: 'P' })), '');
    assert.equal(locationProblem(categories, locations, event({ categoryId: 'P', locationId: 'L1' })), LOCATION_NEEDS_HOURS);
  });

  test('approvalSteps: the responsible מסגרת always, merged with the step above, internal and layer events too', () => {
    const units = [
      { id: 'T1', parentId: '' }, { id: 'S1', parentId: 'T1' }, { id: 'S1a', parentId: 'S1', needsApproval: true },
      { id: 'T2', parentId: '' }, { id: 'S2', parentId: 'T2', needsApproval: true },
    ].map((unit) => ({ name: unit.id, color: '#000000', order: 1, icon: '', ...unit }));
    const locations = [{ id: 'L1', name: 'אולם', unitId: 'S1', order: 1 }, { id: 'L2', name: 'חדר', unitId: 'T2', order: 2 }, { id: 'LX', name: 'יתום', unitId: 'GONE', order: 3 }];
    const ed = (unitId: string) => ({ role: EDITOR, unitId });
    const at = (unitId: string, locationId = 'L1', extra: Record<string, unknown> = {}) => ({ unitId, layerId: '', locationId, ...extra });
    const steps = (user: any, before: any, after: any) => approvalSteps(user, units, before, after, locations);
    // Another branch, the top editor above, the מסגרת beneath: all ask the responsible מסגרת.
    for (const user of [ed('S2'), ed('T1'), ed('T2')]) {
      assert.deepEqual(steps(user, null, at(user.unitId === 'S2' ? 'T2' : user.unitId)), [{ unitId: 'S1', kinds: ['location'] }], user.unitId);
    }
    // Its own editors and an administrator: none.
    assert.deepEqual(steps(ed('S1'), null, at('S1')), []);
    assert.deepEqual(steps({ role: 'מנהל מערכת', unitId: '' }, null, at('S2')), []);
    // A marked מסגרת whose parent is the responsible one: one step for both.
    assert.deepEqual(steps(ed('S1a'), null, at('S1a')), [{ unitId: 'S1', kinds: ['unit', 'location'] }]);
    // A marked מסגרת of another parent: the parent first, then the place.
    assert.deepEqual(steps(ed('S2'), null, at('S2')), [{ unitId: 'T2', kinds: ['unit'] }, { unitId: 'S1', kinds: ['location'] }]);
    // Internal: the marked מסגרת is skipped, the place is not.
    assert.deepEqual(steps(ed('S2'), null, at('S2', 'L1', { internal: true })), [{ unitId: 'S1', kinds: ['location'] }]);
    // A layer's event.
    assert.deepEqual(steps(ed('S2'), null, { unitId: '', layerId: 'LAYER', locationId: 'L1' }), [{ unitId: 'S1', kinds: ['location'] }]);
    // Every change and delete; moving away asks the old place too, then the new one (merged when the same).
    assert.deepEqual(steps(ed('T1'), at('T1'), at('T1')), [{ unitId: 'S1', kinds: ['location'] }]);
    assert.deepEqual(steps(ed('T1'), at('T1'), null), [{ unitId: 'S1', kinds: ['location'] }]);
    assert.deepEqual(steps(ed('T1'), at('T1', 'L1'), at('T1', 'L2')), [{ unitId: 'S1', kinds: ['location'] }, { unitId: 'T2', kinds: ['location'] }]);
    assert.deepEqual(steps(ed('T1'), at('T1', 'L1'), at('T1', '')), [{ unitId: 'S1', kinds: ['location'] }]);
    // The responsible editor moving their booking to another's place: only the other.
    assert.deepEqual(steps(ed('S1'), at('S1', 'L1'), at('S1', 'L2')), [{ unitId: 'T2', kinds: ['location'] }]);
    // A place typed in, or one not in the list: none. A place whose מסגרת is gone: an administrator.
    assert.deepEqual(steps(ed('T1'), null, at('T1', '')), []);
    assert.deepEqual(steps(ed('T1'), null, at('T1', 'L-GONE')), []);
    assert.deepEqual(steps(ed('T1'), null, at('T1', 'LX')), [{ unitId: '', kinds: ['location'] }]);
  });

  test('a booking by another branch is sent to the responsible מסגרת; its own editors and an administrator save directly', async () => {
    // Directly: the responsible editor, an administrator.
    const own = await s1('POST', '/api/events', booking(S1.id));
    assert.equal(own.locationId, hall.id);
    assert.equal((await admin('POST', '/api/events', booking(S2.id))).locationId, hall.id);
    // Another branch: refused with the reason, and sent as a request.
    const wanted = booking(S2.id);
    const refusal = await s2('POST', '/api/events', wanted).catch((error) => error);
    assert.ok(needsApproval(refusal));
    assert.equal(refusal.message, 'המיקום אולם דורש אישור, ולכן השינוי צריך את אישור מסגרת מחלקה 1.');
    const asked = await ask(s2, 'הוספה', { changes: wanted });
    assert.deepEqual(asked.steps, [{ unitId: S1.id, kinds: ['location'] }]);
    assert.equal(asked.changes.locationId, hall.id);
    assert.deepEqual(shownChanges(asked).includes('locationId'), false);
    // Not in the calendar until approved; the responsible editor decides, not the top editor above.
    assert.equal(await findEvent(asked.targetId), undefined);
    assert.equal((await requestOf(s1, asked.id)).canDecide, true);
    assert.equal(await requestOf(t1, asked.id), undefined);
    await assert.rejects(t1('POST', `/api/requests/${asked.id}/approve`), refused(403));
    await s1.reopen()('POST', `/api/requests/${asked.id}/approve`);
    const made = await findEvent(asked.targetId);
    assert.equal(made.locationId, hall.id);
    assert.equal(made.location, 'אולם');
    // The top editor above asks too.
    await assert.rejects(t1.reopen()('POST', '/api/events', booking(T1.id)), needsApproval);
  });

  test('every change and every delete of a booking needs the approval; a move between places asks both', async () => {
    const asked = await ask(s2, 'הוספה', { changes: booking(S2.id) });
    await s1.reopen()('POST', `/api/requests/${asked.id}/approve`);
    const made = await findEvent(asked.targetId);
    // A change of its description only.
    await assert.rejects(s2.reopen()('PUT', `/api/events/${made.id}`, { description: 'עוד', version: made.version }), needsApproval);
    // A drag.
    await assert.rejects(s2.reopen()('PUT', `/api/events/${made.id}`, { startDate: date(), endDate: date(), version: made.version }), needsApproval);
    // A delete, and its request.
    await assert.rejects(s2.reopen()('DELETE', `/api/events/${made.id}`), needsApproval);
    const deletion = await ask(s2, 'מחיקה', { targetId: made.id });
    assert.deepEqual(deletion.steps, [{ unitId: S1.id, kinds: ['location'] }]);
    // To another place: both responsible מסגרות, the old one first.
    const move = await ask(s2, 'עדכון', { targetId: made.id, changes: { locationId: room2.id } });
    assert.deepEqual(move.steps, [{ unitId: S1.id, kinds: ['location'] }, { unitId: T2.id, kinds: ['location'] }]);
    assert.deepEqual([move.before.location, move.changes.location], ['אולם', 'חדר 2']);
    await s1.reopen()('POST', `/api/requests/${move.id}/approve`);
    assert.equal((await findEvent(made.id)).locationId, hall.id, 'not yet: one step left');
    await t2.reopen()('POST', `/api/requests/${move.id}/approve`);
    const moved = await findEvent(made.id);
    assert.deepEqual([moved.locationId, moved.location], [room2.id, 'חדר 2']);
    // Away to a place typed in: the old place's מסגרת (T2 here - s2 is not its editor).
    const away = await ask(s2, 'עדכון', { targetId: made.id, changes: { locationId: '', location: 'בחוץ' } });
    assert.deepEqual(away.steps, [{ unitId: T2.id, kinds: ['location'] }]);
    await t2.reopen()('POST', `/api/requests/${away.id}/approve`);
    const outside = await findEvent(made.id);
    assert.deepEqual([outside.locationId, outside.location], [undefined, 'בחוץ']);
    // The change log names the place.
    const history = await admin.reopen()('GET', `/api/events/${made.id}/history`);
    assert.ok(history.filter((entry: any) => entry.action === 'עדכון').every((entry: any) => entry.changed.includes('מיקום')));
  });

  test('a marked מסגרת and a place: merged into one step when the same מסגרת, ordered otherwise', async () => {
    await admin('PUT', `/api/units/${S1a.id}/approval`, { needsApproval: true });
    await admin('PUT', `/api/units/${S2.id}/approval`, { needsApproval: true });
    try {
      const merged = await ask(s1a, 'הוספה', { changes: booking(S1a.id) });
      assert.deepEqual(merged.steps, [{ unitId: S1.id, kinds: ['unit', 'location'] }]);
      await s1.reopen()('POST', `/api/requests/${merged.id}/approve`);
      assert.ok(await findEvent(merged.targetId), 'one approval made it');
      const orderedRefusal = await s2.reopen()('POST', '/api/events', booking(S2.id)).catch((error) => error);
      assert.equal(orderedRefusal.message, 'המסגרת מחלקה 2 דורשת אישור והמיקום אולם דורש אישור, ולכן השינוי צריך את אישור מסגרת עליונה 2 ואחר כך מסגרת מחלקה 1.');
      const ordered = await ask(s2, 'הוספה', { changes: booking(S2.id) });
      assert.deepEqual(ordered.steps, [{ unitId: T2.id, kinds: ['unit'] }, { unitId: S1.id, kinds: ['location'] }]);
      // The place's editors see it only once the מסגרת above approved.
      assert.equal(await requestOf(s1, ordered.id), undefined);
      await t2.reopen()('POST', `/api/requests/${ordered.id}/approve`);
      assert.equal((await requestOf(s1, ordered.id)).canDecide, true);
      assert.match((await requestOf(s1, ordered.id)).stepNote, /^אושר במסגרת עליונה 2, ממתין לאישור מסגרת מחלקה 1 \(שלב 2 מתוך 2\)$/);
      await s1.reopen()('POST', `/api/requests/${ordered.id}/approve`);
      assert.ok(await findEvent(ordered.targetId));
      // Internal: only the place.
      const internal = await ask(s2, 'הוספה', { changes: booking(S2.id, { internal: true }) });
      assert.deepEqual(internal.steps, [{ unitId: S1.id, kinds: ['location'] }]);
      await assert.rejects(s2.reopen()('POST', '/api/events', booking(S2.id, { internal: true })), needsApproval);
    } finally {
      await admin.reopen()('PUT', `/api/units/${S1a.id}/approval`, { needsApproval: false });
      await admin.reopen()('PUT', `/api/units/${S2.id}/approval`, { needsApproval: false });
    }
  });

  test('a layer\'s event at a place, by its editor: sent for approval, kept with the layer\'s events', async () => {
    const users = await admin('GET', '/api/users');
    const s2Id = users.find((user: any) => user.username === 'sss2').id;
    const layer = await admin('POST', '/api/layers', { name: 'גוף חיצוני', color: '#8250df', kind: 'מופעים', editors: [s2Id], order: 1, icon: '' });
    const wanted = booking('', { layerId: layer.id });
    await assert.rejects(s2.reopen()('POST', '/api/events', wanted), needsApproval);
    const asked = await ask(s2, 'הוספה', { changes: wanted });
    assert.equal(asked.layerId, layer.id);
    assert.deepEqual(asked.steps, [{ unitId: S1.id, kinds: ['location'] }]);
    await s1.reopen()('POST', `/api/requests/${asked.id}/approve`);
    const made = await findEvent(asked.targetId);
    assert.deepEqual([made.layerId, made.locationId], [layer.id, hall.id]);
    // At a place typed in, the layer's editor saves directly, as before.
    await s2.reopen()('POST', '/api/events', booking('', { layerId: layer.id, locationId: '', location: 'בחוץ' }));
  });

  test('the place taken at that time: overlaps, touching ends, several days, pending requests, internal events', async () => {
    assert.equal(overlaps(stretchOf({ startDate: '2031-01-01', endDate: '2031-01-01', startTime: '10:00', endTime: '12:00' }),
      stretchOf({ startDate: '2031-01-01', endDate: '2031-01-01', startTime: '12:00', endTime: '13:00' })), false);
    const first = date();
    const second = date();
    // An internal event of S1, 10:00-12:00 on the first day; a stretch from 22:00 on the first day to 08:00 on the second.
    await s1.reopen()('POST', '/api/events', { ...booking(S1.id), title: 'פנימי סודי', startDate: first, endDate: first, internal: true });
    await s1.reopen()('POST', '/api/events', { ...booking(S1.id), title: 'לילה', startDate: first, endDate: second, startTime: '22:00', endTime: '08:00' });
    const look = (startDate: string, startTime: string, endTime: string, endDate = startDate, extra: Record<string, unknown> = {}) =>
      s2.reopen()('POST', '/api/locations/clashes', { title: 'בדיקה', unitId: S2.id, startDate, endDate, startTime, endTime, locationId: hall.id, ...extra });
    const titles = async (...args: Parameters<typeof look>) => (await look(...args)).map((clash: any) => clash.title);
    // Overlapping: the internal event, in full.
    const found = await look(first, '11:00', '13:00');
    assert.deepEqual(found.map((clash: any) => [clash.title, clash.owner, clash.startTime, clash.endTime, clash.pending]), [['פנימי סודי', 'מחלקה 1', '10:00', '12:00', false]]);
    // Touching ends do not clash.
    assert.deepEqual(await titles(first, '12:00', '13:00'), []);
    assert.deepEqual(await titles(first, '08:00', '10:00'), []);
    // Several days are one stretch: from 22:00 to 08:00 the next morning, not every day 22:00-08:00.
    assert.deepEqual(await titles(first, '23:00', '23:30'), ['לילה']);
    assert.deepEqual(await titles(second, '07:00', '09:00'), ['לילה']);
    assert.deepEqual(await titles(second, '12:00', '13:00'), []);
    assert.deepEqual(await titles(first, '13:00', '14:00'), []);
    // Another place, a place typed in, or no times: nothing.
    assert.deepEqual(await titles(first, '11:00', '13:00', first, { locationId: room2.id }), []);
    assert.deepEqual(await titles(first, '11:00', '13:00', first, { locationId: '' }), []);
    assert.deepEqual(await titles(first, '', '', first), []);
    // A pending request at the place: listed, marked pending; the event itself is not its own clash.
    const pending = await ask(s2, 'הוספה', { changes: { ...booking(S2.id), title: 'בקשה', startDate: second, endDate: second, startTime: '12:00', endTime: '14:00' } });
    const withPending = await look(second, '13:00', '15:00');
    assert.deepEqual(withPending.map((clash: any) => [clash.title, clash.pending]), [['בקשה', true]]);
    assert.deepEqual(await titles(second, '13:00', '15:00', second, { id: pending.targetId }), []);
    // Not logged in: not asked.
    await assert.rejects(site.visitor()('POST', '/api/locations/clashes', { startDate: first, startTime: '10:00', endTime: '11:00', locationId: hall.id }), refused(401));
  });

  test('whoever approves sees the clash; "approve all" leaves such requests pending', async () => {
    const day1 = date();
    await s1.reopen()('POST', '/api/events', { ...booking(S1.id), title: 'תפוס', startDate: day1, endDate: day1 });
    const clashing = await ask(s2, 'הוספה', { changes: { ...booking(S2.id), title: 'מתנגש', startDate: day1, endDate: day1, startTime: '11:00', endTime: '13:00' } });
    const free = await ask(s2, 'הוספה', { changes: { ...booking(S2.id), title: 'פנוי', startDate: day1, endDate: day1, startTime: '13:00', endTime: '14:00' } });
    const listed = await requestOf(s1, clashing.id);
    assert.equal(listed.warning, `המיקום אולם תפוס בזמן הזה: "תפוס" (מחלקה 1, ${day1.split('-').reverse().join('/')} 10:00–12:00)`);
    // The free one starts just when the pending "מתנגש" ends: no clash.
    assert.equal((await requestOf(s1, free.id)).warning, '');
    const result = await s1.reopen()('POST', '/api/requests/approve-all', { ids: [clashing.id, free.id] });
    // "free" (13:00-14:00) touches the pending "מתנגש" (11:00-13:00) only at its end: no clash, approved.
    assert.deepEqual(result, { approved: 1, left: 1 });
    assert.equal((await requestOf(s1, clashing.id)).status, 'ממתינה');
    assert.equal((await requestOf(s1, free.id)).status, 'אושרה');
    // Approved one by one, knowingly.
    await s1.reopen()('POST', `/api/requests/${clashing.id}/approve`);
    assert.ok(await findEvent(clashing.targetId));
  });

  test('pending blocked-dates, twin-above and locked-event requests that would book the place count too; deletions and the event itself do not', async () => {
    // The blocked day, and a free day for the rest.
    const day1 = date();
    const day2 = date();
    const look = (startTime: string, endTime: string, extra: Record<string, unknown> = {}) =>
      s2.reopen()('POST', '/api/locations/clashes', { title: 'בדיקה', unitId: S2.id, startDate: day2, endDate: day2, startTime, endTime, locationId: hall.id, ...extra });
    const shown = async (...args: Parameters<typeof look>) => (await look(...args)).map((clash: any) => [clash.title, clash.pending]);
    // Dates blocked for S1 by its top מסגרת: S1's own booking of its own place becomes a "חסימה" request.
    await admin('POST', '/api/events', { title: 'חסימה', startDate: day1, endDate: day1, unitId: T1.id, categoryId: 'C-EVENT', blockedUnits: [S1.id] });
    const blocked = await ask(s1, 'הוספה', { subject: 'חסימה', changes: { ...booking(S1.id), title: 'בחסימה', startDate: day1, endDate: day1, startTime: '08:00', endTime: '09:00' } });
    assert.equal(blocked.subject, 'חסימה');
    // The same event in the מסגרת above: a "כפילות" request.
    await admin('POST', '/api/events', { title: 'כפול', startDate: day2, endDate: day2, unitId: T1.id, categoryId: 'C-EVENT' });
    const twin = await ask(s1, 'הוספה', { subject: 'כפילות', changes: { ...booking(S1.id), title: 'כפול', startDate: day2, endDate: day2, startTime: '14:00', endTime: '15:00' } });
    assert.equal(twin.subject, 'כפילות');
    assert.deepEqual(await shown('08:30', '09:30', { startDate: day1, endDate: day1 }), [['בחסימה', true]]);
    assert.deepEqual(await shown('14:30', '15:30'), [['כפול', true]]);
    // Not the event itself.
    assert.deepEqual(await shown('08:30', '09:30', { startDate: day1, endDate: day1, id: blocked.targetId }), []);
    assert.deepEqual(await shown('14:30', '15:30', { id: twin.targetId }), []);
    // A change asked for: an event of S1 without a place, moved to the place by a "כפילות" request (its new title is the one above).
    await admin('POST', '/api/events', { title: 'כפול שני', startDate: day2, endDate: day2, unitId: T1.id, categoryId: 'C-EVENT' });
    const own = await s1.reopen()('POST', '/api/events', { ...booking(S1.id), title: 'בלי מקום', startDate: day2, endDate: day2, categoryId: 'C-EVENT', locationId: '', startTime: '17:00', endTime: '18:00' });
    const moved = await ask(s1, 'עדכון', { subject: 'כפילות', targetId: own.id, changes: { title: 'כפול שני', locationId: hall.id } });
    assert.equal(moved.subject, 'כפילות');
    assert.deepEqual(await shown('17:30', '18:30'), [['כפול שני', true]]);
    assert.deepEqual(await shown('17:30', '18:30', { id: own.id }), []);
    // A locked event of S1 without a place, moved to the place by a "מופע" request.
    const locked = await admin('POST', '/api/events', { ...booking(S1.id), title: 'נעול', startDate: day2, endDate: day2, categoryId: 'C-EVENT', locationId: '', startTime: '18:30', endTime: '19:30', locked: true });
    const lockedMove = await ask(s1, 'עדכון', { subject: 'מופע', targetId: locked.id, changes: { locationId: hall.id } });
    assert.equal(lockedMove.subject, 'מופע');
    assert.deepEqual(await shown('19:00', '19:15'), [['נעול', true]]);
    assert.deepEqual(await shown('19:00', '19:15', { id: locked.id }), []);
    // A pending deletion books nothing: the event shows once, as it is.
    const kept = await admin('POST', '/api/events', { ...booking(S2.id), title: 'למחיקה', startDate: day2, endDate: day2, startTime: '20:00', endTime: '21:00' });
    const removal = await ask(s2, 'מחיקה', { targetId: kept.id });
    assert.equal(removal.subject, 'אישור');
    assert.deepEqual(await shown('20:30', '21:30'), [['למחיקה', false]]);
  });

  test('deleting a place: the count of its coming bookings first; its events keep the name as typed text', async () => {
    const place = await admin('POST', '/api/locations', { name: 'זמני', unitId: T1.id });
    const future = await admin('POST', '/api/events', booking(S2.id, { locationId: place.id }));
    const binned = await admin('POST', '/api/events', booking(S2.id, { locationId: place.id }));
    await admin('DELETE', `/api/events/${binned.id}`);
    const past = await admin('POST', '/api/events', { ...booking(S2.id, { locationId: place.id }), startDate: '2020-01-01', endDate: '2020-01-01' });
    assert.deepEqual(await t1.reopen()('GET', `/api/locations/${place.id}/usage`), { future: 1 });
    assert.equal(deleteLocationWarning(0), 'למחוק את המיקום?');
    assert.match(deleteLocationWarning(1), /^המיקום נבחר במופע עתידי אחד\. .* שמו יישאר בו /);
    assert.match(deleteLocationWarning(3), /^המיקום נבחר ב-3 מופעים עתידיים\. .* שמו יישאר בהם /);
    await t1.reopen()('DELETE', `/api/locations/${place.id}`);
    for (const id of [future.id, past.id]) {
      const event = await findEvent(id);
      assert.deepEqual([event.locationId, event.location], [undefined, 'זמני']);
    }
    const bin = await admin.reopen()('GET', '/api/deleted');
    assert.equal(bin.find((record: any) => record.event.id === binned.id).event.locationId, undefined);
    // Now a place typed in: changed without approval by anyone who may edit it.
    const after = await findEvent(future.id);
    await s2.reopen()('PUT', `/api/events/${future.id}`, { description: 'חופשי', version: after.version });
    await assert.rejects(admin.reopen()('GET', `/api/locations/${place.id}/usage`), refused(404));
  });

  test('a renamed place is renamed in its events', async () => {
    const place = await admin('POST', '/api/locations', { name: 'לפני', unitId: T1.id });
    const event = await admin('POST', '/api/events', booking(S1.id, { locationId: place.id }));
    await admin('PUT', `/api/locations/${place.id}`, { name: 'אחרי' });
    assert.equal((await findEvent(event.id)).location, 'אחרי');
    await admin('DELETE', `/api/events/${event.id}`);
    await admin('DELETE', `/api/locations/${place.id}`);
  });

  test('a מסגרת responsible for a place cannot be deleted - directly or by request - until the place is moved', async () => {
    const owner = await admin('POST', '/api/units', { name: 'אחראית', parentId: T1.id });
    const place = await admin('POST', '/api/locations', { name: 'של האחראית', unitId: owner.id });
    const message = /^אי אפשר למחוק את המסגרת, כי היא אחראית על המיקום "של האחראית"\./;
    await assert.rejects(admin('DELETE', `/api/units/${owner.id}`), refusedWith(400, message));
    await assert.rejects(admin('DELETE', `/api/units/${owner.id}?withEvents=1`), refusedWith(400, message));
    await assert.rejects(t1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: owner.id, note: '' }), refusedWith(400, message));
    await admin('PUT', `/api/locations/${place.id}`, { unitId: T1.id });
    await admin.reopen()('DELETE', `/api/units/${owner.id}`);
    await admin.reopen()('DELETE', `/api/locations/${place.id}`);
  });

  test('Excel: a place named as one of the list is booked there; without both times the row is skipped; no id column', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.reopen().backend!.exportFile(new URLSearchParams('internal=1')));
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    assert.ok(headers.includes('מיקום'));
    assert.ok(!headers.some((header) => /מזהה מיקום|locationId/.test(String(header))), 'no id column');
    // A booking is exported by its name.
    let exported = false;
    sheet.eachRow((row, number) => {
      if (number > 1 && row.getCell(headers.indexOf('מיקום')).value === 'אולם') exported = true;
    });
    assert.ok(exported);
    const fresh = new ExcelJS.Workbook();
    const out = fresh.addWorksheet('מופעים');
    out.addRow(headers.slice(1));
    const add = (title: string, location: string, startTime: string, endTime: string, categoryId = room.id) => {
      const row = out.addRow([]);
      const set = (header: string, value: string) => (row.getCell(headers.indexOf(header)).value = value);
      set('כותרת', title);
      set('תאריך התחלה', '10/05/2033');
      set('מזהה מסגרת', S2.id);
      set('קטגוריה', categoryId);
      set('מיקום', location);
      set('שעת התחלה', startTime);
      set('שעת סיום', endTime);
      return row.number;
    };
    add('באולם', ' אולם ', '09:00', '10:00');
    const noHours = add('באולם בלי שעות', 'אולם', '', '');
    add('בחוץ', 'בחוץ', '', '');
    const none = add('בלי מיקום', '', '', '');
    add('קטגוריה רגילה', 'אולם', '', '', 'C-EVENT');
    const file = (await fresh.xlsx.writeBuffer()) as ArrayBuffer;
    const report = await admin.reopen().backend!.importFile(file, false);
    assert.equal(report.added, 3);
    assert.deepEqual(report.invalid, [
      { row: noHours, title: 'באולם בלי שעות', error: LOCATION_NEEDS_HOURS },
      { row: none, title: 'בלי מיקום', error: LOCATION_REQUIRED },
    ]);
    const all = await events();
    const byTitle = (title: string) => all.find((event: any) => event.title === title);
    assert.deepEqual([byTitle('באולם').locationId, byTitle('באולם').location], [hall.id, 'אולם']);
    assert.equal(byTitle('בחוץ').locationId, undefined);
    // In a category that needs no place, the name stays typed text.
    assert.equal(byTitle('קטגוריה רגילה').locationId, undefined);
    // No request was made.
    assert.ok(!(await admin.reopen()('GET', '/api/requests')).some((request: any) => request.title === 'באולם'));
  });

  test('saved in the settings file, brought back by a restore; old files and backups without places; the health check', async () => {
    const settingsFile = path.join(site.dataDir!, 'calendar-settings.txt');
    const settings = JSON.parse(await fs.readFile(settingsFile, 'utf8'));
    assert.deepEqual(settings.locations.find((location: any) => location.id === hall.id), { id: hall.id, name: 'אולם', unitId: S1.id, order: hall.order });
    assert.equal(settings.categories.find((category: any) => category.id === room.id).needsLocation, true);
    // Old files: none in the settings, a category without the field.
    const old = { ...settings, locations: undefined, categories: settings.categories.map(({ needsLocation, ...category }: any) => category) };
    const decoded = decodeSettings(JSON.stringify(old));
    assert.equal(decoded.locations, undefined, 'none: no field, as the files keep it');
    assert.deepEqual(decode(JSON.stringify({ ...old, events: [] })).locations, []);
    // A list that is not one counts as none.
    assert.equal(decodeSettings(JSON.stringify({ ...old, locations: 'x' })).locations, undefined);
    assert.ok(decoded.categories.every((category) => category.needsLocation === undefined));
    assert.deepEqual((await admin.reopen()('GET', '/api/diagnostics/health')).findings, []);
    // A backup; a place added and one deleted; the restore brings the list back as it was.
    await admin('POST', '/api/backups');
    const backup = (await admin.reopen()('GET', '/api/backups')).find((candidate: any) => candidate.label === 'גיבוי ידני');
    const added = await admin.reopen()('POST', '/api/locations', { name: 'אחרי הגיבוי', unitId: T1.id });
    await admin.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    let list = await admin.reopen()('GET', '/api/locations');
    assert.ok(list.some((location: any) => location.id === hall.id));
    assert.ok(!list.some((location: any) => location.id === added.id));
    // A backup from before places existed leaves the list as it is.
    const backupFile = path.join(site.dataDir!, backup.name);
    const content = JSON.parse(await fs.readFile(backupFile, 'utf8'));
    delete content.locations;
    await fs.writeFile(backupFile, JSON.stringify(content));
    await admin.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    list = await admin.reopen()('GET', '/api/locations');
    assert.ok(list.some((location: any) => location.id === hall.id));
    // The health check: an event at a place not in the list, a place of a מסגרת that is not there.
    const lost = await admin.reopen()('POST', '/api/locations', { name: 'יאבד', unitId: T1.id });
    await admin.reopen()('POST', '/api/events', booking(S1.id, { locationId: lost.id }));
    const fresh = JSON.parse(await fs.readFile(settingsFile, 'utf8'));
    fresh.locations.push({ id: 'L-ORPHAN', name: 'יתום', unitId: 'U-GONE', order: 9 });
    fresh.locations = fresh.locations.filter((location: any) => location.id !== lost.id);
    await fs.writeFile(settingsFile, JSON.stringify(fresh));
    const findings = (await admin.reopen()('GET', '/api/diagnostics/health')).findings.map((finding: any) => finding.text);
    assert.ok(findings.includes('המיקום "יתום" שייך למסגרת שאינה קיימת.'), `found: ${JSON.stringify(findings)}`);
    assert.ok(findings.some((text: string) => /משויך למיקום מהרשימה שאינו קיים\.$/.test(text)), findings.join('\n'));
  });
});

describe('places of the list: saves made again after a missed read-back (SharePoint version)', () => {
  test('adding, renaming and deleting a place, and approving a booking: each made once', async () => {
    const lib = await library();
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'test-password-1' });
      const unit = await admin('POST', '/api/units', { name: 'אחראית', parentId: 'U-ROOT' });
      const other = await admin('POST', '/api/units', { name: 'אחרת', parentId: 'U-ROOT' });
      await admin('POST', '/api/users', { username: 'owner', fullName: 'אחראי', password: 'test-password-1', role: EDITOR, unitId: unit.id });
      await admin('POST', '/api/users', { username: 'asker', fullName: 'מבקש', password: 'test-password-1', role: EDITOR, unitId: other.id });
      const category = await admin('POST', '/api/categories', { name: 'חדרים', color: '#953800', needsLocation: true });
      const place = await withMissedCheck(admin, () => admin('POST', '/api/locations', { name: 'אולם', unitId: unit.id }));
      assert.equal((await admin('GET', '/api/locations')).length, 1);
      const event = await admin('POST', '/api/events', {
        title: 'הזמנה', startDate: '2033-02-01', endDate: '2033-02-01', startTime: '10:00', endTime: '11:00', unitId: unit.id, categoryId: category.id, locationId: place.id,
      });
      await withMissedCheck(admin, () => admin('PUT', `/api/locations/${place.id}`, { name: 'אולם גדול' }), { file: (name) => name.startsWith('calendar-') });
      assert.equal((await lib.browser()('GET', '/api/events')).find((candidate: any) => candidate.id === event.id).location, 'אולם גדול');
      const asker = lib.browser();
      await asker.login('asker');
      const asked = await asker('POST', '/api/requests', {
        subject: 'אישור', action: 'הוספה', note: '',
        changes: { title: 'בקשה', startDate: '2033-02-02', endDate: '2033-02-02', startTime: '10:00', endTime: '11:00', unitId: other.id, categoryId: category.id, locationId: place.id },
      });
      const owner = lib.browser();
      await owner.login('owner');
      await withMissedCheck(owner, () => owner('POST', `/api/requests/${asked.id}/approve`), { file: (name) => name.startsWith('calendar-events-') });
      assert.equal((await lib.browser()('GET', '/api/events')).filter((candidate: any) => candidate.title === 'בקשה').length, 1);
      await withMissedCheck(admin, () => admin('DELETE', `/api/locations/${place.id}`));
      assert.deepEqual(await lib.browser()('GET', '/api/locations'), []);
      const kept = (await lib.browser()('GET', '/api/events')).find((candidate: any) => candidate.id === event.id);
      assert.deepEqual([kept.locationId, kept.location], [undefined, 'אולם גדול']);
    } finally {
      await lib.close();
    }
  });
});

describe('places of the list: one damaged events file restored from a backup (SharePoint version)', () => {
  test('an event at a place deleted since comes back with the place as typed text', async () => {
    const site = await folderSite();
    try {
      const admin = site.admin;
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT' });
      const category = await admin('POST', '/api/categories', { name: 'חדרים', color: '#953800', needsLocation: true });
      const gone = await admin('POST', '/api/locations', { name: 'יימחק', unitId: 'U-ROOT' });
      const kept = await admin('POST', '/api/locations', { name: 'נשאר', unitId: 'U-ROOT' });
      const at = (title: string, locationId: string) => admin('POST', '/api/events', {
        title, startDate: '2033-03-01', endDate: '2033-03-01', startTime: '10:00', endTime: '11:00', unitId: team.id, categoryId: category.id, locationId,
      });
      const lost = await at('במחוק', gone.id);
      const stays = await at('בנשאר', kept.id);
      await admin('POST', '/api/backups');
      const copy = (await admin.reopen()('GET', '/api/backups')).find((backup: any) => backup.label === 'גיבוי ידני').name;
      await admin.reopen()('DELETE', `/api/locations/${gone.id}`);
      await fs.writeFile(path.join(site.dataDir!, 'calendar-events-U-ROOT.txt'), JSON.stringify({ items: [] }));
      const fresh = site.visitor();
      await fresh.login('admin');
      assert.deepEqual(await fresh('POST', `/api/backups/${encodeURIComponent(copy)}/repair/calendar-events-U-ROOT.txt`), { events: 2 });
      const events = await site.visitor()('GET', '/api/events');
      const byId = (id: string) => events.find((event: any) => event.id === id);
      assert.deepEqual([byId(lost.id).locationId, byId(lost.id).location], [undefined, 'יימחק']);
      assert.equal(byId(stays.id).locationId, kept.id);
    } finally {
      await site.close();
    }
  });
});
