// "לוח מיקומים" (SharePoint version, package B stage B4): the bookings of the places of the list,
// week by week (GET /api/locations/bookings). Who may look - an administrator; the editors of the
// place's responsible מסגרת; the editors of a top מסגרת, for the places of their branch; nobody
// else - checked in every direction. What is shown: the events at the place (internal and
// parent-level ones too, in full) and the pending requests that would book it (not deletions),
// one place or all of one's own; an event of several days as one block; clashes marked.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { markClashes, viewableLocations } from '../client/src/locationRules.ts';
import {
  bookingSpan, boxWhen, dayDate, dayName, hasAllDay, hoursText, hoverWhen, isPrintableView, leavePlaces, openingDate, startView, weekLine, weekMonth,
} from '../client/src/locationWeek.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const refusedWith = (status: number, message: string | RegExp) => (error: any) =>
  refused(status)(error) && (typeof message === 'string' ? error.message === message : message.test(error.message));

describe('"לוח מיקומים" (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** Editors: of the top מסגרת T1; of S1 beneath it (responsible for "אולם"); of S1a beneath S1; of T2 and S2 in another branch. */
  let t1: Api;
  let s1: Api;
  let s1a: Api;
  let t2: Api;
  let s2: Api;
  let T1: any;
  let S1: any;
  let S1a: any;
  let T2: any;
  let S2: any;
  /** "אולם" of S1, "לובי" of T1, "חדר צוות" of S1a, "חדר 2" of T2. */
  let hall: any;
  let lobby: any;
  let teamRoom: any;
  let room2: any;
  let week = 0;
  /** A week of its own for each test (Sunday to Saturday), so that the tests do not meet. */
  const nextWeek = () => {
    week += 1;
    const sunday = new Date(Date.UTC(2032, 1, 1 + week * 14));
    sunday.setUTCDate(sunday.getUTCDate() - sunday.getUTCDay());
    const day = (n: number) => new Date(sunday.getTime() + n * 86400000).toISOString().slice(0, 10);
    return { day, from: day(0), to: day(6) };
  };
  const event = (unitId: string, startDate: string, startTime: string, endTime: string, extra: Record<string, unknown> = {}) => ({
    title: `מופע ${startDate} ${startTime}`, startDate, endDate: startDate, startTime, endTime, unitId, categoryId: 'C-EVENT',
    locationId: hall.id, location: '', ...extra,
  });
  const bookings = (api: Api, from: string, to: string, locationId = '') =>
    api.reopen()('GET', `/api/locations/bookings?${new URLSearchParams({ from, to, ...(locationId ? { locationId } : {}) })}`);
  const titles = (list: any[]) => list.map((booking) => booking.title).sort();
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
    hall = await admin('POST', '/api/locations', { name: 'אולם', unitId: S1.id });
    lobby = await admin('POST', '/api/locations', { name: 'לובי', unitId: T1.id });
    teamRoom = await admin('POST', '/api/locations', { name: 'חדר צוות', unitId: S1a.id });
    room2 = await admin('POST', '/api/locations', { name: 'חדר 2', unitId: T2.id });
  });
  after(() => site.close());

  test('who may look: an administrator, the responsible מסגרת and the מסגרות above it - nobody else', async () => {
    const { from, to } = nextWeek();
    const placesOf = async (api: Api) => {
      const { user: me } = await api.reopen()('GET', '/api/auth/me');
      const units = await admin.reopen()('GET', '/api/units');
      const locations = await admin.reopen()('GET', '/api/locations');
      return viewableLocations(me, units, locations).map((location) => location.name);
    };
    // The places each one sees, in the list's order.
    assert.deepEqual(await placesOf(admin), ['אולם', 'לובי', 'חדר צוות', 'חדר 2']);
    // A top editor: every place of their branch - their own, the מסגרת beneath, and the one beneath that.
    assert.deepEqual(await placesOf(t1), ['אולם', 'לובי', 'חדר צוות']);
    assert.deepEqual(await placesOf(t2), ['חדר 2']);
    // A middle editor (package 4 stage 3): their own place and those of the מסגרות beneath it - not
    // the one of the מסגרת above.
    assert.deepEqual(await placesOf(s1), ['אולם', 'חדר צוות']);
    assert.deepEqual(await placesOf(s1a), ['חדר צוות']);
    // An editor of another branch with no place of their own: none.
    assert.deepEqual(await placesOf(s2), []);
    assert.deepEqual(viewableLocations(null, [], [hall]), [], 'a visitor sees none');

    // The route agrees: one place each one may see, and the refusals.
    await bookings(admin, from, to, room2.id);
    await bookings(t1, from, to, teamRoom.id);
    await bookings(s1, from, to, hall.id);
    await bookings(s1, from, to, teamRoom.id);
    const notAllowed = refusedWith(403, /^רק עורכי המסגרת האחראית על המיקום/);
    await assert.rejects(bookings(t1, from, to, room2.id), notAllowed, 'another branch');
    await assert.rejects(bookings(t2, from, to, hall.id), notAllowed, 'another branch, from the other side');
    await assert.rejects(bookings(s1, from, to, lobby.id), notAllowed, 'the מסגרת above');
    await assert.rejects(bookings(s1a, from, to, hall.id), notAllowed, 'the מסגרת above, from beneath');
    await assert.rejects(bookings(s2, from, to, room2.id), notAllowed, 'beneath the top מסגרת, not responsible');
    await assert.rejects(bookings(s2, from, to), notAllowed, 'no place of their own at all');
    await assert.rejects(bookings(site.visitor(), from, to), refused(401), 'a visitor');
    await assert.rejects(bookings(admin, from, to, 'L-NONE'), refused(404));
    await assert.rejects(bookings(admin, '', to), refusedWith(400, 'חסר טווח תאריכים'));
    // An editor made inactive is logged out, and sees nothing.
    const gone = await editor('gone1', S1.id);
    await bookings(gone, from, to);
    const goneUser = (await admin.reopen()('GET', '/api/users')).find((user: any) => user.username === 'gone1');
    await admin('PUT', `/api/users/${goneUser.id}`, { active: false });
    await assert.rejects(bookings(gone, from, to), refused(401));
  });

  test('"כל המיקומים שלי" and one place: every event at the place, internal and parent-level too, in full', async () => {
    const { day, from, to } = nextWeek();
    // At each place; internal and parent-level ones of other מסגרות too.
    await admin('POST', '/api/events', event(S2.id, day(1), '10:00', '11:00', { title: 'באולם' }));
    await admin('POST', '/api/events', event(S1a.id, day(1), '12:00', '13:00', { title: 'פנימי באולם', internal: true }));
    await admin('POST', '/api/events', event(S2.id, day(2), '10:00', '11:00', { title: 'לאגף בלובי', locationId: lobby.id, audience: 'parent' }));
    await admin('POST', '/api/events', event(T2.id, day(2), '12:00', '13:00', { title: 'בחדר צוות', locationId: teamRoom.id }));
    await admin('POST', '/api/events', event(S1.id, day(3), '10:00', '11:00', { title: 'בחדר 2', locationId: room2.id }));
    // Not at a place of the list, or outside the week: not shown.
    await admin('POST', '/api/events', event(S1.id, day(3), '10:00', '11:00', { title: 'בלי מקום', locationId: '', location: 'אולם' }));
    await admin('POST', '/api/events', event(S1.id, day(7), '10:00', '11:00', { title: 'שבוע אחר' }));

    assert.deepEqual(titles(await bookings(t1, from, to)), ['באולם', 'בחדר צוות', 'לאגף בלובי', 'פנימי באולם']);
    assert.deepEqual(titles(await bookings(admin, from, to)), ['באולם', 'בחדר 2', 'בחדר צוות', 'לאגף בלובי', 'פנימי באולם']);
    // s1 does not see S1a's internal event in the calendar, but sees it here, in full; and S1a's place.
    assert.deepEqual(titles(await bookings(s1, from, to)), ['באולם', 'בחדר צוות', 'פנימי באולם']);
    assert.deepEqual(titles(await bookings(t2, from, to)), ['בחדר 2']);
    // One place.
    assert.deepEqual(titles(await bookings(t1, from, to, lobby.id)), ['לאגף בלובי']);
    assert.deepEqual(titles(await bookings(admin, from, to, hall.id)), ['באולם', 'פנימי באולם']);
    // What a booking carries: its place's name, its מסגרת in words, its times; not pending.
    const shown = (await bookings(t1, from, to)).find((booking: any) => booking.title === 'באולם');
    assert.equal(shown.location, 'אולם');
    assert.equal(shown.locationId, hall.id);
    assert.equal(shown.owner, 'מחלקה 2');
    assert.equal(shown.unitId, S2.id);
    assert.deepEqual([shown.startDate, shown.endDate, shown.startTime, shown.endTime], [day(1), day(1), '10:00', '11:00']);
    assert.equal(shown.pending, false);
    assert.equal(shown.key, shown.eventId);
    assert.equal(shown.clash, false);
    assert.deepEqual(shown.clashWith, []);
  });

  test('pending requests that would book the place are shown, with who they wait for; deletions are not', async () => {
    const { day, from, to } = nextWeek();
    // "אישור": another branch books S1's place - one step, for S1.
    const asked = await ask(s2, 'הוספה', { changes: event(S2.id, day(1), '10:00', '11:00', { title: 'מבוקש' }) });
    // A change asked for: the event stays where it is, and the change is shown too (not a clash with itself).
    const kept = await admin('POST', '/api/events', event(S2.id, day(2), '10:00', '11:00', { title: 'לשינוי' }));
    const change = await ask(s2, 'עדכון', { targetId: kept.id, changes: { startTime: '10:30', endTime: '11:30' } });
    // A deletion asked for: the event is shown once, as it is.
    const removed = await admin('POST', '/api/events', event(S2.id, day(3), '10:00', '11:00', { title: 'למחיקה' }));
    const removal = await ask(s2, 'מחיקה', { targetId: removed.id });
    assert.equal(removal.subject, 'אישור');
    // "חסימה": dates blocked for S1 by T1; S1's own booking of its own place becomes a block request.
    await admin('POST', '/api/events', { title: 'חסימה', startDate: day(4), endDate: day(4), unitId: T1.id, categoryId: 'C-EVENT', blockedUnits: [S1.id] });
    const blocked = await ask(s1, 'הוספה', { subject: 'חסימה', changes: event(S1.id, day(4), '08:00', '09:00', { title: 'בחסימה' }) });
    // "כפילות": the same event in the מסגרת above.
    await admin('POST', '/api/events', { title: 'כפול', startDate: day(5), endDate: day(5), unitId: T1.id, categoryId: 'C-EVENT' });
    const twin = await ask(s1, 'הוספה', { subject: 'כפילות', changes: event(S1.id, day(5), '14:00', '15:00', { title: 'כפול' }) });
    // "מופע": a locked event without a place, moved to the place.
    const locked = await admin('POST', '/api/events', event(S1.id, day(5), '18:00', '19:00', { title: 'נעול', locationId: '', locked: true }));
    const lockedMove = await ask(s1, 'עדכון', { subject: 'מופע', targetId: locked.id, changes: { locationId: hall.id } });
    // Approved or rejected requests: no longer pending, not shown.
    const rejected = await ask(s2, 'הוספה', { changes: event(S2.id, day(6), '10:00', '11:00', { title: 'נדחה' }) });
    await s1.reopen()('POST', `/api/requests/${rejected.id}/reject`, { reason: '' });

    const list = await bookings(s1, from, to);
    const row = (title: string, pending: boolean) => list.find((booking: any) => booking.title === title && booking.pending === pending);
    assert.deepEqual(
      list.map((booking: any) => `${booking.title}${booking.pending ? ' (ממתין)' : ''}`).sort(),
      ['בחסימה (ממתין)', 'כפול (ממתין)', 'לשינוי', 'לשינוי (ממתין)', 'למחיקה', 'מבוקש (ממתין)', 'נעול (ממתין)'].sort(),
    );
    // Each pending one: its request, the event it is about, and who it waits for.
    assert.equal(row('מבוקש', true).requestId, asked.id);
    assert.equal(row('מבוקש', true).key, `request:${asked.id}`);
    assert.equal(row('מבוקש', true).eventId, asked.targetId);
    assert.equal(row('מבוקש', true).waitingFor, 'ממתין לאישור מסגרת מחלקה 1');
    assert.equal(row('מבוקש', true).canDecide, true, "S1's turn: its editor decides");
    assert.equal(row('לשינוי', true).requestId, change.id);
    assert.equal(row('לשינוי', true).startTime, '10:30');
    assert.equal(row('לשינוי', false).startTime, '10:00');
    assert.equal(row('לשינוי', true).clash, false, 'a change is not a clash with the event itself');
    assert.equal(row('לשינוי', false).clash, false);
    assert.equal(row('בחסימה', true).requestId, blocked.id);
    assert.equal(row('בחסימה', true).waitingFor, 'ממתין לאישור מסגרת עליונה 1');
    assert.equal(row('בחסימה', true).canDecide, false, 'the asker never decides');
    assert.equal(row('כפול', true).requestId, twin.id);
    assert.equal(row('כפול', true).waitingFor, 'ממתין לאישור מנהל מערכת');
    assert.equal(row('נעול', true).requestId, lockedMove.id);
    assert.equal(row('נעול', true).waitingFor, 'ממתין לאישור מנהל מערכת');
    // Who may decide: the top editor sees the request, but it is not their turn; an administrator may.
    const fromTop = (await bookings(t1, from, to)).find((booking: any) => booking.requestId === asked.id);
    assert.equal(fromTop.canDecide, false);
    assert.equal(fromTop.waitingFor, 'ממתין לאישור מסגרת מחלקה 1');
    assert.equal((await bookings(admin, from, to)).find((booking: any) => booking.requestId === asked.id).canDecide, true);
    // Approved: the request is gone, the event is shown as booked.
    await s1.reopen()('POST', `/api/requests/${asked.id}/approve`, {});
    const after = await bookings(s1, from, to);
    assert.deepEqual(after.filter((booking: any) => booking.title === 'מבוקש').map((booking: any) => booking.pending), [false]);
  });

  test('a request at its first step, for another מסגרת: shown at the place, waiting for that מסגרת', async () => {
    const { day, from, to } = nextWeek();
    // S1a needs approval (of S1); its editor books T2's place: S1 first, then T2.
    await admin('PUT', `/api/units/${S1a.id}/approval`, { needsApproval: true });
    try {
      const asked = await ask(s1a, 'הוספה', { changes: event(S1a.id, day(1), '10:00', '11:00', { title: 'שני שלבים', locationId: room2.id }) });
      assert.equal(asked.steps.length, 2);
      const shown = (await bookings(t2, from, to)).find((booking: any) => booking.requestId === asked.id);
      assert.equal(shown.waitingFor, 'ממתין לאישור מסגרת מחלקה 1');
      assert.equal(shown.canDecide, false, "not yet T2's turn");
      // T2's editor does not see it in the requests window yet (the view then shows who it waits for).
      assert.ok(!(await t2.reopen()('GET', '/api/requests')).some((request: any) => request.id === asked.id));
      // S1 approves: now it is T2's turn.
      await s1.reopen()('POST', `/api/requests/${asked.id}/approve`, {});
      const next = (await bookings(t2, from, to)).find((booking: any) => booking.requestId === asked.id);
      assert.equal(next.waitingFor, 'ממתין לאישור מסגרת עליונה 2');
      assert.equal(next.canDecide, true);
      assert.ok((await t2.reopen()('GET', '/api/requests')).some((request: any) => request.id === asked.id && request.canDecide));
    } finally {
      await admin('PUT', `/api/units/${S1a.id}/approval`, { needsApproval: false });
    }
  });

  test('an event of several days is one block; clashes are marked at the same place only', async () => {
    const { day, from, to } = nextWeek();
    // Three days, from the first day's start to the last day's end.
    const long = await admin('POST', '/api/events', { ...event(S2.id, day(1), '10:00', '09:00'), title: 'ארוך', endDate: day(3) });
    // Inside its stretch on the middle day: a clash, though not in its hours of any one day.
    await admin('POST', '/api/events', event(S2.id, day(2), '20:00', '21:00', { title: 'בלילה' }));
    // Touching its end: no clash.
    await admin('POST', '/api/events', event(S2.id, day(3), '09:00', '10:00', { title: 'צמוד' }));
    // The same time at another place: no clash.
    await admin('POST', '/api/events', event(S2.id, day(2), '20:00', '21:00', { title: 'בלובי', locationId: lobby.id }));
    // A pending request at the same time: both marked.
    await ask(s2, 'הוספה', { changes: event(S2.id, day(5), '10:00', '12:00', { title: 'בקשה חופפת' }) });
    await admin('POST', '/api/events', event(S2.id, day(5), '11:00', '13:00', { title: 'קיים' }));

    const list = await bookings(t1, from, to);
    const clash = (title: string) => list.find((booking: any) => booking.title === title).clash;
    assert.equal(clash('ארוך'), true);
    assert.equal(clash('בלילה'), true);
    assert.equal(clash('צמוד'), false);
    assert.equal(clash('בלובי'), false);
    assert.equal(clash('בקשה חופפת'), true);
    assert.equal(clash('קיים'), true);
    // With whom, for the hover card.
    assert.deepEqual(list.find((booking: any) => booking.title === 'קיים').clashWith, ['בקשה חופפת']);
    assert.deepEqual(list.find((booking: any) => booking.title === 'ארוך').clashWith, ['בלילה']);
    const shown = list.find((booking: any) => booking.eventId === long.id);
    assert.deepEqual(bookingSpan(shown), { allDay: false, start: `${day(1)}T10:00`, end: `${day(3)}T09:00` });
    // Asked for its last day only: still shown, and still marked (the clash is outside the dates asked for).
    const lastDay = await bookings(t1, day(3), day(3), hall.id);
    assert.deepEqual(titles(lastDay), ['ארוך', 'צמוד']);
    assert.equal(lastDay.find((booking: any) => booking.title === 'ארוך').clash, true);
  });

  test('the requests window: a pending request that books a place says who it waits for', async () => {
    const { day } = nextWeek();
    // "חסימה": dates blocked for S1 by T1 - at the place, and without a place.
    await admin('POST', '/api/events', { title: 'חסימה', startDate: day(1), endDate: day(1), unitId: T1.id, categoryId: 'C-EVENT', blockedUnits: [S1.id] });
    const blocked = await ask(s1, 'הוספה', { subject: 'חסימה', changes: event(S1.id, day(1), '08:00', '09:00', { title: 'בחסימה' }) });
    const blockedNowhere = await ask(s1, 'הוספה', { subject: 'חסימה', changes: event(S1.id, day(1), '10:00', '11:00', { title: 'בחסימה בלי מקום', locationId: '' }) });
    // "כפילות": the same event in the מסגרת above.
    await admin('POST', '/api/events', { title: 'כפול', startDate: day(2), endDate: day(2), unitId: T1.id, categoryId: 'C-EVENT' });
    const twin = await ask(s1, 'הוספה', { subject: 'כפילות', changes: event(S1.id, day(2), '14:00', '15:00', { title: 'כפול' }) });
    // "מופע": a locked event moved to the place; and a locked event at the place asked to be deleted.
    const locked = await admin('POST', '/api/events', event(S1.id, day(3), '18:00', '19:00', { title: 'נעול', locationId: '', locked: true }));
    const lockedMove = await ask(s1, 'עדכון', { subject: 'מופע', targetId: locked.id, changes: { locationId: hall.id } });
    const lockedHere = await admin('POST', '/api/events', event(S1.id, day(4), '18:00', '19:00', { title: 'נעול במקום', locked: true }));
    const lockedRemoval = await ask(s1, 'מחיקה', { subject: 'מופע', targetId: lockedHere.id });
    // "אישור": its step line as before.
    const asked = await ask(s2, 'הוספה', { changes: event(S2.id, day(5), '10:00', '11:00', { title: 'מבוקש' }) });

    const list = await s1.reopen()('GET', '/api/requests');
    const note = (request: any) => list.find((candidate: any) => candidate.id === request.id).stepNote;
    assert.equal(note(blocked), 'ממתין לאישור מסגרת עליונה 1');
    assert.equal(note(twin), 'ממתין לאישור מנהל מערכת');
    assert.equal(note(lockedMove), 'ממתין לאישור מנהל מערכת');
    assert.equal(note(blockedNowhere), undefined, 'no place booked: no line');
    assert.equal(note(lockedRemoval), undefined, 'a deletion books nothing');
    assert.equal(note(asked), 'ממתין לאישור מסגרת מחלקה 1');
    // The same line as "לוח מיקומים", for an administrator too.
    assert.equal((await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === blocked.id).stepNote, 'ממתין לאישור מסגרת עליונה 1');
    // Decided: no longer waiting, no line.
    await t1.reopen()('POST', `/api/requests/${blocked.id}/reject`, { reason: '' });
    assert.equal((await s1.reopen()('GET', '/api/requests')).find((candidate: any) => candidate.id === blocked.id).stepNote, undefined);
  });

  test('the month shared with the other views: a week across two months never moves it back', () => {
    // Opening: the week of today in today's month, else the 1st of the month.
    assert.equal(openingDate('2026-12', '2026-12-01'), '2026-12-01');
    assert.equal(openingDate('2026-12', '2026-12-17'), '2026-12-17');
    assert.equal(openingDate('2027-02', '2026-12-17'), '2027-02-01');
    // First: a week with a day in the month set now keeps it - the bug case (1.12.2026 from December),
    // opening on the week of Mon 30.11 from December, and the week of 1.12 seen from November.
    assert.equal(weekMonth('2026-11-29', '2026-12', '2026-12-01'), '2026-12');
    assert.equal(weekMonth('2026-11-29', '2026-12', '2026-11-30'), '2026-12');
    assert.equal(weekMonth('2026-11-29', '2026-11', '2026-12-01'), '2026-11');
    assert.equal(weekMonth('2026-11-29', '2026-11', '2026-11-28'), '2026-11');
    assert.equal(weekMonth('2026-11-29', '2026-12', '2027-03-10'), '2026-12');
    // Then: the week of today, from a month not in it, takes today's month (even where its Thursday is in another).
    assert.equal(weekMonth('2026-11-22', '2026-12', '2026-11-28'), '2026-11');
    assert.equal(weekMonth('2026-11-29', '2027-03', '2026-12-01'), '2026-12');
    assert.equal(weekMonth('2026-12-27', '2027-03', '2027-01-01'), '2027-01', 'its Thursday is 31.12, today 1.1');
    // Else: the month of its Thursday (29.11-5.12 -> 3.12; 25.10-31.10 -> October).
    assert.equal(weekMonth('2026-11-29', '2027-03', '2027-03-10'), '2026-12');
    assert.equal(weekMonth('2026-10-25', '2027-03', '2027-03-10'), '2026-10');
    // A week inside one month: that month.
    assert.equal(weekMonth('2026-12-06', '2026-11', '2027-03-10'), '2026-12');
    // December to January (27.12.2026-2.1.2027): the month set now while in it, from either side.
    assert.equal(weekMonth('2026-12-27', '2026-12', '2027-01-01'), '2026-12');
    assert.equal(weekMonth('2026-12-27', '2027-01', '2026-12-30'), '2027-01');
    assert.equal(weekMonth('2026-12-27', '2027-01', '2027-03-10'), '2027-01');
    assert.equal(weekMonth('2026-12-27', '2026-12', '2027-03-10'), '2026-12');
    assert.equal(weekMonth('2026-12-27', '2027-05', '2027-03-10'), '2026-12', 'its Thursday is 31.12');
    // Back a week from January, today 1.1: December (its Thursday).
    assert.equal(weekMonth('2026-12-20', '2027-01', '2027-01-01'), '2026-12');
  });

  test('the views: what may be printed, and where ?view=places goes', () => {
    // Printed: the month view and the list only.
    assert.deepEqual((['month', 'list', 'year', 'places'] as const).map(isPrintableView), [true, true, false, false]);
    // The address bar: the SharePoint version opens on any view; the server version has no list and no places.
    assert.equal(startView('places', true), 'places');
    assert.equal(startView('list', true), 'list');
    assert.equal(startView('places', false), 'month');
    assert.equal(startView('list', false), 'month');
    assert.equal(startView('year', false), 'year');
    // Left for the month only once who is logged in and the lists are known, and only without a place to see.
    assert.equal(leavePlaces('places', false, true, true), true);
    assert.equal(leavePlaces('places', true, true, true), false);
    assert.equal(leavePlaces('places', false, false, true), false, 'still checking who is logged in');
    assert.equal(leavePlaces('places', false, true, false), false, 'the lists are not loaded yet');
    assert.equal(leavePlaces('month', false, true, true), false);
  });

  test('the helpers: blocks, the words on them, the "כל היום" row and clashes', () => {
    // Without both times: the "כל היום" row, over its days; 24:00 is the next midnight.
    assert.deepEqual(bookingSpan({ startDate: '2032-01-01', endDate: '2032-01-02', startTime: '', endTime: '' }), { allDay: true, start: '2032-01-01', end: '2032-01-03' });
    assert.deepEqual(bookingSpan({ startDate: '2032-01-01', endDate: '2032-01-01', startTime: '10:00', endTime: '' }), { allDay: true, start: '2032-01-01', end: '2032-01-02' });
    assert.deepEqual(bookingSpan({ startDate: '2032-01-01', endDate: '2032-01-01', startTime: '22:00', endTime: '24:00' }), { allDay: false, start: '2032-01-01T22:00', end: '2032-01-02T00:00' });
    // The words on the boxes, the hover card and the column heads (2031-11-09 is a Sunday).
    assert.equal(hoursText({ startDate: '2031-11-10', endDate: '2031-11-10', startTime: '10:00', endTime: '12:00' }), '10:00–12:00');
    assert.equal(hoverWhen({ startDate: '2031-11-10', endDate: '2031-11-10', startTime: '10:00', endTime: '12:00' }), 'יום ב׳, 10/11/2031 · 10:00–12:00');
    assert.equal(hoverWhen({ startDate: '2031-11-10', endDate: '2031-11-12', startTime: '10:00', endTime: '09:00' }), 'יום ב׳, 10/11/2031 10:00 – יום ד׳, 12/11/2031 09:00');
    // On the box: the hours; across days the first and last day with their times, on each day's piece.
    assert.equal(boxWhen({ startDate: '2031-11-10', endDate: '2031-11-10', startTime: '10:00', endTime: '12:00' }), '10:00–12:00');
    assert.equal(boxWhen({ startDate: '2031-11-15', endDate: '2031-11-16', startTime: '09:00', endTime: '13:00' }), '15/11 09:00 – 16/11 13:00');
    assert.equal(boxWhen({ startDate: '2031-11-15', endDate: '2031-11-16', startTime: '', endTime: '' }), '');
    assert.equal(boxWhen({ startDate: '2031-11-15', endDate: '', startTime: '09:00', endTime: '13:00' }), '09:00–13:00');
    // The "כל היום" row: only when a booking of the week has no hours.
    const timed = { startDate: '2031-11-10', endDate: '2031-11-11', startTime: '10:00', endTime: '09:00' };
    assert.equal(hasAllDay([]), false);
    assert.equal(hasAllDay([timed]), false);
    assert.equal(hasAllDay([timed, { ...timed, endTime: '' }]), true);
    assert.equal(dayName('2031-11-09'), 'יום א׳');
    assert.equal(dayName('2031-11-14'), 'יום ו׳');
    assert.equal(dayName('2031-11-15'), 'שבת');
    assert.equal(dayDate('2031-11-15'), '15/11');
    assert.deepEqual(weekLine('2031-11-09'), { number: 46, range: '09/11/2031 – 15/11/2031' });
    const at = (eventId: string, locationId: string, startTime: string, endTime: string) => ({
      eventId, locationId, title: eventId, startDate: '2032-01-01', endDate: '2032-01-01', startTime, endTime, clash: false, clashWith: [] as string[],
    });
    const marked = markClashes([at('a', 'L1', '10:00', '11:00'), at('a', 'L1', '10:30', '11:30'), at('b', 'L1', '11:00', '12:00'), at('c', 'L2', '10:00', '12:00')]);
    // The same event (an event and its pending change) never clashes with itself; touching ends do not clash.
    assert.deepEqual(marked.map((booking) => booking.clash), [false, true, true, false]);
    assert.deepEqual(marked.map((booking) => booking.clashWith), [[], ['b'], ['a'], []]);
  });
});
