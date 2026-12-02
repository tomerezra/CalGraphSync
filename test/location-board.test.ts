// "לוח מיקומים" and the place chooser (SharePoint version, 10.11): the place list is offered in
// every category ("ללא מיקום" where no place is needed, the disabled prompt where one is); a place
// of the list in a category that does not need one keeps every rule of a place (hours, approval);
// the view's new name; its toolbar (buttons on the right, title in the middle, chooser on the left);
// the hours drawn (rows fill the screen, scrolling only when it has no room); the clash stripe and
// the gap between boxes.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { NeedsApprovalError } from '../client/src/files/approval.ts';
import {
  CHOOSE_PLACE, LOCATION_NEEDS_HOURS, LOCATION_REQUIRED, LOCATION_VIEW_NOT_ALLOWED, NO_PLACE, placeOptions,
} from '../client/src/locationRules.ts';
import { DAY_FROM, DAY_TO, slotTime, weekHours } from '../client/src/locationWeek.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { readComponent } from './source.ts';

/** A file of client/src (a screen split over several files: all of them, see PARTS). */
const read = (file: string) => readComponent(file);
const refusedWith = (status: number, message: string) => (error: any) => refused(status)(error) && error.message === message;

describe('the place chooser in every category (SharePoint version)', () => {
  const places = [{ id: 'L1', name: 'אולם' }, { id: 'L2', name: 'חדר 2' }];

  test('a category that does not need a place: "ללא מיקום" first, the places, then "אחר"', () => {
    const options = placeOptions(places, false, '');
    assert.deepEqual(options.map((option) => option.label), [NO_PLACE, 'אולם', 'חדר 2', 'אחר']);
    assert.deepEqual(options.map((option) => option.value), ['', 'L1', 'L2', 'other']);
    assert.ok(options.every((option) => !option.disabled), '"ללא מיקום" can be chosen');
    // Also once a place is chosen: back to none is a choice.
    assert.equal(placeOptions(places, false, 'L1')[0].label, NO_PLACE);
    assert.equal(NO_PLACE, 'ללא מיקום');
  });

  test('a category that needs a place: the disabled prompt only while nothing is chosen, never "ללא מיקום"', () => {
    const empty = placeOptions(places, true, '');
    assert.deepEqual(empty.map((option) => option.label), [CHOOSE_PLACE, 'אולם', 'חדר 2', 'אחר']);
    assert.equal(empty[0].disabled, true);
    assert.equal(CHOOSE_PLACE, 'יש לבחור מיקום');
    const chosen = placeOptions(places, true, 'L2');
    assert.deepEqual(chosen.map((option) => option.label), ['אולם', 'חדר 2', 'אחר']);
    assert.ok(!chosen.some((option) => option.label === NO_PLACE));
    assert.equal(placeOptions(places, true, 'other').length, 3);
  });

  test('the form offers the list whenever there are places (not on a holidays layer day) and builds it from placeOptions', () => {
    const form = read('EventForm.tsx');
    assert.match(form, /const offerList = FILE_ONLY && !holiday && locations\.length > 0;/);
    // Only the places the event's מסגרת may choose (see mayChooseLocation), package 4 stage 3.
    assert.match(form, /placeOptions\(offeredPlaces, placeRequired, placeChoice\)/);
    // "ללא מיקום" ('') must not turn the chooser to "אחר".
    assert.match(form, /setOtherChosen\(value === 'other'\)/);
  });
});

describe('saving with and without a place, by category (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** Editor of the top מסגרת T2, in another branch than the place's מסגרת. */
  let t2: Api;
  let T1: any;
  let T2: any;
  let room: any;
  let hall: any;
  let day = 0;
  const date = () => {
    day += 1;
    return new Date(Date.UTC(2033, 2, 1 + day * 3)).toISOString().slice(0, 10);
  };
  const event = (unitId: string, categoryId: string, extra: Record<string, unknown> = {}) => {
    const startDate = date();
    return { title: `מופע ${day}`, startDate, endDate: startDate, startTime: '10:00', endTime: '11:00', unitId, categoryId, locationId: '', location: '', ...extra };
  };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    T1 = await admin('POST', '/api/units', { name: 'עליונה 1', parentId: '' });
    T2 = await admin('POST', '/api/units', { name: 'עליונה 2', parentId: '' });
    await admin('POST', '/api/users', { username: 'ttt2', fullName: 'עורך ttt2', password: PASSWORD, role: EDITOR, unitId: T2.id });
    t2 = site.visitor();
    await t2.login('ttt2');
    room = await admin('POST', '/api/categories', { name: 'חדרים', color: '#953800', needsLocation: true });
    hall = await admin('POST', '/api/locations', { name: 'אולם', unitId: T1.id });
  });
  after(() => site.close());

  test('a category that does not need a place: saved without one ("ללא מיקום") and with one of the list', async () => {
    const none = await admin('POST', '/api/events', event(T1.id, 'C-EVENT'));
    assert.equal(none.location, '');
    assert.ok(!none.locationId);
    const placed = await admin('POST', '/api/events', event(T1.id, 'C-EVENT', { locationId: hall.id, location: hall.name }));
    assert.equal(placed.locationId, hall.id);
    // Back to "ללא מיקום" on an event at a place.
    const cleared = await admin('PUT', `/api/events/${placed.id}`, { locationId: '', location: '', version: placed.version });
    assert.ok(!cleared.locationId);
    assert.equal(cleared.location, '');
  });

  test('a category that needs a place: saving without one is refused', async () => {
    await assert.rejects(admin('POST', '/api/events', event(T1.id, room.id)), refusedWith(400, LOCATION_REQUIRED));
    const placed = await admin('POST', '/api/events', event(T1.id, room.id, { locationId: hall.id, location: hall.name }));
    await assert.rejects(admin('PUT', `/api/events/${placed.id}`, { locationId: '', location: '', version: placed.version }), refusedWith(400, LOCATION_REQUIRED));
  });

  test('a place of the list in a category that does not need one keeps the rules of a place: hours and approval', async () => {
    await assert.rejects(
      admin('POST', '/api/events', event(T1.id, 'C-EVENT', { locationId: hall.id, location: hall.name, startTime: '', endTime: '' })),
      refusedWith(400, LOCATION_NEEDS_HOURS),
    );
    // An editor of another branch: the place's מסגרת must approve.
    await assert.rejects(
      t2.reopen()('POST', '/api/events', event(T2.id, 'C-EVENT', { locationId: hall.id, location: hall.name })),
      (error: any) => error instanceof NeedsApprovalError && error.status === 403,
    );
    // Without a place, the same editor saves as before.
    await t2.reopen()('POST', '/api/events', event(T2.id, 'C-EVENT'));
  });
});

describe('"לוח מיקומים": the hours of the week (SharePoint version)', () => {
  const sunday = '2033-05-01';
  const timed = (startDate: string, startTime: string, endTime: string, endDate = startDate) => ({ startDate, endDate, startTime, endTime });

  test('07:00 to 19:00 when nothing is earlier or later', () => {
    assert.deepEqual([DAY_FROM, DAY_TO], [7, 19]);
    assert.deepEqual(weekHours([], sunday), { from: 7, to: 19 });
    assert.deepEqual(weekHours([timed('2033-05-02', '09:00', '17:30')], sunday), { from: 7, to: 19 });
  });

  test('widened to the earliest start (its whole hour) and the latest end (up to the whole hour)', () => {
    assert.deepEqual(weekHours([timed('2033-05-02', '06:30', '08:00'), timed('2033-05-04', '18:00', '20:15')], sunday), { from: 6, to: 21 });
    assert.deepEqual(weekHours([timed('2033-05-03', '05:00', '06:00')], sunday), { from: 5, to: 19 });
    assert.deepEqual(weekHours([timed('2033-05-03', '18:00', '21:00')], sunday), { from: 7, to: 21 });
    assert.deepEqual(weekHours([timed('2033-05-03', '22:00', '24:00')], sunday), { from: 7, to: 24 });
  });

  test('a booking across days: its first piece to midnight, its last piece from midnight', () => {
    assert.deepEqual(weekHours([timed('2033-05-02', '20:00', '09:00', '2033-05-03')], sunday), { from: 0, to: 24 });
    // Ending right at midnight takes nothing of the next day.
    assert.deepEqual(weekHours([timed('2033-05-02', '10:00', '24:00')], sunday), { from: 7, to: 24 });
  });

  test('only the week counts; bookings without hours (the "כל היום" row) do not', () => {
    // From the week before, ending Sunday 03:00: only its piece in this week.
    assert.deepEqual(weekHours([timed('2033-04-30', '08:00', '03:00', '2033-05-01')], sunday), { from: 0, to: 19 });
    // The week after, and one ending at this week's first midnight.
    assert.deepEqual(weekHours([timed('2033-05-08', '02:00', '23:00'), timed('2033-04-30', '22:00', '24:00')], sunday), { from: 7, to: 19 });
    assert.deepEqual(weekHours([{ startDate: '2033-05-02', endDate: '2033-05-02', startTime: '', endTime: '' }], sunday), { from: 7, to: 19 });
  });

  test('FullCalendar times', () => {
    assert.equal(slotTime(7), '07:00:00');
    assert.equal(slotTime(24), '24:00:00');
  });

  test('the view draws those hours, fills the height and makes short boxes one line', () => {
    const view = read('LocationView.tsx');
    assert.match(view, /slotMinTime=\{slotTime\(hours\.from\)\}/);
    assert.match(view, /slotMaxTime=\{slotTime\(hours\.to\)\}/);
    assert.match(view, /weekHours\(shown \?\? \[\], sunday\)/);
    assert.match(view, /\n\s+expandRows\n/);
    assert.match(view, /eventShortHeight=\{36\}/);
  });
});

describe('"לוח מיקומים": name, toolbar and look (SharePoint version)', () => {
  test('the new name on the view button, the title and the refusal', () => {
    assert.match(read('AppToolbar.tsx'), /label: 'לוח מיקומים'/);
    const view = read('LocationView.tsx');
    assert.match(view, /<h2>לוח מיקומים\{placeName \? ` – \$\{placeName\}` : ''\}<\/h2>/);
    assert.ok(LOCATION_VIEW_NOT_ALLOWED.endsWith('בלוח המיקומים'));
    for (const file of ['AppToolbar.tsx', 'LocationView.tsx', 'locationRules.ts', 'locationWeek.ts']) {
      assert.ok(!read(file).includes('לוח לפי מיקום'), file);
    }
  });

  test('the toolbar: previous, next and "היום" on the right, the title in the middle, the place chooser on the left', () => {
    const view = read('LocationView.tsx');
    const toolbar = view.slice(view.indexOf('<div className="location-toolbar">'), view.indexOf('<div className="location-calendar">'));
    // The buttons are the views' shared PeriodNav (TimelineNav.tsx): "previous", "next", then "היום".
    const order = ['<PeriodNav', 'prevLabel="השבוע הקודם"', 'nextLabel="השבוע הבא"', 'className="location-heading"', 'className="location-place"'];
    const at = order.map((piece) => toolbar.indexOf(piece));
    assert.ok(at.every((index) => index >= 0), JSON.stringify(at));
    assert.deepEqual([...at].sort((a, b) => a - b), at, 'in this order (right to left)');
    const nav = read('TimelineNav.tsx');
    const buttons = nav.slice(nav.indexOf('export function PeriodNav('), nav.indexOf('export function GraphHead('));
    const navOrder = ['className="yt-nav"', 'aria-label={prevLabel}', 'aria-label={nextLabel}', '>היום</button>'];
    const navAt = navOrder.map((piece) => buttons.indexOf(piece));
    assert.ok(navAt.every((index) => index >= 0), JSON.stringify(navAt));
    assert.deepEqual([...navAt].sort((a, b) => a - b), navAt, 'in this order (right to left)');
    const css = read('styles.css');
    assert.match(css, /\.location-toolbar \{\n {2}display: grid;\n {2}grid-template-columns: 1fr auto 1fr;/);
    assert.match(css, /\.location-heading \{\n {2}text-align: center;/);
  });

  test('a clash: a red stripe on the start edge inside the box (no outline around it); a gap between boxes side by side', () => {
    const css = read('styles.css');
    const clash = css.slice(css.indexOf('.location-calendar .fc-event.booking-clash {'));
    const rule = clash.slice(0, clash.indexOf('}'));
    assert.match(rule, /box-shadow: inset -4px 0 0 #cf222e/);
    assert.ok(!rule.includes('outline'));
    assert.match(css, /\.location-calendar \.fc-timegrid-event-harness > \.fc-timegrid-event \{\n {2}left: 2px;\n {2}right: 2px;/);
  });
});
