// Places by מסגרת and classification (SharePoint version, package 4 stage 3): every editor manages
// the places of their own מסגרת and the ones beneath it; a place's classification ("מקומי",
// "משותף", "ציבורי") decides which events may choose it - for an administrator's events too; a
// place from before has none and is "ציבורי"; a top מסגרת has no "מקומי"; an existing event keeps
// its place after a narrowing, and a request sent before it is still approved; the warning count.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import fs from 'node:fs/promises';
import path from 'node:path';
import { decodeSettings } from '../client/src/files/dataDecode.ts';
import { LOCATIONS_NOT_ALLOWED } from '../client/src/files/locations.ts';
import {
  classificationChoices, classificationHint, classificationOf, locationChoiceNeedsCheck, locationChoiceProblem, locationNotChoosable,
  managesLocations, mayChooseLocation, mayManageLocation, mayViewLocation, narrowedCount, narrowedLayerCount, narrowingWarning, newClassification,
} from '../client/src/locationRules.ts';
import type { Location, Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { readComponent } from './source.ts';

/** A file of client/src (a screen split over several files: all of them, see PARTS). */
const read = async (file: string) => readComponent(file);
const refusedWith = (status: number, message: string) => (error: any) => refused(status)(error) && error.message === message;

// T1 > S1 > S1a; T1 > S1b (beside S1); T2 > S2 (another group).
const UNITS: Unit[] = [
  { id: 'T1', parentId: '' }, { id: 'S1', parentId: 'T1' }, { id: 'S1a', parentId: 'S1' }, { id: 'S1b', parentId: 'T1' },
  { id: 'T2', parentId: '' }, { id: 'S2', parentId: 'T2' },
].map((unit) => ({ name: unit.id, color: '#000000', order: 1, icon: '', ...unit })) as Unit[];
const place = (unitId: string, classification?: Location['classification']): Location =>
  ({ id: `L-${unitId}`, name: `מקום ${unitId}`, unitId, order: 1, ...(classification ? { classification } : {}) });

describe('places by classification: the rules (SharePoint version)', () => {
  test('who may choose: מקומי / משותף / ציבורי × same, beneath, above, beside, another group, a layer', () => {
    const may = (location: Location, unitId: string, layerId = '') => mayChooseLocation(location, { unitId, layerId }, UNITS);
    const local = place('S1', 'מקומי');
    const shared = place('S1', 'משותף');
    const open = place('S1', 'ציבורי');
    // The responsible מסגרת, the one beneath it.
    for (const location of [local, shared, open]) {
      assert.equal(may(location, 'S1'), true, `${location.classification}: same`);
      assert.equal(may(location, 'S1a'), true, `${location.classification}: beneath`);
    }
    // Above and beside (the same group): "משותף" and "ציבורי" only - "מקומי" is not for the מסגרת above (user's "2").
    assert.equal(may(local, 'T1'), false, 'local: above');
    assert.equal(may(local, 'S1b'), false, 'local: beside');
    assert.equal(may(shared, 'T1'), true, 'shared: the top of the group');
    assert.equal(may(shared, 'S1b'), true, 'shared: beside, the whole group');
    assert.equal(may(open, 'T1'), true);
    assert.equal(may(open, 'S1b'), true);
    // Another group: "ציבורי" only.
    for (const unitId of ['T2', 'S2']) {
      assert.equal(may(local, unitId), false);
      assert.equal(may(shared, unitId), false);
      assert.equal(may(open, unitId), true);
    }
    // A layer's event (no מסגרת): "ציבורי" only.
    assert.equal(may(local, '', 'Y1'), false);
    assert.equal(may(shared, '', 'Y1'), false);
    assert.equal(may(open, '', 'Y1'), true);
    // "משותף" of a deeper place: still the whole group of its top מסגרת.
    assert.equal(may(place('S1a', 'משותף'), 'S1b'), true);
    assert.equal(may(place('S1a', 'מקומי'), 'S1'), false, 'local of S1a: not S1 above it');
  });

  test('a place from before (no classification, or an unknown one) is "ציבורי"; a top מסגרת has no "מקומי"', () => {
    assert.equal(classificationOf(place('S1'), UNITS), 'ציבורי');
    assert.equal(classificationOf({ ...place('S1'), classification: 'x' as any }, UNITS), 'ציבורי');
    assert.equal(mayChooseLocation(place('S1'), { unitId: 'S2' }, UNITS), true);
    // "מקומי" stored for a top מסגרת counts as "משותף": its whole group.
    assert.equal(classificationOf(place('T1', 'מקומי'), UNITS), 'משותף');
    assert.equal(mayChooseLocation(place('T1', 'מקומי'), { unitId: 'S1b' }, UNITS), true);
    assert.equal(mayChooseLocation(place('T1', 'מקומי'), { unitId: 'S2' }, UNITS), false);
    // The choices offered, and where a new place starts.
    assert.deepEqual(classificationChoices(UNITS, 'T1'), ['משותף', 'ציבורי']);
    assert.deepEqual(classificationChoices(UNITS, 'S1'), ['מקומי', 'משותף', 'ציבורי']);
    assert.equal(newClassification(UNITS, 'T1'), 'משותף');
    assert.equal(newClassification(UNITS, 'S1a'), 'מקומי');
    // A מסגרת that became a top one (its parent gone from the tree): no "מקומי" either.
    const moved = UNITS.map((unit) => (unit.id === 'S1' ? { ...unit, parentId: '' } : unit));
    assert.equal(classificationOf(place('S1', 'מקומי'), moved), 'משותף');
    // Read from the file: kept when known, left out when not.
    const settings = (locations: unknown[]) => JSON.stringify({ users: [], units: UNITS, categories: [], statuses: [], layers: [], locations, settings: {}, backups: [], eventFiles: [] });
    const decoded = decodeSettings(settings([place('S1'), place('S2', 'מקומי'), { ...place('T2'), classification: 'אחר' }])).locations!;
    assert.deepEqual(decoded.map((location) => location.classification), [undefined, 'מקומי', undefined]);
    assert.ok(!('classification' in decoded[0]), 'no field added for an old place');
  });

  test('who manages and who sees the bookings: an editor, their מסגרת and beneath; an administrator, any', () => {
    const editor = (unitId: string) => ({ role: EDITOR, unitId });
    const admin = { role: 'מנהל מערכת', unitId: '' };
    // A middle editor: their own and beneath - not above, not beside, not another group.
    assert.equal(mayManageLocation(editor('S1'), UNITS, 'S1'), true);
    assert.equal(mayManageLocation(editor('S1'), UNITS, 'S1a'), true);
    assert.equal(mayManageLocation(editor('S1'), UNITS, 'T1'), false);
    assert.equal(mayManageLocation(editor('S1'), UNITS, 'S1b'), false);
    assert.equal(mayManageLocation(editor('S1'), UNITS, 'S2'), false);
    // The deepest one: their own only.
    assert.equal(mayManageLocation(editor('S1a'), UNITS, 'S1a'), true);
    assert.equal(mayManageLocation(editor('S1a'), UNITS, 'S1'), false);
    // A top editor: the whole group.
    assert.equal(mayManageLocation(editor('T1'), UNITS, 'S1a'), true);
    assert.equal(mayManageLocation(editor('T1'), UNITS, 'T2'), false);
    assert.equal(mayManageLocation(admin, UNITS, 'S2'), true);
    // The "מיקומים" tab: every editor, an administrator; not a visitor.
    assert.equal(managesLocations(editor('S1a'), UNITS), true);
    assert.equal(managesLocations(admin, UNITS), true);
    assert.equal(managesLocations(null, UNITS), false);
    // "לוח מיקומים": the same people.
    assert.equal(mayViewLocation(editor('S1'), UNITS, place('S1a')), true);
    assert.equal(mayViewLocation(editor('S1a'), UNITS, place('S1')), false);
    assert.equal(mayViewLocation(editor('S1b'), UNITS, place('S1')), false);
    assert.equal(mayViewLocation(null, UNITS, place('S1')), false);
  });

  test('when a save checks the choice: new, or the place or the owner changed - not a category or a drag', () => {
    const local = place('S1', 'מקומי');
    const event = (extra: Record<string, unknown> = {}) => ({ unitId: 'S2', layerId: '', locationId: local.id, categoryId: 'C', ...extra });
    assert.equal(locationChoiceProblem([local], UNITS, event()), locationNotChoosable(local.name, false));
    assert.equal(locationChoiceProblem([local], UNITS, event({ unitId: '', layerId: 'Y' })), locationNotChoosable(local.name, true));
    // Kept: an existing event whose place and owner stay (another category, other dates).
    assert.equal(locationChoiceProblem([local], UNITS, event({ categoryId: 'D', startDate: '2031-01-02' }), event()), '');
    assert.equal(locationChoiceNeedsCheck(event({ categoryId: 'D' }), event()), false);
    // Checked: another owner, or another place.
    assert.equal(locationChoiceProblem([local], UNITS, event(), event({ unitId: 'T2' })), locationNotChoosable(local.name, false));
    assert.equal(locationChoiceProblem([local], UNITS, event(), event({ locationId: '' })), locationNotChoosable(local.name, false));
    // A place typed in, or none: nothing to check.
    assert.equal(locationChoiceProblem([local], UNITS, event({ locationId: '' })), '');
    assert.equal(locationNotChoosable('אולם', false), 'המסגרת של המופע לא יכולה לבחור את המיקום "אולם".');
    assert.equal(locationNotChoosable('אולם', true), 'במופע של שכבה אפשר לבחור רק מיקום ציבורי. "אולם" אינו ציבורי.');
  });

  test('the narrowing count: future events allowed now and not after; the warning in words', () => {
    const open = place('S1', 'ציבורי');
    const at = (unitId: string, endDate = '2031-01-01', layerId = '') => ({ unitId, layerId, endDate, locationId: open.id });
    const events = [at('S1'), at('S1a'), at('S1b'), at('S2'), at('T2'), at('', '2031-01-01', 'Y'), at('S2', '2020-01-01'), { ...at('S2'), locationId: 'L-OTHER' }];
    const count = (next: Partial<Location>) => narrowedCount(events, open, { unitId: open.unitId, ...next }, UNITS, '2026-11-25');
    // To "משותף": another group and the layer (the past one and another place do not count).
    assert.equal(count({ classification: 'משותף' }), 3);
    // To "מקומי": also the one beside.
    assert.equal(count({ classification: 'מקומי' }), 4);
    assert.equal(count({ classification: 'ציבורי' }), 0);
    // Another responsible מסגרת, "מקומי": S1 itself is no longer allowed.
    assert.equal(count({ unitId: 'S1a', classification: 'מקומי' }), 5);
    // Wider: nothing.
    assert.equal(narrowedCount(events, place('S1', 'מקומי'), { unitId: 'S1', classification: 'ציבורי' }, UNITS, '2026-11-25'), 0);
    // Of them, layer events: only the one future layer event at the place, whatever the narrowing.
    const layers = (next: Partial<Location>) => narrowedLayerCount(events, open, { unitId: open.unitId, ...next }, UNITS, '2026-11-25');
    assert.equal(layers({ classification: 'משותף' }), 1);
    assert.equal(layers({ classification: 'מקומי' }), 1);
    assert.equal(layers({ classification: 'ציבורי' }), 0);
    assert.equal(narrowedLayerCount(events, place('S1', 'משותף'), { unitId: 'S1', classification: 'מקומי' }, UNITS, '2026-11-25'), 0);
    assert.deepEqual(narrowingWarning(6, 'מקומי', 'מרכז חיפה', 'מחוז צפון'), {
      title: 'יש 6 מופעים עתידיים של מסגרות אחרות במיקום הזה.',
      text: "הם יישארו כמו שהם. מעכשיו רק 'מרכז חיפה' והמסגרות שמתחתיה יוכלו לבחור את המיקום במופעים חדשים.",
    });
    assert.deepEqual(narrowingWarning(1, 'משותף', 'מרכז חיפה', 'מחוז צפון'), {
      title: 'יש מופע עתידי אחד של מסגרת אחרת במיקום הזה.',
      text: "הוא יישאר כמו שהוא. מעכשיו רק הקבוצה של 'מחוז צפון' תוכל לבחור את המיקום במופעים חדשים.",
    });
    // Layer events among them: the title names layers too.
    assert.deepEqual(narrowingWarning(4, 'משותף', 'מרכז חיפה', 'מחוז צפון', 1), {
      title: 'יש 4 מופעים עתידיים של מסגרות אחרות או של שכבות במיקום הזה.',
      text: "הם יישארו כמו שהם. מעכשיו רק הקבוצה של 'מחוז צפון' תוכל לבחור את המיקום במופעים חדשים.",
    });
    assert.deepEqual(narrowingWarning(1, 'מקומי', 'מרכז חיפה', 'מחוז צפון', 1), {
      title: 'יש מופע עתידי אחד של מסגרת אחרת או של שכבה במיקום הזה.',
      text: "הוא יישאר כמו שהוא. מעכשיו רק 'מרכז חיפה' והמסגרות שמתחתיה יוכלו לבחור את המיקום במופעים חדשים.",
    });
    assert.equal(classificationHint('ציבורי', 'א', 'ב'), 'כל המסגרות יוכלו לבחור אותו במופעים.');
    assert.equal(classificationHint('משותף', 'א', 'ב'), "כל הקבוצה של 'ב' תוכל לבחור אותו במופעים.");
    assert.equal(classificationHint('מקומי', 'א', 'ב'), "המסגרת 'א' והמסגרות שמתחתיה יוכלו לבחור אותו במופעים.");
  });

  test('the screens: the tab for every editor, the column, the choices, the form\'s list by the event\'s מסגרת', async () => {
    const tab = (await read('LocationsTab.tsx')).replace(/\s+/g, ' ');
    assert.match(tab, /<th>סיווג<\/th>/);
    // The legend is drawn by the choices shared with "מרחבים" (ResponsibleUnitFields.tsx).
    assert.match(tab, /<ClassificationChoices legend="מי יכול לבחור את המיקום"/);
    assert.match(tab, /<legend>\{legend\}<\/legend>/);
    assert.match(tab, /classificationChoices\(units, form\.unitId\)/);
    assert.match(tab, /className="color-warning" role="alert"/);
    assert.ok(tab.includes('כל עורך מוסיף מיקומים למסגרת שלו ולמסגרות שמתחתיה. הסיווג קובע מי יכול לבחור את המיקום במופע. מופע במיקום נשלח לאישור המסגרת האחראית עליו.'));
    const css = await read('styles.css');
    for (const colors of ['#fff5e0', '#f0c674', '#7a4f00', '#e8f3ff', '#9cc6f2', '#0b4f99', '#eaf6ec', '#9ed3a8', '#1d6b2c']) assert.ok(css.includes(colors), colors);
    assert.match(await read('SettingsPage.tsx'), /const placesTab = FILE_ONLY && managesLocations\(currentUser, units\);/);
    const form = await read('EventForm.tsx');
    assert.match(form, /const offeredPlaces = FILE_ONLY \? locations\.filter\(\(location\) => choosable\(location, form\)\) : locations;/);
    // Wording: "מסגרת", never "יחידה"; "קבוצה", never "ענף".
    for (const file of ['LocationsTab.tsx', 'locationRules.ts', 'files/locations.ts']) {
      const text = await read(file);
      assert.ok(!text.includes('יחידה') && !text.includes('ענף'), file);
    }
  });
});

describe('places by classification: saving (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  let s1: Api;
  let s1a: Api;
  let t1: Api;
  let s2: Api;
  let T1: any;
  let S1: any;
  let S1a: any;
  let S1b: any;
  let T2: any;
  let S2: any;
  let layer: any;
  let day = 0;
  const date = () => {
    day += 1;
    return new Date(Date.UTC(2032, 0, 1 + day * 3)).toISOString().slice(0, 10);
  };
  const at = (locationId: string, unitId: string, extra: Record<string, unknown> = {}) => {
    const startDate = date();
    return { title: `במקום ${day}`, startDate, endDate: startDate, startTime: '10:00', endTime: '11:00', unitId, categoryId: 'C-EVENT', locationId, location: '', ...extra };
  };
  const events = async () => admin.reopen()('GET', '/api/events?internal=1');
  const findEvent = async (id: string) => (await events()).find((candidate: any) => candidate.id === id);
  const editor = async (username: string, unitId: string) => {
    await admin('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId });
    const api = site.visitor();
    await api.login(username);
    return api;
  };
  const narrowing = (api: Api, id: string, body: Record<string, unknown>) => api.reopen()('POST', `/api/locations/${id}/narrowing`, body);

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    T1 = await admin('POST', '/api/units', { name: 'מחוז', parentId: '' });
    S1 = await admin('POST', '/api/units', { name: 'מרכז', parentId: T1.id });
    S1a = await admin('POST', '/api/units', { name: 'צוות', parentId: S1.id });
    S1b = await admin('POST', '/api/units', { name: 'מרכז שכן', parentId: T1.id });
    T2 = await admin('POST', '/api/units', { name: 'מחוז אחר', parentId: '' });
    S2 = await admin('POST', '/api/units', { name: 'מרכז אחר', parentId: T2.id });
    t1 = await editor('ct1', T1.id);
    s1 = await editor('cs1', S1.id);
    s1a = await editor('cs1a', S1a.id);
    s2 = await editor('cs2', S2.id);
    layer = await admin('POST', '/api/layers', { name: 'גוף חוץ', color: '#8250df', kind: 'מופעים', editors: [], order: 1, icon: '' });
  });
  after(() => site.close());

  test('a middle editor adds, edits and deletes places of their מסגרת and beneath it, any classification', async () => {
    const mine = await s1('POST', '/api/locations', { name: 'חדר מרכז', unitId: S1.id, classification: 'מקומי' });
    assert.equal(mine.classification, 'מקומי');
    const beneath = await s1('POST', '/api/locations', { name: 'חדר צוות', unitId: S1a.id, classification: 'ציבורי' });
    assert.equal(beneath.classification, 'ציבורי', 'every editor may choose "ציבורי"');
    // Not above, not beside, not another group - with the reason.
    const notAllowed = refusedWith(403, LOCATIONS_NOT_ALLOWED);
    await assert.rejects(s1('POST', '/api/locations', { name: 'למעלה', unitId: T1.id }), notAllowed);
    await assert.rejects(s1('POST', '/api/locations', { name: 'שכן', unitId: S1b.id }), notAllowed);
    await assert.rejects(s1('POST', '/api/locations', { name: 'אחר', unitId: S2.id }), notAllowed);
    await assert.rejects(s1('PUT', `/api/locations/${mine.id}`, { unitId: T1.id }), notAllowed);
    // Edited within reach; the editor beneath may not touch the one of the מסגרת above, nor move theirs up.
    assert.equal((await s1('PUT', `/api/locations/${mine.id}`, { classification: 'משותף' })).classification, 'משותף');
    await assert.rejects(s1a('PUT', `/api/locations/${mine.id}`, { name: 'שלי' }), notAllowed);
    await assert.rejects(s1a('DELETE', `/api/locations/${mine.id}`), notAllowed);
    await assert.rejects(s1a('PUT', `/api/locations/${beneath.id}`, { unitId: S1.id }), notAllowed);
    assert.equal((await s1a('PUT', `/api/locations/${beneath.id}`, { name: 'חדר צוות 2' })).name, 'חדר צוות 2');
    // Moved beneath: kept when not sent.
    assert.equal((await s1.reopen()('PUT', `/api/locations/${mine.id}`, { unitId: S1a.id })).classification, 'משותף', 'kept when not sent');
    // A classification that is not one: refused.
    await assert.rejects(s1('POST', '/api/locations', { name: 'שגוי', unitId: S1.id, classification: 'פרטי' }), refused(400));
    // Names stay unique across the site.
    await assert.rejects(s2('POST', '/api/locations', { name: 'חדר צוות 2', unitId: S2.id }), refusedWith(400, 'השם כבר קיים'));
    await s1.reopen()('DELETE', `/api/locations/${beneath.id}`);
  });

  test('a top מסגרת has no "מקומי": saved as "משותף"; a place added without a classification is "ציבורי"', async () => {
    const top = await t1('POST', '/api/locations', { name: 'אולם מחוז', unitId: T1.id, classification: 'מקומי' });
    assert.equal(top.classification, 'משותף');
    // Added without it (an old page, say): no field, "ציבורי" - S2 of another group may book it.
    const plain = await admin('POST', '/api/locations', { name: 'ישן', unitId: S1.id });
    assert.equal(plain.classification, undefined);
    const settings = JSON.parse(await fs.readFile(path.join(site.dataDir!, 'calendar-settings.txt'), 'utf8'));
    assert.ok(!('classification' in settings.locations.find((location: any) => location.id === plain.id)));
    assert.ok((await admin('POST', '/api/events', at(plain.id, S2.id))).id);
    // A local place moved to a top מסגרת becomes "משותף".
    const moving = await t1.reopen()('POST', '/api/locations', { name: 'עובר', unitId: S1.id, classification: 'מקומי' });
    assert.equal((await t1.reopen()('PUT', `/api/locations/${moving.id}`, { unitId: T1.id })).classification, 'משותף');
  });

  test('saving an event: only a place its מסגרת may choose - for an administrator too; a layer, "ציבורי" only', async () => {
    const local = await admin('POST', '/api/locations', { name: 'מקומי של מרכז', unitId: S1.id, classification: 'מקומי' });
    const shared = await admin('POST', '/api/locations', { name: 'משותף של מרכז', unitId: S1.id, classification: 'משותף' });
    const open = await admin('POST', '/api/locations', { name: 'ציבורי של מרכז', unitId: S1.id, classification: 'ציבורי' });
    const notFor = (name: string) => refusedWith(400, `המסגרת של המופע לא יכולה לבחור את המיקום "${name}".`);
    // An administrator: the same rule.
    assert.ok(await admin('POST', '/api/events', at(local.id, S1a.id)));
    await assert.rejects(admin('POST', '/api/events', at(local.id, T1.id)), notFor(local.name), 'local: the מסגרת above');
    await assert.rejects(admin('POST', '/api/events', at(local.id, S1b.id)), notFor(local.name), 'local: beside');
    assert.ok(await admin('POST', '/api/events', at(shared.id, S1b.id)), 'shared: beside');
    await assert.rejects(admin('POST', '/api/events', at(shared.id, S2.id)), notFor(shared.name), 'shared: another group');
    assert.ok(await admin('POST', '/api/events', at(open.id, S2.id)));
    // A layer's event.
    const inLayer = (locationId: string) => at(locationId, '', { layerId: layer.id });
    await assert.rejects(admin('POST', '/api/events', inLayer(shared.id)), refusedWith(400, `במופע של שכבה אפשר לבחור רק מיקום ציבורי. "${shared.name}" אינו ציבורי.`));
    assert.ok(await admin('POST', '/api/events', inLayer(open.id)));
    // An editor's request for a place not theirs to choose: refused when sent.
    await assert.rejects(
      s2.reopen()('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', note: '', changes: at(shared.id, S2.id) }), notFor(shared.name),
    );
    // The editor of the responsible מסגרת: their own place, saved directly.
    assert.ok(await s1.reopen()('POST', '/api/events', at(local.id, S1.id)));
  });

  test('narrowed: existing events keep their place (a drag, a title), a pending request is still approved; new ones may not', async () => {
    const hall = await admin('POST', '/api/locations', { name: 'אולם משתנה', unitId: S1.id, classification: 'ציבורי' });
    const other = await admin('POST', '/api/events', at(hall.id, S2.id, { title: 'של קבוצה אחרת' }));
    const beside = await admin('POST', '/api/events', at(hall.id, S1b.id, { title: 'של השכן' }));
    await admin('POST', '/api/events', at(hall.id, S1.id, { title: 'של המרכז עצמו' }));
    await admin('POST', '/api/events', at(hall.id, S2.id, { title: 'עבר', startDate: '2020-01-01', endDate: '2020-01-01' }));
    // A request sent while it is still "ציבורי" (another group books it: the responsible מסגרת approves).
    const asked = await s2.reopen()('POST', '/api/requests', { subject: 'אישור', action: 'הוספה', note: '', changes: at(hall.id, S2.id, { title: 'מבוקש' }) });
    // Deleted by its editor (to the recycle bin), to be restored after the narrowing.
    const binned = await admin('POST', '/api/events', at(hall.id, S2.id, { title: 'בסל' }));
    await admin.reopen()('DELETE', `/api/events/${binned.id}`);

    // The warning count, before saving: future events of others that would no longer be allowed.
    assert.deepEqual(await narrowing(s1, hall.id, { classification: 'משותף' }), { count: 1, layers: 0 });
    assert.deepEqual(await narrowing(s1, hall.id, { classification: 'מקומי' }), { count: 2, layers: 0 });
    assert.deepEqual(await narrowing(s1, hall.id, { unitId: S1a.id, classification: 'מקומי' }), { count: 3, layers: 0 });
    assert.deepEqual(await narrowing(s1, hall.id, { classification: 'ציבורי' }), { count: 0, layers: 0 });
    // A layer event at another public place: counted, and also among the layer events.
    const yard = await admin('POST', '/api/locations', { name: 'חצר משתנה', unitId: S1.id, classification: 'ציבורי' });
    await admin('POST', '/api/events', at(yard.id, '', { layerId: layer.id, title: 'של השכבה' }));
    await admin('POST', '/api/events', at(yard.id, S2.id, { title: 'של קבוצה אחרת בחצר' }));
    assert.deepEqual(await narrowing(s1, yard.id, { classification: 'משותף' }), { count: 2, layers: 1 });
    await assert.rejects(narrowing(s2, hall.id, { classification: 'מקומי' }), refused(403));
    await assert.rejects(narrowing(s1a, hall.id, { classification: 'מקומי' }), refused(403), 'the מסגרת beneath does not manage it');

    await s1.reopen()('PUT', `/api/locations/${hall.id}`, { classification: 'מקומי' });
    // Kept: a new title, a drag to other dates - by an administrator, saved directly.
    let kept = await admin.reopen()('PUT', `/api/events/${other.id}`, { title: 'שם חדש', version: other.version });
    const moved = date();
    kept = await admin.reopen()('PUT', `/api/events/${other.id}`, { startDate: moved, endDate: moved, version: kept.version });
    assert.equal(kept.locationId, hall.id);
    // ...and another category.
    assert.equal((await admin.reopen()('PUT', `/api/events/${beside.id}`, { categoryId: 'C-EVENT', description: 'x', version: beside.version })).locationId, hall.id);
    // An editor's change of the kept event is still sent (the place needs its approval), and approved.
    const change = await s2.reopen()('POST', '/api/requests', {
      subject: 'אישור', action: 'עדכון', note: '', targetId: other.id, changes: { title: 'שם שלישי' },
    });
    await s1.reopen()('POST', `/api/requests/${change.id}/approve`);
    assert.equal((await findEvent(other.id)).title, 'שם שלישי');
    // Sent before the narrowing: approved, the event is added at the place.
    await s1.reopen()('POST', `/api/requests/${asked.id}/approve`);
    assert.equal((await findEvent(asked.targetId)).locationId, hall.id);
    // Not kept: moved to another מסגרת that may not choose it, or a new event, or a restore (as new).
    const notFor = refusedWith(400, `המסגרת של המופע לא יכולה לבחור את המיקום "${hall.name}".`);
    const current = await findEvent(other.id);
    await assert.rejects(admin.reopen()('PUT', `/api/events/${current.id}`, { unitId: T2.id, version: current.version }), notFor);
    await assert.rejects(admin.reopen()('POST', '/api/events', at(hall.id, S2.id)), notFor);
    await assert.rejects(admin.reopen()('POST', `/api/deleted/${binned.id}/restore`), notFor);
    // Away and back: checked again (no longer its own place).
    const away = await admin.reopen()('PUT', `/api/events/${current.id}`, { locationId: '', location: 'בחוץ', version: current.version });
    await assert.rejects(admin.reopen()('PUT', `/api/events/${current.id}`, { locationId: hall.id, version: away.version }), notFor);
  });
});
