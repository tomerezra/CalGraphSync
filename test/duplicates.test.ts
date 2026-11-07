// The same event twice (SharePoint version only). Two events are the same when they have the same
// title (trimmed, inner spaces collapsed, case ignored), the same dates and the same owner (unit or
// layer); times, category, status and the rest do not count. In the same unit or layer it is
// refused everywhere an event is made or moved; in a unit above, the person is asked first - an
// administrator then saves, an editor sends a request.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import { DuplicateError } from '../client/src/files/rules.ts';
import { type Api, EDITOR, folderSite, PASSWORD, type Site } from './sites.ts';

const day = { startDate: '2027-05-10', endDate: '2027-05-11', categoryId: 'C-EVENT' };

/** Refused because the same event is in the same unit or layer, named in the message. */
const twin = (place: string) => (error: unknown) =>
  error instanceof DuplicateError && error.status === 409 && !error.ancestor && error.message === `מופע זהה כבר קיים ${place}.`;
/** Refused because the same event is in a unit above, named in the message. */
const twinAbove = (place: string) => (error: unknown) =>
  error instanceof DuplicateError && error.status === 409 && error.ancestor && error.message === `מופע זהה כבר קיים ${place}.`;

describe('the same event twice (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** The editor of the team ("צוות", beneath "אגף", beneath the top unit). */
  let editor: Api;
  /** The editor of the division, who can block the team's dates. */
  let divisionEditor: Api;
  let units: { division: string; team: string; other: string };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    const division = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT', color: '#cf222e' });
    const team = await admin('POST', '/api/units', { name: 'צוות', parentId: division.id, color: '#2da44e' });
    const other = await admin('POST', '/api/units', { name: 'אגף אחר', parentId: 'U-ROOT', color: '#1f6feb' });
    units = { division: division.id, team: team.id, other: other.id };
    await admin('POST', '/api/users', { username: 'team', fullName: 'עורכת צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
    editor = site.visitor();
    await editor.login('team');
    await admin('POST', '/api/users', { username: 'division', fullName: 'עורך אגף', password: PASSWORD, role: EDITOR, unitId: division.id });
    divisionEditor = site.visitor();
    await divisionEditor.login('division');
  });
  after(() => site.close());

  test('creating the same event in the same unit is refused, for an administrator and an editor alike', async () => {
    await admin('POST', '/api/events', { ...day, title: 'כנס שנתי', unitId: units.team });
    await assert.rejects(admin('POST', '/api/events', { ...day, title: 'כנס שנתי', unitId: units.team }), twin("במסגרת 'צוות'"));
    await assert.rejects(editor('POST', '/api/events', { ...day, title: 'כנס שנתי', unitId: units.team }), twin("במסגרת 'צוות'"));
    // A copy ("שכפול") is a new event like any other.
    const [original] = (await admin('GET', '/api/events')).filter((event: any) => event.title === 'כנס שנתי');
    const { id, version, ...copy } = original;
    await assert.rejects(admin('POST', '/api/events', copy), twin("במסגרת 'צוות'"));
    assert.equal((await admin('GET', '/api/events')).filter((event: any) => event.title === 'כנס שנתי').length, 1);
  });

  test('the title is compared trimmed, with inner spaces collapsed and case ignored; times, category and status do not count', async () => {
    await admin('POST', '/api/events', { ...day, title: 'Kick Off', unitId: units.team });
    await assert.rejects(
      admin('POST', '/api/events', {
        ...day, title: '  kick   OFF ', unitId: units.team, categoryId: 'C-MEETING', startTime: '09:00', endTime: '10:00', status: 'בוטל',
        location: 'אולם', description: 'אחר', internal: true,
      }),
      twin("במסגרת 'צוות'"),
    );
  });

  test('other dates, or another unit (above, beneath or in another branch), are allowed in that direction', async () => {
    await admin('POST', '/api/events', { ...day, title: 'סדנה', unitId: units.team });
    await admin('POST', '/api/events', { ...day, endDate: day.startDate, title: 'סדנה', unitId: units.team });
    await admin('POST', '/api/events', { ...day, startDate: '2027-05-09', title: 'סדנה', unitId: units.team });
    // Another branch, and a unit above a unit that has it: no question asked.
    await admin('POST', '/api/events', { ...day, title: 'סדנה', unitId: units.other });
    await admin('POST', '/api/events', { ...day, title: 'סדנה', unitId: units.division });
    await admin('POST', '/api/events', { ...day, title: 'סדנה', unitId: 'U-ROOT' });
    assert.equal((await admin('GET', '/api/events')).filter((event: any) => event.title === 'סדנה').length, 6);
  });

  test('events of the top unit and of a layer are refused twice too, and a layer has no units above it', async () => {
    await admin('POST', '/api/events', { ...day, title: 'אירוע ארגוני', unitId: 'U-ROOT' });
    await assert.rejects(admin('POST', '/api/events', { ...day, title: 'אירוע ארגוני', unitId: 'U-ROOT' }), twin("במסגרת 'הארגון'"));
    const layer = await admin('POST', '/api/layers', { name: 'גוף חיצוני', color: '#123456', kind: 'מופעים' });
    await admin('POST', '/api/events', { ...day, title: 'אירוע ארגוני', layerId: layer.id });
    await assert.rejects(admin('POST', '/api/events', { ...day, title: 'אירוע ארגוני', layerId: layer.id }), twin("בשכבה 'גוף חיצוני'"));
  });

  test('an edit that makes an event the same as another is refused: title, dates or unit', async () => {
    await admin('POST', '/api/events', { ...day, title: 'ישיבת צוות', unitId: units.team });
    const other = await editor('POST', '/api/events', { ...day, title: 'ישיבה אחרת', unitId: units.team });
    await assert.rejects(editor('PUT', `/api/events/${other.id}`, { title: ' ישיבת  צוות', version: 1 }), twin("במסגרת 'צוות'"));
    const moved = await editor('POST', '/api/events', { ...day, startDate: '2027-05-01', endDate: '2027-05-01', title: 'ישיבת צוות', unitId: units.team });
    // Dragged or stretched onto the same dates.
    await assert.rejects(editor('PUT', `/api/events/${moved.id}`, { ...day, version: 1 }), twin("במסגרת 'צוות'"));
    const elsewhere = await admin('POST', '/api/events', { ...day, title: 'ישיבת צוות', unitId: units.other });
    await assert.rejects(admin('PUT', `/api/events/${elsewhere.id}`, { unitId: units.team, version: 1 }), twin("במסגרת 'צוות'"));
    // A change that keeps the title, dates and unit is no new twin - and the event is never compared with itself.
    assert.equal((await editor('PUT', `/api/events/${other.id}`, { location: 'חדר 2', version: 1 })).location, 'חדר 2');
  });

  test('an event that already has a twin (data from before) may be edited, as long as its title, dates and unit stay', async () => {
    const first = await admin('POST', '/api/events', { ...day, title: 'כפול מפעם', unitId: units.team });
    // Two of them, as saved before the rule: written straight into the file.
    for (const name of await fs.readdir(site.dataDir!)) {
      if (!name.startsWith('calendar-events-')) continue;
      const file = JSON.parse(await fs.readFile(path.join(site.dataDir!, name), 'utf8'));
      const found = file.events.find((event: any) => event.id === first.id);
      if (!found) continue;
      file.events.push({ ...found, id: 'E-old-twin' });
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(file));
    }
    const fresh = admin.reopen();
    assert.equal((await fresh('GET', '/api/events')).filter((event: any) => event.title === 'כפול מפעם').length, 2);
    const changed = await fresh('PUT', '/api/events/E-old-twin', { location: 'אולם', startTime: '08:00', categoryId: 'C-MEETING', title: 'כפול  מפעם ', version: 1 });
    assert.equal(changed.location, 'אולם');
  });

  test('restoring from the recycle bin is refused when the same event is in the unit again', async () => {
    const gone = await admin('POST', '/api/events', { ...day, title: 'לשחזור', unitId: units.team });
    await admin('DELETE', `/api/events/${gone.id}`);
    await admin('POST', '/api/events', { ...day, title: 'לשחזור', unitId: units.team });
    await assert.rejects(admin('POST', `/api/deleted/${gone.id}/restore`), twin("במסגרת 'צוות'"));
    assert.ok((await admin('GET', '/api/deleted')).some((record: any) => record.event.id === gone.id), 'still in the recycle bin');
  });

  test("an editor's request that would make the same event is refused when sent", async () => {
    await admin('POST', '/api/events', { ...day, title: 'קיים', unitId: units.team });
    const locked = await admin('POST', '/api/events', { ...day, title: 'נעול', unitId: units.team, locked: true });
    await assert.rejects(
      editor('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'קיים' }, note: '' }),
      twin("במסגרת 'צוות'"),
    );
    // In blocked dates.
    const blocked = { startDate: '2027-06-01', endDate: '2027-06-01', categoryId: 'C-EVENT' };
    await admin('POST', '/api/events', { ...blocked, title: 'חסימה', unitId: units.division, blockedUnits: [units.team] });
    await admin('POST', '/api/events', { ...blocked, title: 'בחסימה', unitId: units.team });
    await assert.rejects(
      editor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...blocked, title: 'בחסימה', unitId: units.team }, note: '' }),
      twin("במסגרת 'צוות'"),
    );
  });

  test('a request is not applied when the same event was added meanwhile: the reason is shown, and "approve all" leaves it', async () => {
    const locked = await admin('POST', '/api/events', { ...day, title: 'נעול לבקשה', unitId: units.team, locked: true });
    const request = await editor('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'שם מבוקש' }, note: '' });
    await admin('POST', '/api/events', { ...day, title: 'שם מבוקש', unitId: units.team });
    const listed = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(listed.warning, "מופע זהה כבר קיים במסגרת 'צוות'.");
    await assert.rejects(admin('POST', `/api/requests/${request.id}/approve`), twin("במסגרת 'צוות'"));
    assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 1 });
    assert.equal((await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id).status, 'ממתינה');
    assert.equal((await admin('GET', `/api/events/${locked.id}`)).title, 'נעול לבקשה');
  });

  test('Excel import: a row the same as an event, or as another row in the file, is skipped and listed; the rest is imported', async () => {
    const { default: ExcelJS } = await import('exceljs');
    await admin('POST', '/api/events', { ...day, title: 'מאקסל קיים', unitId: units.team });
    const exported = await admin.backend!.exportFile(new URLSearchParams());
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported);
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    const add = (title: string, startDate = '10/05/2027') => {
      const row = sheet.addRow([]);
      const cell = (header: string) => row.getCell(headers.indexOf(header));
      cell('כותרת').value = title;
      cell('תאריך התחלה').value = startDate;
      cell('תאריך סיום').value = '11/05/2027';
      cell('מזהה מסגרת').value = units.team;
      cell('קטגוריה').value = 'C-MEETING';
      return row.number;
    };
    const sameAsEvent = add(' מאקסל  קיים');
    const fine = add('מאקסל חדש');
    const sameAsRow = add('מאקסל חדש');
    const otherDates = add('מאקסל חדש', '09/05/2027');
    const edited = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;

    const expected = [
      { row: sameAsEvent, title: 'מאקסל  קיים', error: "מופע זהה כבר קיים במסגרת 'צוות'." },
      { row: sameAsRow, title: 'מאקסל חדש', error: `מופע זהה מופיע כבר בקובץ, בשורה ${fine}.` },
    ];
    // The rows of the events already on the site are skipped too (an import only adds).
    const notExisting = (invalid: { error: string }[]) => invalid.filter((row) => row.error !== 'המופע כבר קיים, הייבוא מוסיף רק מופעים חדשים');
    const preview = await admin.backend!.importFile(edited, true);
    assert.deepEqual([preview.added, notExisting(preview.invalid)], [2, expected], 'the trial run lists them too');
    const report = await admin.backend!.importFile(edited, false);
    assert.deepEqual([report.added, notExisting(report.invalid), report.applied], [2, expected, true]);
    const events = await admin('GET', '/api/events');
    assert.equal(events.filter((event: any) => event.title === 'מאקסל חדש').length, 2, `rows ${fine} and ${otherDates}`);
    assert.equal(events.filter((event: any) => /^מאקסל\s+קיים$/.test(event.title)).length, 1);
  });

  describe('the same event in a unit above', () => {
    test('an administrator is asked first, naming the unit; once confirmed, it is saved', async () => {
      await admin('POST', '/api/events', { ...day, title: 'תרגיל', unitId: units.division });
      await assert.rejects(admin('POST', '/api/events', { ...day, title: 'תרגיל', unitId: units.team }), twinAbove("במסגרת 'אגף'"));
      const saved = await admin('POST', '/api/events', { ...day, title: 'תרגיל', unitId: units.team, confirmDuplicate: true });
      assert.equal(saved.unitId, units.team);
      assert.ok(!('confirmDuplicate' in saved));
      // So is a change that makes it so.
      const renamed = await admin('POST', '/api/events', { ...day, title: 'תרגיל אחר', unitId: units.team });
      await assert.rejects(admin('PUT', `/api/events/${renamed.id}`, { title: 'תרגיל', version: 1 }), twin("במסגרת 'צוות'"));
      const moved = await admin('POST', '/api/events', { ...day, title: 'תרגיל', unitId: units.other });
      await assert.rejects(admin('PUT', `/api/events/${moved.id}`, { unitId: units.division, version: 1 }), twin("במסגרת 'אגף'"));
    });

    test('any unit up to the top counts; an edit that keeps the title, dates and unit is not asked about', async () => {
      await admin('POST', '/api/events', { ...day, title: 'יום ארגון', unitId: 'U-ROOT' });
      await assert.rejects(admin('POST', '/api/events', { ...day, title: 'יום ארגון', unitId: units.team }), twinAbove("במסגרת 'הארגון'"));
      const kept = await admin('POST', '/api/events', { ...day, title: 'יום ארגון', unitId: units.team, confirmDuplicate: true });
      assert.equal((await admin('PUT', `/api/events/${kept.id}`, { location: 'מטה', version: 1 })).location, 'מטה');
      const renamed = await admin('POST', '/api/events', { ...day, title: 'יום אחר', unitId: units.division });
      await assert.rejects(admin('PUT', `/api/events/${renamed.id}`, { title: 'יום ארגון', version: 1 }), twinAbove("במסגרת 'הארגון'"));
      assert.equal((await admin('PUT', `/api/events/${renamed.id}`, { title: 'יום ארגון', version: 1, confirmDuplicate: true })).title, 'יום ארגון');
    });

    test('an editor is asked too, but confirming does not save: it sends a request, which an administrator approves', async () => {
      await admin('POST', '/api/events', { ...day, title: 'מסדר', unitId: units.division });
      const body = { ...day, title: 'מסדר', unitId: units.team };
      await assert.rejects(editor('POST', '/api/events', body), twinAbove("במסגרת 'אגף'"));
      await assert.rejects(editor('POST', '/api/events', { ...body, confirmDuplicate: true }), twinAbove("במסגרת 'אגף'"));
      assert.ok(!(await admin('GET', '/api/events')).some((event: any) => event.title === 'מסדר' && event.unitId === units.team));

      const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'הוספה', changes: body, note: '' });
      assert.equal(request.subject, 'כפילות');
      const listed = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
      assert.equal(listed.warning, "מופע זהה כבר קיים במסגרת 'אגף'.");
      assert.equal(listed.canDecide, true);
      assert.equal(listed.toUnit, '', 'decided by an administrator');
      // Known to need a closer look: "approve all" leaves it.
      assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 1 });
      await admin('POST', `/api/requests/${request.id}/approve`);
      const made = (await admin('GET', '/api/events')).filter((event: any) => event.title === 'מסדר' && event.unitId === units.team);
      assert.equal(made.length, 1);
      assert.equal(made[0].createdBy, 'team');
    });

    test("an editor's change that makes the same event as one above goes as a request too", async () => {
      await admin('POST', '/api/events', { ...day, title: 'ביקור', unitId: 'U-ROOT' });
      const own = await editor('POST', '/api/events', { ...day, title: 'ביקור מתוכנן', unitId: units.team });
      await assert.rejects(editor('PUT', `/api/events/${own.id}`, { title: 'ביקור', version: 1 }), twinAbove("במסגרת 'הארגון'"));
      const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'עדכון', targetId: own.id, changes: { title: 'ביקור' }, note: '' });
      assert.deepEqual(request.changes, { title: 'ביקור' });
      await admin('POST', `/api/requests/${request.id}/approve`);
      assert.equal((await admin('GET', `/api/events/${own.id}`)).title, 'ביקור');
    });

    test('"approve all" leaves every such request - a change too, and one whose twin above is gone since', async () => {
      await admin('POST', '/api/events', { ...day, title: 'סיור', unitId: 'U-ROOT' });
      const own = await editor('POST', '/api/events', { ...day, title: 'סיור מתוכנן', unitId: units.team });
      const change = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'עדכון', targetId: own.id, changes: { title: 'סיור' }, note: '' });
      assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [change.id] }), { approved: 0, left: 1 });
      assert.equal((await admin('GET', `/api/events/${own.id}`)).title, 'סיור מתוכנן');

      const above = await admin('POST', '/api/events', { ...day, title: 'הדרכה', unitId: units.division });
      const added = await editor('POST', '/api/requests', {
        subject: 'כפילות', action: 'הוספה', changes: { ...day, title: 'הדרכה', unitId: units.team }, note: '',
      });
      await admin('DELETE', `/api/events/${above.id}`);
      const listed = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === added.id);
      assert.equal(listed.warning, 'המופע הזהה במסגרת שמעל נמחק או השתנה מאז הבקשה');
      assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [added.id, change.id] }), { approved: 0, left: 2 });
    });

    test('in blocked dates: the editor is told of the twin above, and the request takes an administrator', async () => {
      const blocked = { startDate: '2027-08-01', endDate: '2027-08-01', categoryId: 'C-EVENT' };
      await admin('POST', '/api/events', { ...blocked, title: 'מבצע', unitId: 'U-ROOT' });
      await divisionEditor('POST', '/api/events', { ...blocked, endDate: '2027-08-05', title: 'חסימת אגף', unitId: units.division, blockedUnits: [units.team] });
      const body = { ...blocked, title: 'מבצע', unitId: units.team };
      await assert.rejects(
        editor('POST', '/api/events', body),
        (error: any) => error.status === 403 && error.message === 'התאריכים חסומים להוספת מופעים בגלל "חסימת אגף" (אגף). מופע זהה כבר קיים במסגרת \'הארגון\'.',
      );
      const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: body, note: '' });
      assert.equal(request.toUnit, '', 'not for the editors of the blocking unit');
      const seen = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
      assert.equal(seen.warning, "מופע זהה כבר קיים במסגרת 'הארגון'.");
      assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 1 });
      await assert.rejects(divisionEditor('POST', `/api/requests/${request.id}/approve`), (error: any) => error.status === 403);
      await admin('POST', `/api/requests/${request.id}/approve`);
      assert.equal((await admin('GET', '/api/events')).filter((event: any) => event.title === 'מבצע' && event.unitId === units.team).length, 1);
    });

    test('a blocked request whose twin above appears after it was sent is no longer for the blocking unit to decide', async () => {
      const blocked = { startDate: '2027-09-01', endDate: '2027-09-01', categoryId: 'C-EVENT' };
      await divisionEditor('POST', '/api/events', { ...blocked, title: 'חסימה נוספת', unitId: units.division, blockedUnits: [units.team] });
      const body = { ...blocked, title: 'אימון', unitId: units.team };
      const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: body, note: '' });
      assert.equal(request.toUnit, units.division);
      await admin('POST', '/api/events', { ...blocked, title: 'אימון', unitId: units.division });
      const listed = (await divisionEditor('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
      assert.equal(listed.canDecide, false);
      assert.equal(listed.warning, "מופע זהה כבר קיים במסגרת 'אגף'.");
      await assert.rejects(divisionEditor('POST', `/api/requests/${request.id}/approve`), (error: any) => error.status === 403);
      assert.deepEqual(await divisionEditor('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 0 });
      assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 1 });
    });

    test('a request to change a locked event so that it has a twin above shows where, and "approve all" leaves it', async () => {
      await admin('POST', '/api/events', { ...day, title: 'טקס', unitId: units.division });
      const locked = await admin('POST', '/api/events', { ...day, title: 'טקס צוות', unitId: units.team, locked: true });
      const request = await editor('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'טקס' }, note: '' });
      const listed = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
      assert.equal(listed.warning, "מופע זהה כבר קיים במסגרת 'אגף'.");
      assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 1 });
      await admin('POST', `/api/requests/${request.id}/approve`);
      assert.equal((await admin('GET', `/api/events/${locked.id}`)).title, 'טקס');
    });

    test('such a request is refused when nothing above is the same, or when the same event is in the unit itself', async () => {
      await assert.rejects(
        editor('POST', '/api/requests', { subject: 'כפילות', action: 'הוספה', changes: { ...day, title: 'אין כזה למעלה', unitId: units.team }, note: '' }),
        (error: any) => error.status === 400 && error.message === 'אין מופע זהה במסגרות שמעל; אפשר לשמור ישירות.',
      );
      await admin('POST', '/api/events', { ...day, title: 'גם וגם', unitId: units.division });
      await admin('POST', '/api/events', { ...day, title: 'גם וגם', unitId: units.team, confirmDuplicate: true });
      await assert.rejects(
        editor('POST', '/api/requests', { subject: 'כפילות', action: 'הוספה', changes: { ...day, title: 'גם וגם', unitId: units.team }, note: '' }),
        twin("במסגרת 'צוות'"),
      );
    });
  });
});
