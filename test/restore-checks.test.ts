// Restoring from the recycle bin is checked as adding the event would be (SharePoint version only):
// the same event in a unit above (an administrator is asked and goes ahead, an editor sends a
// "כפילות" request), and blocked dates (an editor sends a "חסימה" request). A restore request
// brings the event back, with its own id, from the bin of whoever asked - only once approved.
// Also: which block requests only an administrator can decide now (`adminOnly`), and the amber
// class of "the save may have gone through".
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { after, before, describe, test } from 'node:test';
import { DuplicateError, UNKNOWN_OUTCOME } from '../client/src/files/rules.ts';
import { errorClass } from '../client/src/notices.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { library, withMissedCheck } from './retry-helpers.ts';

const twinAbove = (place: string) => (error: unknown) =>
  error instanceof DuplicateError && error.status === 409 && error.ancestor && error.message === `מופע זהה כבר קיים ${place}.`;
// Read afresh (see Api.reopen): another browser may have just saved.
const inBin = async (api: Api, id: string) => (await api.reopen()('GET', '/api/deleted')).some((record: any) => record.event.id === id);
const eventById = async (api: Api, id: string) => (await api.reopen()('GET', '/api/events')).find((event: any) => event.id === id);

describe('restoring from the recycle bin, checked as adding (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** The editor of "צוות" (beneath "אגף", beneath the top unit). */
  let editor: Api;
  /** The editor of "אגף", who can block the team's dates. */
  let divisionEditor: Api;
  let units: { division: string; team: string; other: string };
  let day = 1;
  /** A day of its own for each test, so that the tests do not meet. */
  const dates = () => {
    const date = `2028-03-${String(day++).padStart(2, '0')}`;
    return { startDate: date, endDate: date, categoryId: 'C-EVENT' };
  };

  /** An event of `api` in `unitId`, deleted by it: in its recycle bin. */
  async function binned(api: Api, fields: Record<string, unknown>) {
    const event = await api('POST', '/api/events', fields);
    await api('DELETE', `/api/events/${event.id}`);
    return event;
  }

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

  test('an editor restoring an event whose twin is in a unit above is asked; the request brings it back, with its id, once approved', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'כנס', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'כנס', unitId: units.division });
    await assert.rejects(editor('POST', `/api/deleted/${gone.id}/restore`), twinAbove("במסגרת 'אגף'"));
    // Only an administrator may go past it.
    await assert.rejects(editor('POST', `/api/deleted/${gone.id}/restore`, { confirmDuplicate: true }), twinAbove("במסגרת 'אגף'"));
    assert.ok(await inBin(editor, gone.id), 'still in the recycle bin');

    const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: 'חשוב' });
    assert.equal(request.action, 'שחזור');
    assert.equal(request.targetId, gone.id);
    assert.equal(request.title, 'כנס');
    assert.equal(request.unitId, units.team);
    assert.ok(await inBin(editor, gone.id), 'still in the recycle bin while waiting');
    assert.equal(await eventById(admin, gone.id), undefined);

    const listed = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(listed.warning, "מופע זהה כבר קיים במסגרת 'אגף'.");
    assert.equal(listed.canDecide, true);
    assert.equal(listed.adminOnly, true);
    // Not for the editor of the unit above to decide.
    assert.equal((await divisionEditor('GET', '/api/requests')).some((candidate: any) => candidate.id === request.id), false);
    await assert.rejects(divisionEditor('POST', `/api/requests/${request.id}/approve`), refused(403));
    assert.deepEqual(await admin('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 0, left: 1 });

    await admin('POST', `/api/requests/${request.id}/approve`);
    const back = await eventById(admin, gone.id);
    assert.ok(back, 'restored with its own id');
    assert.equal(back.createdAt, gone.createdAt);
    assert.equal(back.createdBy, 'team');
    assert.equal(back.version, gone.version);
    assert.equal(await inBin(editor, gone.id), false, 'gone from the recycle bin');
    const logged = (await admin('GET', '/api/changes')).find((change: any) => change.eventId === gone.id && change.action === 'שחזור');
    assert.ok(logged, 'the restore is in the change log');
    assert.equal(logged.user, 'admin');
  });

  test('a rejected restore request leaves the event in the recycle bin', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'נדחה', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'נדחה', unitId: 'U-ROOT' });
    await assert.rejects(editor('POST', `/api/deleted/${gone.id}/restore`), twinAbove("במסגרת 'הארגון'"));
    const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' });
    await admin('POST', `/api/requests/${request.id}/reject`, { reason: 'כפול' });
    assert.ok(await inBin(editor, gone.id));
    assert.equal(await eventById(admin, gone.id), undefined);
  });

  test('an administrator is asked, and restores once confirmed', async () => {
    const when = dates();
    const gone = await binned(admin, { ...when, title: 'מנהל', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'מנהל', unitId: units.division });
    await assert.rejects(admin('POST', `/api/deleted/${gone.id}/restore`), twinAbove("במסגרת 'אגף'"));
    await assert.rejects(admin('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' }), refused(400));
    const back = await admin('POST', `/api/deleted/${gone.id}/restore`, { confirmDuplicate: true });
    assert.equal(back.id, gone.id);
    assert.equal(await inBin(admin, gone.id), false);
  });

  test('a twin beneath, in another branch or in a layer is not asked about', async () => {
    const when = dates();
    // In the division; the same event is in the team beneath it, and in another branch.
    const gone = await binned(divisionEditor, { ...when, title: 'ענפים', unitId: units.division });
    await admin('POST', '/api/events', { ...when, title: 'ענפים', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'ענפים', unitId: units.other });
    assert.equal((await divisionEditor('POST', `/api/deleted/${gone.id}/restore`)).id, gone.id);
    // A layer event: a unit's event of the same name does not count.
    const layer = await admin('POST', '/api/layers', { name: 'גוף חיצוני', color: '#8250df', kind: 'מופעים', editors: [] });
    const layered = await binned(admin, { ...when, title: 'שכבה', layerId: layer.id });
    await admin('POST', '/api/events', { ...when, title: 'שכבה', unitId: 'U-ROOT' });
    assert.equal((await admin('POST', `/api/deleted/${layered.id}/restore`)).id, layered.id);
  });

  test('a restore request is refused when nothing above is the same, or the event is not in the bin', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'בלי תאום', unitId: units.team });
    await assert.rejects(editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' }), refused(400));
    await assert.rejects(editor('POST', '/api/requests', { subject: 'חסימה', action: 'שחזור', targetId: gone.id, note: '' }), refused(400));
    // Someone else's bin is not theirs to restore from.
    await assert.rejects(divisionEditor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' }), refused(404));
    await assert.rejects(site.visitor()('POST', `/api/deleted/${gone.id}/restore`), refused(401));
  });

  test('restored meanwhile: the pending request says so, and cannot be approved', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'בינתיים', unitId: units.team });
    const above = await admin('POST', '/api/events', { ...when, title: 'בינתיים', unitId: units.division });
    const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' });
    await admin('DELETE', `/api/events/${above.id}`);
    await editor('POST', `/api/deleted/${gone.id}/restore`);
    const listed = (await admin('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(listed.warning, 'המופע כבר שוחזר מאז הבקשה');
    await assert.rejects(admin('POST', `/api/requests/${request.id}/approve`), refused(400));
  });

  test('an editor restoring into dates blocked for them is stopped; the block request goes to the blocking unit, which brings it back', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'בחסימה', unitId: units.team });
    await divisionEditor('POST', '/api/events', { ...when, title: 'חסימת אגף', unitId: units.division, blockedUnits: [units.team] });
    await assert.rejects(
      editor('POST', `/api/deleted/${gone.id}/restore`),
      (error: any) => error.status === 403 && error.message === 'התאריכים חסומים להוספת מופעים בגלל "חסימת אגף" (אגף).',
    );
    assert.ok(await inBin(editor, gone.id));
    // Not as a twin request: the dates are blocked.
    await assert.rejects(editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' }), refused(403));
    const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'שחזור', targetId: gone.id, note: '' });
    assert.equal(request.toUnit, units.division);
    assert.ok(request.blockedBy.includes('חסימת אגף'));
    const listed = (await divisionEditor('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(listed.canDecide, true);
    assert.equal(listed.warning, '');
    assert.equal(listed.adminOnly, false);
    await divisionEditor('POST', `/api/requests/${request.id}/approve`);
    assert.equal((await eventById(admin, gone.id))?.title, 'בחסימה');
    assert.equal(await inBin(editor, gone.id), false);
  });

  test('"approve all" restores a clean block request', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'הכל', unitId: units.team });
    await divisionEditor('POST', '/api/events', { ...when, title: 'חסימה להכל', unitId: units.division, blockedUnits: [units.team] });
    const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'שחזור', targetId: gone.id, note: '' });
    assert.deepEqual(await divisionEditor('POST', '/api/requests/approve-all', { ids: [request.id] }), { approved: 1, left: 0 });
    assert.ok(await eventById(admin, gone.id));
    assert.equal(await inBin(editor, gone.id), false);
  });

  test('blocked dates with a twin above: the editor is told, and the block request takes an administrator', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'שניהם', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'שניהם', unitId: 'U-ROOT' });
    await divisionEditor('POST', '/api/events', { ...when, title: 'חסימה ותאום', unitId: units.division, blockedUnits: [units.team] });
    await assert.rejects(
      editor('POST', `/api/deleted/${gone.id}/restore`),
      (error: any) => error.status === 403 && error.message === 'התאריכים חסומים להוספת מופעים בגלל "חסימה ותאום" (אגף). מופע זהה כבר קיים במסגרת \'הארגון\'.',
    );
    const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'שחזור', targetId: gone.id, note: '' });
    assert.equal(request.toUnit, '');
    await assert.rejects(divisionEditor('POST', `/api/requests/${request.id}/approve`), refused(403));
    await admin('POST', `/api/requests/${request.id}/approve`);
    assert.ok(await eventById(admin, gone.id));
  });

  test('an administrator restores into blocked dates as they add: not blocked', async () => {
    const when = dates();
    const gone = await binned(admin, { ...when, title: 'מנהל בחסימה', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'חסימה כללית', unitId: 'U-ROOT', blockedUnits: ['U-ROOT'] });
    assert.equal((await admin('POST', `/api/deleted/${gone.id}/restore`)).id, gone.id);
  });

  test('approving a restore request twice: decided once, restored once', async () => {
    const when = dates();
    const gone = await binned(editor, { ...when, title: 'פעם אחת', unitId: units.team });
    await admin('POST', '/api/events', { ...when, title: 'פעם אחת', unitId: units.division });
    const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' });
    await admin('POST', `/api/requests/${request.id}/approve`);
    await assert.rejects(admin('POST', `/api/requests/${request.id}/approve`), refused(409));
    assert.equal((await admin('GET', '/api/events')).filter((event: any) => event.id === gone.id).length, 1);
  });
});

describe('block requests only an administrator can decide now (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  let editor: Api;
  let divisionEditor: Api;
  let units: { division: string; team: string };
  const blocked = { startDate: '2028-06-01', endDate: '2028-06-01', categoryId: 'C-EVENT' };

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    const division = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT', color: '#cf222e' });
    const team = await admin('POST', '/api/units', { name: 'צוות', parentId: division.id, color: '#2da44e' });
    units = { division: division.id, team: team.id };
    await admin('POST', '/api/users', { username: 'team', fullName: 'עורכת צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
    editor = site.visitor();
    await editor.login('team');
    await admin('POST', '/api/users', { username: 'division', fullName: 'עורך אגף', password: PASSWORD, role: EDITOR, unitId: division.id });
    divisionEditor = site.visitor();
    await divisionEditor.login('division');
    await divisionEditor('POST', '/api/events', { ...blocked, title: 'חסימת אגף', unitId: units.division, blockedUnits: [units.team] });
  });
  after(() => site.close());

  const flag = async (api: Api, id: string) => (await api.reopen()('GET', '/api/requests')).find((candidate: any) => candidate.id === id).adminOnly;

  test('for the blocking unit: not only for an administrator - until a twin appears above, and again once it is gone', async () => {
    const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...blocked, title: 'אימון', unitId: units.team }, note: '' });
    assert.equal(request.toUnit, units.division);
    assert.equal(await flag(admin, request.id), false);
    const above = await admin('POST', '/api/events', { ...blocked, title: 'אימון', unitId: units.division });
    assert.equal(await flag(admin, request.id), true);
    assert.equal(await flag(divisionEditor, request.id), true);
    await admin('DELETE', `/api/events/${above.id}`);
    assert.equal(await flag(admin, request.id), false);
    const listed = (await divisionEditor('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(listed.canDecide, true, 'back with the editors of the blocking unit');
  });

  test('sent to administrators only (no unit to decide): only for an administrator; decided ones keep their place', async () => {
    const request = await editor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...blocked, title: 'מבצע', unitId: units.team }, note: '' });
    assert.equal(request.toUnit, units.division);
    await admin('POST', `/api/requests/${request.id}/approve`);
    assert.equal(await flag(admin, request.id), false, 'decided: by where it was sent');
    // Blocked by an administrator's event: no editor of the blocking unit, so administrators decide.
    await admin('POST', '/api/events', { ...blocked, startDate: '2028-06-02', endDate: '2028-06-02', title: 'חסימת מנהל', unitId: 'U-ROOT', blockedUnits: [units.team] });
    const toAdmins = await editor('POST', '/api/requests', {
      subject: 'חסימה', action: 'הוספה', changes: { ...blocked, startDate: '2028-06-02', endDate: '2028-06-02', title: 'טיול', unitId: units.team }, note: '',
    });
    assert.equal(toAdmins.toUnit, '');
    assert.equal(await flag(admin, toAdmins.id), true);
  });
});

describe('a restore request approved in a save that was cut short (SharePoint version)', () => {
  test('made again on what got through: restored once, out of the bin, the request decided', async () => {
    const lib = await library();
    try {
      const admin = lib.browser();
      await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
      const division = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT', color: '#cf222e' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: division.id, color: '#2da44e' });
      await admin('POST', '/api/users', { username: 'team', fullName: 'עורכת צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
      const editor = lib.browser();
      await editor.login('team');
      const when = { startDate: '2028-04-01', endDate: '2028-04-01', categoryId: 'C-EVENT' };
      const gone = await editor('POST', '/api/events', { ...when, title: 'נקטע', unitId: team.id });
      await editor('DELETE', `/api/events/${gone.id}`);
      await admin('POST', '/api/events', { ...when, title: 'נקטע', unitId: division.id });
      const request = await editor('POST', '/api/requests', { subject: 'כפילות', action: 'שחזור', targetId: gone.id, note: '' });
      await withMissedCheck(admin, () => admin('POST', `/api/requests/${request.id}/approve`), {
        file: (name) => name.startsWith('calendar-events-'),
      });
      const reader = lib.browser();
      await reader.login('team');
      assert.equal((await reader('GET', '/api/events')).filter((event: any) => event.id === gone.id).length, 1);
      assert.equal((await reader('GET', '/api/deleted')).some((record: any) => record.event.id === gone.id), false);
      assert.equal((await reader('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id).status, 'אושרה');
    } finally {
      await lib.close();
    }
  });
});

describe('"the save may have gone through" is amber, not red', () => {
  test('its message gets the warning class, wherever it is shown; any other failure stays red', () => {
    assert.equal(errorClass(UNKNOWN_OUTCOME), 'error warning');
    assert.equal(errorClass(`שמירת המופע "x" נכשלה: ${UNKNOWN_OUTCOME}`), 'error warning');
    assert.equal(errorClass('השמירה לא הצליחה כי אחרים שומרים באותו רגע. יש לנסות שוב.'), 'error');
  });

  test('the warning class is light yellow with dark yellow text', async () => {
    const css = await fs.readFile(new URL('../client/src/styles.css', import.meta.url), 'utf8');
    const rule = css.match(/\.error\.warning \{([^}]*)\}/)?.[1] ?? '';
    assert.match(rule, /background: #fff8c5/);
    assert.match(rule, /color: #7d4e00/);
  });
});
