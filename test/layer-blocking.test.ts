// Date blocking from an event of an events layer (SharePoint version only): only an administrator
// sets or changes the block (any unit, or "כל הארגון"); a layer's other editors keep it as it is
// while they move, change or delete the event. A holidays layer never blocks. Whoever is blocked
// is told the layer's name, and their request goes to an administrator. A layer event itself is
// never blocked.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { blockedByLayer, blockRequestTo } from '../client/src/notices.ts';
import { blockAfterOwnerChange } from '../client/src/units.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const ADMIN_ONLY = 'רק מנהל מערכת יכול לקבוע חסימה במופע של שכבה';
const refusedWith = (status: number, message: RegExp | string) => (error: any) =>
  refused(status)(error) && (typeof message === 'string' ? error.message === message : message.test(error.message));

describe('date blocking from a layer event (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  /** Editor of "מבצעים" (beneath the top unit). */
  let opsEditor: Api;
  /** Editor of "צוות" (beneath "מבצעים"). */
  let teamEditor: Api;
  /** Editor of "משאבי אנוש" (another branch) and of the events layer. */
  let liaison: Api;
  let ops: any;
  let team: any;
  let hr: any;
  let outside: any;
  let holidays: any;
  let month = 1;
  /** Dates of their own for each test, so that the tests do not meet. */
  const dates = () => {
    const index = month++;
    const date = `${2029 + Math.floor((index - 1) / 12)}-${String(((index - 1) % 12) + 1).padStart(2, '0')}-10`;
    return { startDate: date, endDate: date };
  };
  const fresh = async (api: Api, id: string) => (await api.reopen()('GET', '/api/events')).find((event: any) => event.id === id);

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
    hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
    await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
    await admin('POST', '/api/users', { username: 'team', fullName: 'עורך צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
    const liaisonUser = await admin('POST', '/api/users', { username: 'liaison', fullName: 'קישור', password: PASSWORD, role: EDITOR, unitId: hr.id });
    outside = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים', editors: [liaisonUser.id] });
    holidays = await admin('POST', '/api/layers', { name: 'חגים', color: '#d4a72c', kind: 'חגים', editors: [liaisonUser.id] });
    opsEditor = site.visitor();
    await opsEditor.login('ops');
    teamEditor = site.visitor();
    await teamEditor.login('team');
    liaison = site.visitor();
    await liaison.login('liaison');
  });
  after(() => site.close());

  test('an administrator sets a block on an events-layer event: chosen units, or the whole organisation', async () => {
    const chosen = await admin('POST', '/api/events', {
      title: 'ביקור', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id, team.id],
    });
    // A unit beneath a chosen one is covered by it.
    assert.equal(chosen.blockedUnits, ops.id);
    assert.equal(chosen.unitId, '');
    const everyone = await admin('POST', '/api/events', {
      title: 'ביקור כללי', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: ['U-ROOT'],
    });
    assert.equal(everyone.blockedUnits, 'U-ROOT');
    // Changed and cleared by an administrator.
    const changed = await admin('PUT', `/api/events/${chosen.id}`, { blockedUnits: [hr.id], version: chosen.version });
    assert.equal(changed.blockedUnits, hr.id);
    const cleared = await admin('PUT', `/api/events/${chosen.id}`, { blockedUnits: [], version: changed.version });
    assert.equal(cleared.blockedUnits, '');
    // Asked for apart from the filters, like any blocking event.
    const blocking = await admin('GET', `/api/events?from=${everyone.startDate}&to=${everyone.endDate}&blocking=1`);
    assert.deepEqual(blocking.map((event: any) => event.id), [everyone.id]);
    // In the change log.
    const changes = await admin('GET', '/api/changes');
    assert.ok(changes.some((change: any) => change.eventId === chosen.id && change.changed.includes('מסגרות חסומות')));
  });

  test('a holidays layer never blocks: on adding, and when an event is moved into one', async () => {
    const day = await admin('POST', '/api/events', {
      title: 'חג', ...dates(), layerId: holidays.id, blockedUnits: ['U-ROOT'],
    });
    assert.equal(day.blockedUnits, '');
    const visit = await admin('POST', '/api/events', {
      title: 'ביקור לחג', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    const moved = await admin('PUT', `/api/events/${visit.id}`, { layerId: holidays.id, version: visit.version });
    assert.equal(moved.blockedUnits, '');
  });

  test('an administrator moving an event between an events layer and a unit keeps its block', async () => {
    const visit = await admin('POST', '/api/events', {
      title: 'ביקור נודד', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    const toUnit = await admin('PUT', `/api/events/${visit.id}`, { layerId: '', unitId: hr.id, version: visit.version });
    assert.deepEqual([toUnit.unitId, toUnit.layerId, toUnit.blockedUnits], [hr.id, '', ops.id]);
    const back = await admin('PUT', `/api/events/${visit.id}`, { layerId: outside.id, version: toUnit.version });
    assert.deepEqual([back.unitId, back.layerId, back.blockedUnits], ['', outside.id, ops.id]);
  });

  test("a layer's editor who is not an administrator keeps the block, and may not set or change it", async () => {
    // A new event of theirs blocks nothing; asking for a block is refused.
    await assert.rejects(liaison('POST', '/api/events', {
      title: 'ניסיון', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    }), refusedWith(403, ADMIN_ONLY));
    const own = await liaison('POST', '/api/events', { title: 'של הקישור', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [] });
    assert.equal(own.blockedUnits, '');

    const visit = await admin('POST', '/api/events', {
      title: 'ביקור חסום', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id, hr.id],
    });
    // Saved from the form: the block is sent as it is (in any order), and kept.
    const renamed = await liaison('PUT', `/api/events/${visit.id}`, { ...visit, title: 'ביקור חסום מעודכן', blockedUnits: `${hr.id},${ops.id}` });
    assert.equal(renamed.blockedUnits, visit.blockedUnits);
    // Not sent at all: kept.
    const described = await liaison('PUT', `/api/events/${visit.id}`, { description: 'פרטים', version: renamed.version });
    assert.equal(described.blockedUnits, visit.blockedUnits);
    // Any change - adding, removing, clearing - is refused, even of the editor's own unit.
    for (const blockedUnits of [[ops.id, hr.id, team.id], [ops.id], [], '', [ops.id, 'U-ROOT']]) {
      await assert.rejects(
        liaison('PUT', `/api/events/${visit.id}`, { blockedUnits, version: described.version }),
        refusedWith(403, ADMIN_ONLY),
      );
    }
    // Nor through a request about a locked event.
    const locked = await admin('PUT', `/api/events/${visit.id}`, { locked: true, version: described.version });
    await assert.rejects(liaison('POST', '/api/requests', {
      targetId: visit.id, action: 'עדכון', changes: { blockedUnits: '' }, note: '',
    }), refusedWith(403, ADMIN_ONLY));
    const asked = await liaison('POST', '/api/requests', {
      targetId: visit.id, action: 'עדכון', changes: { title: 'שם אחר', blockedUnits: locked.blockedUnits }, note: '',
    });
    assert.deepEqual(Object.keys(asked.changes), ['title']);
    await admin('POST', `/api/requests/${asked.id}/approve`, { reason: '' });
    const approved = await fresh(admin, visit.id);
    assert.deepEqual([approved.title, approved.blockedUnits], ['שם אחר', visit.blockedUnits]);
  });

  test("a layer's editor who also edits a unit moves a blocked layer event into it: the block goes with it, unchanged", async () => {
    const visit = await admin('POST', '/api/events', {
      title: 'ביקור למסגרת', ...dates(), layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    await assert.rejects(
      liaison('PUT', `/api/events/${visit.id}`, { layerId: '', unitId: hr.id, blockedUnits: '', version: visit.version }),
      refusedWith(403, ADMIN_ONLY),
    );
    const moved = await liaison('PUT', `/api/events/${visit.id}`, { layerId: '', unitId: hr.id, blockedUnits: ops.id, version: visit.version });
    assert.deepEqual([moved.unitId, moved.blockedUnits], [hr.id, ops.id]);
  });

  test("a layer's editor moves or deletes a blocked event: the block moves with it, or goes with it", async () => {
    const { startDate } = dates();
    const visit = await admin('POST', '/api/events', {
      title: 'ביקור להזזה', startDate, endDate: startDate, layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    // Dragged to other dates (only the dates sent).
    const later = startDate.replace(/-10$/, '-20');
    const moved = await liaison('PUT', `/api/events/${visit.id}`, { startDate: later, endDate: later, version: visit.version });
    assert.deepEqual([moved.startDate, moved.blockedUnits], [later, ops.id]);
    // The old dates are free for the blocked unit, the new ones are not.
    await opsEditor('POST', '/api/events', { title: 'בתאריך הישן', startDate, endDate: startDate, unitId: ops.id, categoryId: 'C-EVENT' });
    await assert.rejects(
      opsEditor.reopen()('POST', '/api/events', { title: 'בתאריך החדש', startDate: later, endDate: later, unitId: ops.id, categoryId: 'C-EVENT' }),
      refused(403),
    );
    // Deleted: the block goes with it; restored from the bin: it comes back with it.
    await liaison('DELETE', `/api/events/${visit.id}`);
    const freed = await opsEditor.reopen()('POST', '/api/events', { title: 'אחרי המחיקה', startDate: later, endDate: later, unitId: ops.id, categoryId: 'C-EVENT' });
    assert.ok(freed.id);
    const restored = await liaison.reopen()('POST', `/api/deleted/${visit.id}/restore`, {});
    assert.equal(restored.blockedUnits, ops.id);
  });

  test('whoever is blocked is told the layer, and their request goes to an administrator', async () => {
    const day = dates();
    await admin('POST', '/api/events', {
      title: 'ביקור שר', ...day, layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    const message = 'התאריכים חסומים להוספת מופעים בגלל "ביקור שר" (שכבה גורם חיצוני).';
    const event = { title: 'אימון', ...day, unitId: ops.id, categoryId: 'C-EVENT' };
    // The blocked unit and the unit beneath it.
    await assert.rejects(opsEditor('POST', '/api/events', event), refusedWith(403, message));
    await assert.rejects(teamEditor('POST', '/api/events', { ...event, unitId: team.id }), refusedWith(403, message));
    // Another branch and an administrator are not blocked.
    await liaison('POST', '/api/events', { ...event, unitId: hr.id });
    await admin('POST', '/api/events', { ...event, title: 'של המנהל' });
    // The client tells where the request goes from the message alone.
    assert.equal(blockedByLayer(message), true);
    assert.equal(blockRequestTo(message), 'לאישור מנהל מערכת');
    assert.equal(blockRequestTo('התאריכים חסומים להוספת מופעים בגלל "תרגיל" (מבצעים).'), 'למסגרת שקבעה את החסימה');

    // Sent to an administrator (no unit), even though the blocked unit has an editor.
    const request = await teamEditor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...event, unitId: team.id }, note: '' });
    assert.equal(request.toUnit, '');
    assert.equal(request.blockedBy, 'ביקור שר (שכבה גורם חיצוני)');
    const asSeenByOps = (await opsEditor.reopen()('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(asSeenByOps, undefined, 'not for the editors of a blocked unit to decide');
    const asSeenByAdmin = (await admin.reopen()('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.deepEqual([asSeenByAdmin.adminOnly, asSeenByAdmin.canDecide, asSeenByAdmin.warning], [true, true, '']);
    await assert.rejects(opsEditor('POST', `/api/requests/${request.id}/approve`, { reason: '' }), refused(403));
    await admin('POST', `/api/requests/${request.id}/approve`, { reason: '' });
    const added = (await admin.reopen()('GET', '/api/events')).find((candidate: any) => candidate.id === request.targetId);
    assert.deepEqual([added.title, added.unitId], ['אימון', team.id]);
  });

  test("a block from a unit and from a layer on the same days: the layer's is named, and an administrator decides", async () => {
    const day = dates();
    await opsEditor('POST', '/api/events', { title: 'תרגיל צוות', ...day, unitId: ops.id, categoryId: 'C-EVENT', blockedUnits: [team.id] });
    await admin('POST', '/api/events', { title: 'ביקור חופף', ...day, layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: [team.id] });
    const event = { title: 'של הצוות', ...day, unitId: team.id, categoryId: 'C-EVENT' };
    await assert.rejects(teamEditor.reopen()('POST', '/api/events', event), refusedWith(403, /\(שכבה גורם חיצוני\)\.$/));
    const request = await teamEditor('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: event, note: '' });
    assert.equal(request.toUnit, '');
  });

  test("a layer event itself is never blocked, also for a layer's editor whose own unit is blocked", async () => {
    const day = dates();
    await admin('POST', '/api/events', { title: 'סגר', ...day, layerId: outside.id, categoryId: 'C-EVENT', blockedUnits: ['U-ROOT'] });
    await assert.rejects(liaison('POST', '/api/events', { title: 'של המסגרת', ...day, unitId: hr.id, categoryId: 'C-EVENT' }), refused(403));
    const layerEvent = await liaison('POST', '/api/events', { title: 'ביקור נוסף', ...day, layerId: outside.id, categoryId: 'C-EVENT' });
    assert.equal(layerEvent.layerId, outside.id);
  });

  test('deleting a layer with its events removes their blocks; a pending request says the block is gone', async () => {
    const layer = await admin('POST', '/api/layers', { name: 'זמנית', color: '#000000', kind: 'מופעים' });
    const day = dates();
    await admin('POST', '/api/events', { title: 'ביקור זמני', ...day, layerId: layer.id, categoryId: 'C-EVENT', blockedUnits: [ops.id] });
    const event = { title: 'מחכה', ...day, unitId: ops.id, categoryId: 'C-EVENT' };
    const request = await opsEditor.reopen()('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: event, note: '' });
    await admin.reopen()('DELETE', `/api/layers/${layer.id}?withEvents=1`);
    const pending = (await admin.reopen()('GET', '/api/requests')).find((candidate: any) => candidate.id === request.id);
    assert.equal(pending.warning, 'החסימה הוסרה מאז הבקשה');
    await opsEditor.reopen()('POST', '/api/events', event);
  });

  test('Excel import sets blocks on new events-layer events, ignores them on a holidays layer, and leaves existing events as they are', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const day = dates();
    const visit = await admin.reopen()('POST', '/api/events', { title: 'ביקור מאקסל', ...day, layerId: outside.id, categoryId: 'C-EVENT' });
    const holiday = await admin('POST', '/api/events', { title: 'חג מאקסל', ...day, layerId: holidays.id });
    const exported = await admin.backend!.exportFile(new URLSearchParams());
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported);
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    const cell = (row: any, header: string) => row.getCell(headers.indexOf(header));
    sheet.eachRow((row) => {
      const id = cell(row, 'מזהה').value;
      if (id === visit.id || id === holiday.id) cell(row, 'מסגרות חסומות').value = `${ops.id},${hr.id}`;
    });
    const added = sheet.addRow([]);
    cell(added, 'כותרת').value = 'ביקור חדש מאקסל';
    cell(added, 'תאריך התחלה').value = day.startDate;
    cell(added, 'שם שכבה').value = 'גורם חיצוני';
    cell(added, 'שם קטגוריה').value = 'אירוע';
    cell(added, 'מסגרות חסומות').value = 'U-ROOT';
    const newHoliday = sheet.addRow([]);
    cell(newHoliday, 'כותרת').value = 'חג חדש מאקסל';
    cell(newHoliday, 'תאריך התחלה').value = day.startDate;
    cell(newHoliday, 'שם שכבה').value = 'חגים';
    cell(newHoliday, 'מסגרות חסומות').value = 'U-ROOT';
    const report = await admin.backend!.importFile((await workbook.xlsx.writeBuffer()) as ArrayBuffer, false);
    assert.equal(report.added, 2);
    assert.ok(report.invalid.every((row) => row.error === 'המופע כבר קיים, הייבוא מוסיף רק מופעים חדשים'), 'only the existing events are skipped');
    const events = await admin.reopen()('GET', '/api/events');
    assert.equal(events.find((event: any) => event.id === visit.id).blockedUnits, '', 'an existing event is not changed');
    assert.equal(events.find((event: any) => event.id === holiday.id).blockedUnits, '');
    const fromFile = events.find((event: any) => event.title === 'ביקור חדש מאקסל');
    assert.deepEqual([fromFile.layerId, fromFile.blockedUnits], [outside.id, 'U-ROOT']);
    const holidayFromFile = events.find((event: any) => event.title === 'חג חדש מאקסל');
    assert.deepEqual([holidayFromFile.layerId, holidayFromFile.blockedUnits], [holidays.id, '']);
  });

  test("the form's block when the place changes: a holidays layer clears it, an events layer keeps only an administrator's", () => {
    const admin = { role: 'מנהל מערכת' } as any;
    const editor = { role: EDITOR } as any;
    const events = { kind: 'מופעים' } as const;
    const holidaysLayer = { kind: 'חגים' } as const;
    // An editor moving a new event, or one from a unit, into an events layer: the block is removed.
    assert.equal(blockAfterOwnerChange(editor, events, 'U-TEAM', '', false), '');
    assert.equal(blockAfterOwnerChange(editor, events, 'U-TEAM', 'U-TEAM', false), '');
    // An event that was in an events layer when the form opened: back to the administrator's block.
    assert.equal(blockAfterOwnerChange(editor, events, 'U-TEAM', 'U-OPS', true), 'U-OPS');
    // An administrator keeps what is chosen; moving into a unit keeps it too.
    assert.equal(blockAfterOwnerChange(admin, events, 'U-TEAM', '', false), 'U-TEAM');
    assert.equal(blockAfterOwnerChange(editor, undefined, 'U-OPS', 'U-OPS', true), 'U-OPS');
    // A holidays layer blocks nothing, for anyone.
    assert.equal(blockAfterOwnerChange(admin, holidaysLayer, 'U-TEAM', 'U-OPS', true), '');
    assert.equal(blockAfterOwnerChange(editor, holidaysLayer, 'U-TEAM', 'U-OPS', false), '');
  });

  test('a non-admin moving a blocked unit event into an events layer: the save removes the block', async () => {
    // The liaison edits "משאבי אנוש" (no units beneath it), so its block is set by an administrator.
    const unitEvent = await admin('POST', '/api/events', {
      title: 'אירוע חוסם', ...dates(), unitId: hr.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    // Sent with the block, or without it: removed either way, not refused.
    const moved = await liaison.reopen()('PUT', `/api/events/${unitEvent.id}`, {
      layerId: outside.id, blockedUnits: unitEvent.blockedUnits, version: unitEvent.version,
    });
    assert.deepEqual([moved.layerId, moved.blockedUnits], [outside.id, '']);
    const other = await admin.reopen()('POST', '/api/events', {
      title: 'אירוע חוסם 2', ...dates(), unitId: hr.id, categoryId: 'C-EVENT', blockedUnits: [ops.id],
    });
    const movedQuietly = await liaison.reopen()('PUT', `/api/events/${other.id}`, { layerId: outside.id, version: other.version });
    assert.equal(movedQuietly.blockedUnits, '');
    // The same through a request about a locked event, once approved.
    const locked = await admin.reopen()('POST', '/api/events', {
      title: 'אירוע חוסם נעול', ...dates(), unitId: hr.id, categoryId: 'C-EVENT', blockedUnits: [ops.id], locked: true,
    });
    const asked = await liaison.reopen()('POST', '/api/requests', {
      targetId: locked.id, action: 'עדכון', changes: { layerId: outside.id, blockedUnits: locked.blockedUnits }, note: '',
    });
    assert.equal(asked.changes.blockedUnits, '');
    await admin.reopen()('POST', `/api/requests/${asked.id}/approve`, { reason: '' });
    assert.deepEqual([(await fresh(admin, locked.id)).layerId, (await fresh(admin, locked.id)).blockedUnits], [outside.id, '']);
    // An administrator's move keeps it (see above); and back into a unit, a layer event keeps the
    // administrator's block (also covered above).
  });
});
