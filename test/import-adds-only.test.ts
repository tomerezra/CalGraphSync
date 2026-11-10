// SharePoint version only: an Excel import only adds new events. A row of an event already on the
// site, or of one in the recycle bin, is skipped with its reason; nothing on the site is ever
// changed by an import.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import { ALREADY_THERE, IN_RECYCLE_BIN } from '../client/src/files/excel.ts';
import { EDITOR } from '../client/src/files/rules.ts';
import { type Api, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const sample = (overrides = {}) => ({
  title: 'כנס', startDate: '2027-04-04', endDate: '2027-04-04', unitId: 'U-ROOT', categoryId: 'C-EVENT', ...overrides,
});

describe('an Excel import only adds new events (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  before(async () => {
    site = await folderSite();
    admin = site.admin;
  });
  after(() => site.close());

  // The tool's layout: title, start, end, start time, end time, מסגרת / שכבה, category, type.
  const row = (title: string, startDate = '05/04/2027') => [title, startDate, '', '', '', 'הארגון', 'אירוע', 'ציבורי (כולם)'];
  async function withRows(exported: ArrayBuffer, rows: unknown[][]) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported);
    for (const added of rows) workbook.getWorksheet('מופעים')!.addRow(added);
    return (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
  }
  const exportAll = (api: Api) => api.backend!.exportFile({ from: '2027-01-01', to: '2027-12-31', units: ['U-ROOT'], layers: [] });

  test('existing and deleted events are skipped with their reason, new rows are added', async () => {
    const kept = await admin('POST', '/api/events', sample({ title: 'קיים' }));
    const binned = await admin('POST', '/api/events', sample({ title: 'נמחק' }));
    const exported = await exportAll(admin);
    await admin('DELETE', `/api/events/${binned.id}`);
    const edited = await withRows(exported, [row('חדש'), row('חדש שני')]);

    // The exported rows, by date and then by title.
    const expected = [
      { row: 2, title: 'נמחק', error: IN_RECYCLE_BIN },
      { row: 3, title: 'קיים', error: ALREADY_THERE },
    ];
    const preview = await admin.backend!.importFile(edited, true);
    assert.deepEqual(preview, { added: 2, invalid: expected, applied: false }, 'no update count in the report');

    const report = await admin.backend!.importFile(edited, false);
    assert.deepEqual(report, { added: 2, invalid: expected, applied: true });
    const events = await admin.reopen()('GET', '/api/events');
    assert.equal(events.length, 3);
    const same = events.find((event: any) => event.id === kept.id);
    assert.deepEqual([same.location, same.version], [kept.location, kept.version], 'an existing event is never changed');
    assert.ok(!events.some((event: any) => event.id === binned.id), 'a deleted event stays in the recycle bin');
    assert.ok((await admin('GET', '/api/deleted')).some((record: any) => record.event.id === binned.id));

    // The same file again adds nothing: the rows added last time are now there.
    const again = await admin.backend!.importFile(edited, false);
    assert.deepEqual([again.added, again.applied], [0, false]);
  });

  test('a recycle-bin record past its 30 days no longer counts: its row is added as a new event', async () => {
    const old = await admin('POST', '/api/events', sample({ title: 'נמחק מזמן', startDate: '2027-06-06', endDate: '2027-06-06' }));
    const exported = await exportAll(admin);
    await admin('DELETE', `/api/events/${old.id}`);
    // The record stays in the events file until that file is saved again; make it 40 days old.
    const file = path.join(site.dataDir!, 'calendar-events-U-ROOT.txt');
    const content = JSON.parse(await fs.readFile(file, 'utf8'));
    const record = content.deleted.find((candidate: any) => candidate.event.id === old.id);
    record.deletedAt = new Date(Date.now() - 40 * 86_400_000).toISOString();
    await fs.writeFile(file, JSON.stringify(content));

    const fresh = admin.reopen();
    assert.ok(!(await fresh('GET', '/api/deleted')).some((candidate: any) => candidate.event.id === old.id), 'not shown in the bin');
    const report = await fresh.backend!.importFile(exported, false);
    assert.deepEqual(report.invalid.filter((bad: any) => bad.title === 'נמחק מזמן'), []);
    const added = (await fresh('GET', '/api/events')).filter((event: any) => event.title === 'נמחק מזמן');
    assert.equal(added.length, 1);
    assert.notEqual(added[0].id, old.id);
  });

  test('administrators and editors import; a visitor who is not logged in does not', async () => {
    const exported = await exportAll(admin);
    await admin('POST', '/api/users', { username: 'importer', fullName: 'עורך ייבוא', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
    const editor = site.visitor();
    await editor.login('importer');
    const report = await editor.backend!.importFile(await withRows(exported, [row('של עורך', '07/07/2027')]), true);
    assert.equal(report.added, 1);
    await assert.rejects(site.visitor().backend!.importFile(exported, true), refused(401));
  });
});
