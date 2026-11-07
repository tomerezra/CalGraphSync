// SharePoint version only: an Excel import only adds new events. A row of an event already on the
// site, or of one in the recycle bin, is skipped with its reason; a row whose id is not known is
// added as a new event under a new id; nothing on the site is ever changed by an import.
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

  test('existing and deleted events are skipped with their reason, unknown ids and rows without an id are added', async () => {
    const kept = await admin('POST', '/api/events', sample({ title: 'קיים' }));
    const binned = await admin('POST', '/api/events', sample({ title: 'נמחק' }));
    const exported = await admin.backend!.exportFile(new URLSearchParams());
    await admin('DELETE', `/api/events/${binned.id}`);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported);
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    const cell = (row: ExcelJS.Row, header: string) => row.getCell(headers.indexOf(header));
    const rowOf = (id: string) => {
      let found: ExcelJS.Row | undefined;
      sheet.eachRow((row) => {
        if (cell(row, 'מזהה').value === id) found = row;
      });
      return found!;
    };
    // An existing event edited in the file: still skipped, and left as it is.
    cell(rowOf(kept.id), 'מיקום').value = 'חדר ישיבות';
    const add = (title: string, id = '') => {
      const row = sheet.addRow([]);
      cell(row, 'מזהה').value = id;
      cell(row, 'כותרת').value = title;
      cell(row, 'תאריך התחלה').value = '05/04/2027';
      cell(row, 'מזהה מסגרת').value = 'U-ROOT';
      cell(row, 'קטגוריה').value = 'C-EVENT';
      return row.number;
    };
    const withoutId = add('בלי מזהה');
    const unknown = add('מזהה לא מוכר', 'E-FROM-ELSEWHERE');
    const repeated = add('מזהה לא מוכר, שוב', 'E-FROM-ELSEWHERE');
    const edited = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;

    const expected = [
      { row: rowOf(kept.id).number, title: 'קיים', error: ALREADY_THERE },
      { row: rowOf(binned.id).number, title: 'נמחק', error: IN_RECYCLE_BIN },
      { row: repeated, title: 'מזהה לא מוכר, שוב', error: 'המזהה מופיע בקובץ יותר מפעם אחת' },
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
    const fromUnknown = events.find((event: any) => event.title === 'מזהה לא מוכר');
    assert.ok(fromUnknown && fromUnknown.id !== 'E-FROM-ELSEWHERE', 'an unknown id is added under a new id');
    assert.ok(events.some((event: any) => event.title === 'בלי מזהה'), `row ${withoutId}`);
    assert.ok(unknown < repeated);

    // The same file again adds nothing: the rows added last time are now the same event twice.
    const again = await admin.backend!.importFile(edited, false);
    assert.deepEqual([again.added, again.applied], [0, false]);
  });

  test('a recycle-bin record past its 30 days no longer counts: its row is added under a new id', async () => {
    const old = await admin('POST', '/api/events', sample({ title: 'נמחק מזמן', startDate: '2027-06-06', endDate: '2027-06-06' }));
    const exported = await admin.backend!.exportFile(new URLSearchParams());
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
    assert.deepEqual(report.invalid.filter((row: any) => row.title === 'נמחק מזמן'), []);
    const added = (await fresh('GET', '/api/events')).filter((event: any) => event.title === 'נמחק מזמן');
    assert.equal(added.length, 1);
    assert.notEqual(added[0].id, old.id);
  });

  test('only an administrator imports: not an editor, nor a visitor who is not logged in', async () => {
    const exported = await admin.backend!.exportFile(new URLSearchParams());
    await admin('POST', '/api/users', { username: 'importer', fullName: 'עורך ייבוא', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
    const editor = site.visitor();
    await editor.login('importer');
    await assert.rejects(editor.backend!.importFile(exported, true), refused(403));
    await assert.rejects(site.visitor().backend!.importFile(exported, true), refused(401));
  });
});
