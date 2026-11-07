// Uniform dates (SharePoint version, package 2A): every date shown is dd/mm/yyyy with the year,
// times are 24-hour, and saved moments are shown in Israel time whatever the computer's own time
// zone. Also: the Excel "נוצר/עודכן בתאריך" columns are real date-time cells in Israel time; the
// recent-changes list keeps its last read on a failed read; and the page hears when reading the
// SharePoint folder fails and succeeds again (the amber "אין חיבור" notice).
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import {
  eventWhen, israelFileStamp, israelIsoDate, israelWallClock, showDate, showDateRange, showStamp, showStampDate, showTime,
  showWeekdayDate,
} from '../client/src/dates.ts';
import { Database } from '../client/src/files/database.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { cardDates } from '../client/src/legend.ts';
import { dayTitle, rangeLabel } from '../client/src/listView.ts';
import { printedAt } from '../client/src/printHeader.ts';
import { afterFailedRead, readKey } from '../client/src/requestsList.ts';
import { library } from './retry-helpers.ts';
import { folderSite } from './sites.ts';

describe('dates as shown (one rule everywhere)', () => {
  test('date only, with weekday, and a range', () => {
    assert.equal(showDate('2026-11-02'), '02/11/2026');
    assert.equal(showWeekdayDate('2026-11-02'), 'יום ב׳, 02/11/2026');
    assert.equal(showWeekdayDate('2026-11-01'), 'יום א׳, 01/11/2026');
    assert.equal(showWeekdayDate('2026-11-07'), 'יום ש׳, 07/11/2026');
    assert.equal(showDateRange('2026-11-02', '2026-11-04'), '02/11/2026 – 04/11/2026');
    assert.equal(showDateRange('2026-11-02', '2026-11-02'), '02/11/2026');
  });

  test('event details: one day, hours, several days', () => {
    const base = { startDate: '2026-11-02', endDate: '2026-11-02', startTime: '', endTime: '' };
    assert.equal(eventWhen(base), 'יום ב׳, 02/11/2026');
    assert.equal(eventWhen({ ...base, startTime: '14:30', endTime: '16:00' }), 'יום ב׳, 02/11/2026, 14:30–16:00');
    assert.equal(eventWhen({ ...base, startTime: '14:30' }), 'יום ב׳, 02/11/2026, 14:30');
    assert.equal(
      eventWhen({ ...base, endDate: '2026-11-04', startTime: '09:00', endTime: '16:00' }),
      'יום ב׳, 02/11/2026 09:00 – יום ד׳, 04/11/2026 16:00',
    );
    assert.equal(eventWhen({ ...base, endDate: '2026-11-04' }), 'יום ב׳, 02/11/2026 – יום ד׳, 04/11/2026');
  });

  test('the hover card, the list view day heading and range', () => {
    assert.equal(cardDates('2026-11-03', '2026-11-03'), 'יום ג׳, 03/11/2026');
    assert.equal(cardDates('2026-12-30', '2027-01-02'), 'יום ד׳, 30/12/2026 – יום ש׳, 02/01/2027');
    assert.equal(dayTitle('2026-10-04'), 'יום א׳, 04/10/2026');
    assert.equal(rangeLabel('2026-11-02', '2026-11-04'), '02/11/2026 – 04/11/2026 · 3 ימים');
    assert.equal(rangeLabel('2026-11-02', '2026-11-03'), '02/11/2026 – 03/11/2026 · יומיים');
    assert.equal(rangeLabel('2026-11-02', '2026-11-02'), '', 'one day: no date (the day heading shows it)');
  });

  test('saved moments are shown in Israel time, winter and summer', () => {
    // 22:30 UTC on 1 November is already 2 November in Israel (UTC+2).
    const winter = '2026-11-01T22:30:00.000Z';
    assert.equal(israelIsoDate(winter), '2026-11-02');
    assert.equal(showStampDate(winter), '02/11/2026');
    assert.equal(showTime(winter), '00:30');
    assert.equal(showStamp(winter), '02/11/2026 00:30');
    // Summer time (UTC+3).
    const summer = '2026-07-01T21:30:00.000Z';
    assert.equal(showStamp(summer), '02/07/2026 00:30');
    assert.equal(showStamp('2026-07-02T11:05:00.000Z'), '02/07/2026 14:05');
    assert.equal(printedAt(new Date('2026-10-22T11:05:00.000Z')), '22/10/2026 14:05');
  });

  test('a file name stamp and a wall-clock Date, in Israel time', () => {
    assert.equal(israelFileStamp('2026-11-01T22:30:05.000Z'), '2026-11-02T00-30-05');
    assert.equal(israelWallClock('2026-11-01T22:30:05.000Z').toISOString(), '2026-11-02T00:30:05.000Z');
  });
});

describe('Excel export: created and updated at as date-time cells (no server)', () => {
  test('the cells are dates in Israel time with the dd/mm/yyyy hh:mm format, and the file imports back unchanged', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const event = await admin('POST', '/api/events', { title: 'שעון', startDate: '2026-11-02', endDate: '2026-11-02', unitId: 'U-ROOT', categoryId: 'C-EVENT' });
      const exported = await admin.backend!.exportFile(new URLSearchParams());
      const { default: ExcelJS } = await import('exceljs');
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(exported);
      const sheet = workbook.getWorksheet('מופעים')!;
      const headers = sheet.getRow(1).values as string[];
      let found = false;
      sheet.eachRow((row, number) => {
        if (number === 1 || row.getCell(headers.indexOf('מזהה')).value !== event.id) return;
        found = true;
        for (const [header, saved] of [['נוצר בתאריך', event.createdAt], ['עודכן בתאריך', event.updatedAt]]) {
          const cell = row.getCell(headers.indexOf(header));
          assert.ok(cell.value instanceof Date, `${header} is a date cell`);
          assert.equal((cell.value as Date).toISOString(), israelWallClock(saved).toISOString());
          assert.equal(cell.numFmt, 'dd/mm/yyyy hh:mm');
        }
      });
      assert.ok(found);
      const report = await admin.backend!.importFile(exported, false);
      assert.deepEqual([report.added, report.applied], [0, false]);
      assert.ok(report.invalid.length > 0 && report.invalid.every((row) => row.error === 'המופע כבר קיים, הייבוא מוסיף רק מופעים חדשים'));
    } finally {
      await site.close();
    }
  });
});

describe('the recent changes list after a failed read', () => {
  test('kept for the same user and internal choice, empty for anything else', () => {
    const held = [{ id: 'C1' }];
    assert.deepEqual(afterFailedRead(held, readKey('U1', false), readKey('U1', false)), held);
    assert.deepEqual(afterFailedRead(held, readKey(null, false), readKey(null, false)), held, 'a visitor keeps it too');
    assert.deepEqual(afterFailedRead(held, readKey('U1', false), readKey('U2', false)), []);
    assert.deepEqual(afterFailedRead(held, readKey('U1', false), readKey(null, false)), [], 'after logging out');
    assert.deepEqual(afterFailedRead(held, readKey('U1', false), readKey('U1', true)), [], 'internal events now asked for');
    assert.deepEqual(afterFailedRead(held, null, readKey('U1', false)), [], 'nothing read yet');
  });
});

describe('reading the SharePoint folder fails and succeeds again (no server)', () => {
  test('listeners hear false once on failure and true once when reading works again', async () => {
    const lib = await library();
    try {
      await lib.browser()('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: 'test-password-1' });
      const storage = new FolderStorage(lib.folderUrl);
      const database = new Database(storage);
      const heard: boolean[] = [];
      database.onReadState((ok) => heard.push(ok));
      await database.read(true);
      assert.deepEqual(heard, [], 'nothing to say while reading works');

      const { read, etags } = storage;
      storage.read = async () => {
        throw new StorageError('אין תקשורת עם SharePoint.', 0, true);
      };
      storage.etags = async () => {
        throw new StorageError('אין תקשורת עם SharePoint.', 0, true);
      };
      // The files must be fetched again, not served from what was read before.
      (database as any).files.clear();
      await assert.rejects(database.read(true));
      await database.refresh();
      assert.deepEqual(heard, [false], 'told once, not on every failed read');

      storage.read = read;
      storage.etags = etags;
      await database.refresh();
      assert.deepEqual(heard, [false, true]);
      assert.ok(await database.read(true));
      assert.deepEqual(heard, [false, true]);
    } finally {
      await lib.close();
    }
  });
});
