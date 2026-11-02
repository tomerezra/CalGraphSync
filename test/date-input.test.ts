// Uniform dates (SharePoint version, package 2B): our own typed date and time fields replace
// Chrome's boxes. The reading rules (client/src/dateInput.ts), the small calendar's days and keys,
// and the one-day "end time before start time" rule, also as the site refuses it.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import {
  DATE_ERROR, END_BEFORE_START, endsBeforeStart, hasTimeProblem, parseDateInput, parseTimeInput, pickerMove, pickerWeeks, shiftDayByMonths, TIME_ERROR,
} from '../client/src/dateInput.ts';
import { folderSite } from './sites.ts';

const TODAY = '2026-11-02';

describe('typing a date', () => {
  test('day and month take the current year; slash, dot or dash', () => {
    assert.deepEqual(parseDateInput('2/11', TODAY), { value: '2026-11-02' });
    assert.deepEqual(parseDateInput('5/1', TODAY), { value: '2026-01-05' });
    assert.deepEqual(parseDateInput('2.11', TODAY), { value: '2026-11-02' });
    assert.deepEqual(parseDateInput('2-11', TODAY), { value: '2026-11-02' });
    assert.deepEqual(parseDateInput(' 02/11/2026 ', TODAY), { value: '2026-11-02' });
  });

  test('the current year always, even late in December', () => {
    assert.deepEqual(parseDateInput('5/1', '2026-12-30'), { value: '2026-01-05' });
    assert.deepEqual(parseDateInput('31/12', '2026-12-31'), { value: '2026-12-31' });
  });

  test('a 2-digit year is 20yy; a 4-digit year only 2000-2099', () => {
    assert.deepEqual(parseDateInput('2/11/26', TODAY), { value: '2026-11-02' });
    assert.deepEqual(parseDateInput('2.11.26', TODAY), { value: '2026-11-02' });
    assert.deepEqual(parseDateInput('1-1-00', TODAY), { value: '2000-01-01' });
    assert.deepEqual(parseDateInput('2/11/2099', TODAY), { value: '2099-11-02' });
    assert.deepEqual(parseDateInput('2/11/2000', TODAY), { value: '2000-11-02' });
    assert.deepEqual(parseDateInput('2/11/1999', TODAY), { error: DATE_ERROR });
    assert.deepEqual(parseDateInput('2/11/2100', TODAY), { error: DATE_ERROR });
    assert.deepEqual(parseDateInput('2/11/226', TODAY), { error: DATE_ERROR });
  });

  test('digits only, impossible dates and other text are errors', () => {
    for (const text of ['021126', '02112026', '31/02/2026', '29/02/2026', '0/11/2026', '32/1', '1/13', '1/0', 'abc', '2/11/', '/11', '2//11']) {
      assert.deepEqual(parseDateInput(text, TODAY), { error: DATE_ERROR }, text);
    }
    assert.deepEqual(parseDateInput('29/02/2028', TODAY), { value: '2028-02-29' });
    assert.equal(DATE_ERROR, 'תאריך לא תקין, למשל 02/11/2026');
  });

  test('empty is no date, or an error when the date is required', () => {
    assert.deepEqual(parseDateInput('', TODAY), { value: '' });
    assert.deepEqual(parseDateInput('  ', TODAY), { value: '' });
    assert.deepEqual(parseDateInput('', TODAY, true), { error: DATE_ERROR });
  });
});

describe('typing a time', () => {
  test('short typing', () => {
    assert.deepEqual(parseTimeInput('9'), { value: '09:00' });
    assert.deepEqual(parseTimeInput('09'), { value: '09:00' });
    assert.deepEqual(parseTimeInput('0'), { value: '00:00' });
    assert.deepEqual(parseTimeInput('23'), { value: '23:00' });
    assert.deepEqual(parseTimeInput('930'), { value: '09:30' });
    assert.deepEqual(parseTimeInput('2130'), { value: '21:30' });
    assert.deepEqual(parseTimeInput('0930'), { value: '09:30' });
    assert.deepEqual(parseTimeInput('9:3'), { value: '09:30' });
    assert.deepEqual(parseTimeInput('9:30'), { value: '09:30' });
    assert.deepEqual(parseTimeInput(' 21:05 '), { value: '21:05' });
    assert.deepEqual(parseTimeInput('2359'), { value: '23:59' });
  });

  test('impossible times are errors; empty is no hours', () => {
    for (const text of ['93', '24', '2400', '25:00', '960', '12:60', '12345', '9.30', 'abc', ':30', '9:']) {
      assert.deepEqual(parseTimeInput(text), { error: TIME_ERROR }, text);
    }
    assert.equal(TIME_ERROR, 'שעה לא תקינה, למשל 09:30');
    assert.deepEqual(parseTimeInput(''), { value: '' });
  });
});

describe('end time before start time', () => {
  const day = { startDate: '2026-11-02', endDate: '2026-11-02' };
  test('only on a one-day event; equal is allowed', () => {
    assert.equal(endsBeforeStart({ ...day, startTime: '10:00', endTime: '09:30' }), true);
    assert.equal(endsBeforeStart({ ...day, startTime: '10:00', endTime: '10:00' }), false);
    assert.equal(endsBeforeStart({ ...day, startTime: '10:00', endTime: '' }), false);
    assert.equal(endsBeforeStart({ startDate: '2026-11-02', endDate: '2026-11-03', startTime: '10:00', endTime: '09:00' }), false);
    assert.equal(END_BEFORE_START, 'שעת הסיום לפני שעת ההתחלה');
  });

  test('the site refuses it with the same words, and allows it over several days', async () => {
    const site = await folderSite();
    try {
      const event = { title: 'שעות', unitId: 'U-ROOT', categoryId: 'C-EVENT', startTime: '10:00', endTime: '09:00' };
      await assert.rejects(
        site.admin('POST', '/api/events', { ...event, ...day }),
        (err: any) => err.status === 400 && err.message === END_BEFORE_START,
      );
      const created = await site.admin('POST', '/api/events', { ...event, startDate: '2026-11-02', endDate: '2026-11-03' });
      assert.equal(created.endTime, '09:00');
      const same = await site.admin('POST', '/api/events', { ...event, ...day, endTime: '10:00' });
      assert.equal(same.endTime, '10:00');
    } finally {
      await site.close();
    }
  });
});

describe('a time error opens "פרטים נוספים"', () => {
  const day = { startDate: '2026-11-02', endDate: '2026-11-02', startTime: '10:00', endTime: '11:00' };

  test('a red start or end time, or an end before the start on one day', () => {
    assert.equal(hasTimeProblem({}, day), false);
    assert.equal(hasTimeProblem({ startTime: true }, day), true);
    assert.equal(hasTimeProblem({ endTime: true }, day), true);
    assert.equal(hasTimeProblem({}, { ...day, endTime: '09:00' }), true);
  });

  test('a red date, or an earlier end time over several days, does not', () => {
    assert.equal(hasTimeProblem({ startDate: true, endDate: true, startTime: false }, day), false);
    assert.equal(hasTimeProblem({}, { ...day, endDate: '2026-11-03', endTime: '09:00' }), false);
  });
});

describe('the small calendar', () => {
  test('weeks start on Sunday, with blanks outside the month', () => {
    const weeks = pickerWeeks('2026-11');
    // 1 November 2026 is a Sunday.
    assert.deepEqual(weeks[0], ['2026-11-01', '2026-11-02', '2026-11-03', '2026-11-04', '2026-11-05', '2026-11-06', '2026-11-07']);
    assert.deepEqual(weeks.at(-1), ['2026-11-29', '2026-11-30', null, null, null, null, null]);
    // 1 February 2026 is a Sunday too; 1 January 2026 a Thursday.
    assert.deepEqual(pickerWeeks('2026-01')[0], [null, null, null, null, '2026-01-01', '2026-01-02', '2026-01-03']);
    assert.equal(pickerWeeks('2026-02').length, 4);
  });

  test('keys move the day (right to left: the left arrow is the next day)', () => {
    assert.equal(pickerMove('2026-11-30', 'ArrowLeft'), '2026-12-01');
    assert.equal(pickerMove('2026-11-01', 'ArrowRight'), '2026-10-31');
    assert.equal(pickerMove('2026-11-02', 'ArrowUp'), '2026-10-26');
    assert.equal(pickerMove('2026-11-02', 'ArrowDown'), '2026-11-09');
    assert.equal(pickerMove('2026-11-02', 'PageUp'), '2026-10-02');
    assert.equal(pickerMove('2026-12-15', 'PageDown'), '2027-01-15');
    assert.equal(pickerMove('2026-11-02', 'Enter'), null);
    assert.equal(shiftDayByMonths('2026-01-31', 1), '2026-02-28');
    assert.equal(shiftDayByMonths('2026-03-31', -1), '2026-02-28');
  });
});
