// The tint of a day in the month view (a holiday, a "colours the day" category, blocked dates) is
// drawn one piece per day (client/src/dayTint.ts). A piece across several days is sized by
// FullCalendar in pixels measured from the cells; when the cells were laid out again without a new
// measure (the month scaled in print), the last day of the holiday kept an untinted strip beside
// its number (21.10.2027, the last day of חול המועד סוכות). Client side only.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';
import { dayPieces } from '../client/src/dayTint.ts';
import { holidaysOfYear } from '../client/src/holidays.ts';

const read = (name: string) => fs.readFileSync(new URL(`../client/src/${name}`, import.meta.url), 'utf8');

test('חול המועד סוכות 2027 (17-21.10): one piece of exactly one day for each of its days', () => {
  const chol = holidaysOfYear(2027).find((holiday) => holiday.title === 'חול המועד סוכות')!;
  assert.deepEqual([chol.startDate, chol.endDate], ['2027-10-17', '2027-10-21']);
  // The grid of October 2027: Sunday 26.9 to Saturday 6.11 (the end is exclusive).
  const pieces = dayPieces('E1:tint', chol.startDate, chol.endDate, '2027-09-26', '2027-11-07');
  assert.deepEqual(pieces.map((piece) => piece.start), ['2027-10-17', '2027-10-18', '2027-10-19', '2027-10-20', '2027-10-21']);
  for (const piece of pieces) {
    assert.equal(Date.parse(piece.end) - Date.parse(piece.start), 24 * 3600 * 1000, `${piece.start} is one day`);
    assert.equal(piece.id, `E1:tint:${piece.start}`);
  }
  // The same ids every time, so a redraw replaces the pieces instead of adding to them.
  assert.deepEqual(dayPieces('E1:tint', chol.startDate, chol.endDate, '2027-09-26', '2027-11-07'), pieces);
});

test('one day, and days beyond the grid not drawn', () => {
  assert.deepEqual(dayPieces('X', '2027-10-22', '2027-10-22', '2027-09-26', '2027-11-07'), [{ id: 'X:2027-10-22', start: '2027-10-22', end: '2027-10-23' }]);
  // A block of dates from September to December: only the grid's days, 26.9 to 6.11.
  const long = dayPieces('B:blocked', '2027-09-01', '2027-12-31', '2027-09-26', '2027-11-07');
  assert.equal(long.length, 42);
  assert.equal(long[0].start, '2027-09-26');
  assert.equal(long.at(-1)!.start, '2027-11-06');
  // Across a month's end, and nothing at all outside the grid.
  assert.deepEqual(dayPieces('Y', '2027-10-31', '2027-11-01', '2027-09-26', '2027-11-07').map((piece) => piece.end), ['2027-11-01', '2027-11-02']);
  assert.deepEqual(dayPieces('Z', '2027-12-01', '2027-12-03', '2027-09-26', '2027-11-07'), []);
});

test('the month view draws every day tint - holidays, "colours the day" categories, blocked dates - day by day', () => {
  const calendar = read('MonthCalendar.tsx');
  assert.match(calendar, /import \{ dayPieces \} from '\.\/dayTint'/);
  for (const [id, name] of [['tint', 'holiday-day'], ['tint', 'tinted-day'], ['blocked', 'blocked-days']]) {
    const piece = new RegExp(`dayPieces\\(\`\\$\\{event\\.id\\}:${id}\`, event\\.startDate, event\\.endDate, from, to\\)\\.map\\(\\(piece\\) => \\(\\{[^]*?'${name}'`);
    assert.match(calendar, piece, name);
  }
  // No background tint is given an end of its own (which could span several days).
  assert.doesNotMatch(calendar, /display: 'background',[^}]*end:/);
  assert.doesNotMatch(calendar, /end: addDays\(event\.endDate, 1\),\s*allDay: true,\s*display: 'background'/);
});
