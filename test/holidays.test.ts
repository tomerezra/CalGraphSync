// The holidays worked out from the Hebrew calendar, checked against the published dates of
// several years - including each of the rules that move a day off or away from the Sabbath.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { holidaysOfYear } from '../client/src/holidays.ts';

const dateOf = (year: number, title: string) => {
  const found = holidaysOfYear(year).filter((holiday) => holiday.title === title);
  assert.equal(found.length, 1, `${title} in ${year}`);
  return found[0].startDate;
};

test('the main holidays fall on their known dates', () => {
  assert.equal(dateOf(2025, 'ראש השנה'), '2025-09-23');
  assert.equal(dateOf(2025, 'יום כיפור'), '2025-10-02');
  assert.equal(dateOf(2025, 'חנוכה'), '2025-12-15');
  assert.equal(dateOf(2026, 'פסח'), '2026-04-02');
  assert.equal(dateOf(2026, 'ראש השנה'), '2026-09-12');
  assert.equal(dateOf(2026, 'יום כיפור'), '2026-09-21');
  assert.equal(dateOf(2026, 'סוכות'), '2026-09-26');
  assert.equal(dateOf(2027, 'פסח'), '2027-04-22');
});

test('in a leap year Purim is in the second Adar', () => {
  assert.equal(dateOf(2024, 'פורים'), '2024-03-24');
  assert.equal(dateOf(2027, 'פורים'), '2027-03-23');
  assert.equal(dateOf(2025, 'פורים'), '2025-03-14');
});

test('days that span several days end on the right day', () => {
  const hanukkah = holidaysOfYear(2025).find((holiday) => holiday.title === 'חנוכה')!;
  assert.equal(hanukkah.endDate, '2025-12-22');
  const roshHashana = holidaysOfYear(2026).find((holiday) => holiday.title === 'ראש השנה')!;
  assert.equal(roshHashana.endDate, '2026-09-13');
  const cholHamoed = holidaysOfYear(2026).find((holiday) => holiday.title === 'חול המועד פסח')!;
  assert.deepEqual([cholHamoed.startDate, cholHamoed.endDate], ['2026-04-03', '2026-04-07']);
});

test('Memorial Day and Independence Day are moved off the Sabbath', () => {
  // 5 Iyar on a Saturday: both move back to Wednesday and Thursday.
  assert.equal(dateOf(2025, 'יום הזיכרון לחללי מערכות ישראל'), '2025-04-30');
  assert.equal(dateOf(2025, 'יום העצמאות'), '2025-05-01');
  // On a Monday: both move on a day.
  assert.equal(dateOf(2024, 'יום הזיכרון לחללי מערכות ישראל'), '2024-05-13');
  assert.equal(dateOf(2024, 'יום העצמאות'), '2024-05-14');
  // On a Wednesday: unchanged.
  assert.equal(dateOf(2026, 'יום העצמאות'), '2026-04-22');
  // On a Friday: back to Thursday.
  assert.equal(dateOf(2022, 'יום העצמאות'), '2022-05-05');
});

test('Holocaust Day and the fasts are moved as the rules say', () => {
  // 27 Nisan on a Sunday: on to Monday.
  assert.equal(dateOf(2024, 'יום השואה'), '2024-05-06');
  // On a Thursday: unchanged.
  assert.equal(dateOf(2025, 'יום השואה'), '2025-04-24');
  // 9 Av on a Saturday: kept on Sunday.
  assert.equal(dateOf(2025, 'תשעה באב'), '2025-08-03');
  // 13 Adar on a Saturday: the Fast of Esther moves back to Thursday.
  assert.equal(dateOf(2017, 'תענית אסתר'), '2017-03-09');
});

test('each holiday appears once a year, in date order', () => {
  for (const year of [2024, 2025, 2026, 2027, 2028, 2030]) {
    const holidays = holidaysOfYear(year);
    // The Tenth of Tevet falls in late December or in January, so a Gregorian year can hold
    // none of it or two; everything else is there exactly once.
    const titles = holidays.map((holiday) => holiday.title).filter((title) => title !== 'צום עשרה בטבת');
    assert.equal(new Set(titles).size, titles.length, `duplicates in ${year}`);
    assert.equal(titles.length, 28, `count in ${year}`);
    assert.deepEqual(holidays.map((holiday) => holiday.startDate), [...holidays.map((holiday) => holiday.startDate)].sort());
  }
});
