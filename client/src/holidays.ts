// The Israeli holidays, fasts and national days of a year, worked out in the browser from the
// Hebrew calendar built into it (Intl), so nothing is fetched: the organisation's network is closed.

import { DAY_MS } from './dates.ts';

export interface Holiday {
  title: string;
  startDate: string;
  endDate: string;
}

const hebrewDate = new Intl.DateTimeFormat('en-u-ca-hebrew', {
  timeZone: 'UTC', day: 'numeric', month: 'long', year: 'numeric',
});

const iso = (time: number) => new Date(time).toISOString().slice(0, 10);
const weekday = (date: string) => new Date(`${date}T00:00:00Z`).getUTCDay(); // 0 = Sunday … 6 = Saturday
const FRIDAY = 5;
const SATURDAY = 6;

function addDays(date: string, days: number) {
  return iso(Date.parse(`${date}T00:00:00Z`) + days * DAY_MS);
}

/**
 * Every date of the Hebrew year `year` (5787 and so on), keyed by "<month> <day>", e.g.
 * "Nisan 15". In a leap year the second Adar - the one Purim falls in - is keyed "Adar".
 */
function datesOfHebrewYear(year: number) {
  const dates = new Map<string, string>();
  // The year begins in September or October of the Gregorian year 3761 years before it.
  const from = Date.UTC(year - 3761, 7, 15);
  for (let time = from; time < from + 400 * DAY_MS; time += DAY_MS) {
    const parts = Object.fromEntries(hebrewDate.formatToParts(new Date(time)).map((part) => [part.type, part.value]));
    if (Number(parts.year) !== year) continue;
    const month = parts.month === 'Adar II' ? 'Adar' : parts.month;
    dates.set(`${month} ${Number(parts.day)}`, iso(time));
  }
  return dates;
}

function holidaysOfHebrewYear(year: number): Holiday[] {
  const dates = datesOfHebrewYear(year);
  const on = (month: string, day: number) => {
    const date = dates.get(`${month} ${day}`);
    if (!date) throw new Error(`no ${month} ${day} in ${year}`);
    return date;
  };
  const day = (title: string, date: string): Holiday => ({ title, startDate: date, endDate: date });
  const span = (title: string, startDate: string, days: number): Holiday => ({ title, startDate, endDate: addDays(startDate, days - 1) });
  // A fast that would fall on the Sabbath is kept on the next day.
  const fast = (title: string, date: string) => day(title, weekday(date) === SATURDAY ? addDays(date, 1) : date);

  const holidays: Holiday[] = [
    day('ערב ראש השנה', addDays(on('Tishri', 1), -1)),
    span('ראש השנה', on('Tishri', 1), 2),
    fast('צום גדליה', on('Tishri', 3)),
    day('ערב יום כיפור', on('Tishri', 9)),
    day('יום כיפור', on('Tishri', 10)),
    day('ערב סוכות', on('Tishri', 14)),
    day('סוכות', on('Tishri', 15)),
    span('חול המועד סוכות', on('Tishri', 16), 5),
    day('הושענא רבה', on('Tishri', 21)),
    day('שמחת תורה', on('Tishri', 22)),
    // Kislev has 29 or 30 days, so Hanukkah's end is counted, not looked up.
    span('חנוכה', on('Kislev', 25), 8),
    day('צום עשרה בטבת', on('Tevet', 10)),
    day('ט"ו בשבט', on('Shevat', 15)),
    // Moved back to Thursday when it would fall on the Sabbath.
    day('תענית אסתר', weekday(on('Adar', 13)) === SATURDAY ? on('Adar', 11) : on('Adar', 13)),
    day('פורים', on('Adar', 14)),
    day('שושן פורים', on('Adar', 15)),
    day('ערב פסח', on('Nisan', 14)),
    day('פסח', on('Nisan', 15)),
    span('חול המועד פסח', on('Nisan', 16), 5),
    day('שביעי של פסח', on('Nisan', 21)),
    day('יום השואה', holocaustDay(on('Nisan', 27))),
    ...memorialAndIndependence(on('Iyar', 5)),
    day('ל"ג בעומר', on('Iyar', 18)),
    day('יום ירושלים', on('Iyar', 28)),
    day('ערב שבועות', on('Sivan', 5)),
    day('שבועות', on('Sivan', 6)),
    fast('צום י"ז בתמוז', on('Tamuz', 17)),
    fast('תשעה באב', on('Av', 9)),
  ];
  return holidays;
}

/** 27 Nisan; on a Friday it is moved back to Thursday, and on a Sunday on to Monday. */
function holocaustDay(date: string) {
  if (weekday(date) === FRIDAY) return addDays(date, -1);
  if (weekday(date) === 0) return addDays(date, 1);
  return date;
}

/**
 * Independence Day is 5 Iyar and Memorial Day the day before it. Neither may touch the Sabbath:
 * when 5 Iyar is a Friday or a Saturday both move back to Wednesday and Thursday; when it is a
 * Monday both move on a day, so that Memorial Day does not begin on Saturday night.
 */
function memorialAndIndependence(fifthOfIyar: string): Holiday[] {
  const shift = { [FRIDAY]: -1, [SATURDAY]: -2, 1: 1 }[weekday(fifthOfIyar)] ?? 0;
  const independence = addDays(fifthOfIyar, shift);
  return [
    { title: 'יום הזיכרון לחללי מערכות ישראל', startDate: addDays(independence, -1), endDate: addDays(independence, -1) },
    { title: 'יום העצמאות', startDate: independence, endDate: independence },
  ];
}

/** The holidays that begin in the Gregorian year `year`, in date order. */
export function holidaysOfYear(year: number): Holiday[] {
  // A Gregorian year holds the end of one Hebrew year and the start of the next.
  return [year + 3760, year + 3761]
    .flatMap(holidaysOfHebrewYear)
    .filter((holiday) => holiday.startDate.startsWith(`${year}-`))
    .sort((a, b) => a.startDate.localeCompare(b.startDate));
}
