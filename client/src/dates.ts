/** One day in milliseconds. */
export const DAY_MS = 24 * 60 * 60 * 1000;

const pad = (n: number) => String(n).padStart(2, '0');

/** Local calendar date of a Date object as YYYY-MM-DD. */
export function toIsoDate(date: Date) {
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

export function addDays(isoDate: string, days: number) {
  const [y, m, d] = isoDate.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d + days)).toISOString().slice(0, 10);
}

// --- Showing dates (one rule everywhere, 2.11) ---------------------------------------------------
// A date is always dd/mm/yyyy with the year, times are 24-hour, and every moment (a saved time such
// as "added at") is shown in Israel time, whatever the computer's own time zone or language.
// A calendar date (YYYY-MM-DD, as stored on an event) is a plain day and needs no time zone.

/** The time zone every moment is shown in. */
export const ISRAEL_TIME_ZONE = 'Asia/Jerusalem';

/** The separator between the two ends of a date range: an en dash with spaces. */
export const RANGE_DASH = ' – ';

const WEEKDAY_LETTERS = ['א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ש'];

/** YYYY-MM-DD of a year, a month (1-12) and a day. */
export const isoOfParts = (year: number, month: number, day: number) => `${year}-${pad(month)}-${pad(day)}`;

/** "02/11/2026" for 2026-11-02. */
export function showDate(isoDate: string) {
  const [y, m, d] = isoDate.split('-');
  return `${d}/${m}/${y}`;
}

/** "יום ב׳, 02/11/2026" for 2026-11-02. */
export function showWeekdayDate(isoDate: string) {
  const [y, m, d] = isoDate.split('-').map(Number);
  return `יום ${WEEKDAY_LETTERS[new Date(Date.UTC(y, m - 1, d)).getUTCDay()]}׳, ${showDate(isoDate)}`;
}

/** "02/11/2026 – 04/11/2026"; just "02/11/2026" for one day. */
export function showDateRange(startDate: string, endDate: string) {
  return startDate === endDate ? showDate(startDate) : `${showDate(startDate)}${RANGE_DASH}${showDate(endDate)}`;
}

/**
 * When an event takes place, as in its details window: "יום ב׳, 02/11/2026, 14:30–16:00" for one
 * day; "יום ב׳, 02/11/2026 09:00 – יום ד׳, 04/11/2026 16:00" for several.
 */
export function eventWhen(event: { startDate: string; endDate: string; startTime: string; endTime: string }) {
  if (event.startDate === event.endDate) {
    const day = showWeekdayDate(event.startDate);
    if (!event.startTime) return day;
    return `${day}, ${event.endTime ? `${event.startTime}–${event.endTime}` : event.startTime}`;
  }
  const start = [showWeekdayDate(event.startDate), event.startTime].filter(Boolean).join(' ');
  const end = [showWeekdayDate(event.endDate), event.endTime].filter(Boolean).join(' ');
  return `${start}${RANGE_DASH}${end}`;
}

const israelFormat = new Intl.DateTimeFormat('en-GB', {
  timeZone: ISRAEL_TIME_ZONE,
  year: 'numeric',
  month: '2-digit',
  day: '2-digit',
  hour: '2-digit',
  minute: '2-digit',
  second: '2-digit',
  hourCycle: 'h23',
});

/** The Israel wall-clock parts of a moment (a Date, an ISO time or milliseconds). */
export function israelParts(time: Date | string | number) {
  const parts: Record<string, string> = {};
  for (const part of israelFormat.formatToParts(new Date(time))) parts[part.type] = part.value;
  return {
    year: Number(parts.year),
    month: Number(parts.month),
    day: Number(parts.day),
    // Some engines write midnight as "24" even with h23.
    hour: Number(parts.hour) % 24,
    minute: Number(parts.minute),
    second: Number(parts.second),
  };
}

/** The Israel calendar date (YYYY-MM-DD) of a moment. */
export function israelIsoDate(time: Date | string | number) {
  const { year, month, day } = israelParts(time);
  return isoOfParts(year, month, day);
}

/** "14:30" - the Israel time of a moment. */
export function showTime(time: Date | string | number) {
  const { hour, minute } = israelParts(time);
  return `${pad(hour)}:${pad(minute)}`;
}

/** "02/11/2026" - the Israel date of a moment. */
export function showStampDate(time: Date | string | number) {
  return showDate(israelIsoDate(time));
}

/** "02/11/2026 14:30" - the Israel date and time of a moment. */
export function showStamp(time: Date | string | number) {
  return `${showStampDate(time)} ${showTime(time)}`;
}

/** "2026-11-02T14-30-05" - a moment in Israel time for a file name (sorts by time). */
export function israelFileStamp(time: Date | string | number) {
  const p = israelParts(time);
  return `${p.year}-${pad(p.month)}-${pad(p.day)}T${pad(p.hour)}-${pad(p.minute)}-${pad(p.second)}`;
}

/**
 * A Date whose UTC parts are the Israel wall-clock of the moment, for a writer (such as Excel) that
 * shows a Date's UTC parts as they are.
 */
export function israelWallClock(time: Date | string | number) {
  const p = israelParts(time);
  return new Date(Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second));
}

/**
 * The week number of a date by the international standard (ISO 8601): weeks run Monday to Sunday,
 * and week 1 is the one that contains the year's first Thursday.
 */
export function isoWeek(isoDate: string) {
  const [y, m, d] = isoDate.split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  // The Thursday of this date's ISO week decides which year the week belongs to.
  date.setUTCDate(date.getUTCDate() + 4 - (date.getUTCDay() || 7));
  const yearStart = Date.UTC(date.getUTCFullYear(), 0, 1);
  return Math.ceil(((date.getTime() - yearStart) / 86_400_000 + 1) / 7);
}

/**
 * The week number shown for a calendar row that runs Sunday to Saturday. Such a row holds six
 * days of one ISO week (Monday to Saturday) and the Sunday that closes the week before; it is
 * given the number of the week most of it belongs to.
 */
export function weekNumberOfRow(sunday: string) {
  return isoWeek(addDays(sunday, 1));
}

/** The month (YYYY-MM) a number of months before (negative) or after this one. */
export function shiftMonth(month: string, by: number) {
  const [y, m] = month.split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1 + by, 1));
  return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}`;
}

/** The first and last day (YYYY-MM-DD) of a month (YYYY-MM). */
export function monthBounds(month: string) {
  return { first: `${month}-01`, last: addDays(`${shiftMonth(month, 1)}-01`, -1) };
}
