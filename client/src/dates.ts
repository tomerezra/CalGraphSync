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

const longDate = new Intl.DateTimeFormat('he-IL', {
  weekday: 'long',
  day: 'numeric',
  month: 'long',
  year: 'numeric',
  timeZone: 'UTC',
});

export function formatDate(isoDate: string) {
  const [y, m, d] = isoDate.split('-').map(Number);
  return longDate.format(new Date(Date.UTC(y, m - 1, d)));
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
