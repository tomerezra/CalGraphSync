// The list view (SharePoint version): the events of the month on screen, grouped by day like a
// diary. Pure logic only, so that it can be tested; the drawing is in EventList.tsx.
//
// An event of several days is listed once, on its first day, with its range. One that started in
// an earlier month and runs into this one is listed on the month's first day (before that day's own
// events), so that it does not disappear. The days of a holidays layer are not listed as events:
// their names go beside the heading of each of their days.
import { addDays, DAY_MS, monthBounds, showDateRange, showWeekdayDate } from './dates.ts';
import type { CalendarEvent } from './types.ts';

export interface ListRow {
  event: CalendarEvent;
  /** Started before the month shown: listed on the month's first day. */
  carried: boolean;
}

export interface ListDay {
  /** YYYY-MM-DD */
  date: string;
  /** The holidays on this day (events of a holidays layer). */
  holidays: CalendarEvent[];
  rows: ListRow[];
}

const MONTHS = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר'];

const parts = (isoDate: string) => isoDate.split('-').map(Number) as [number, number, number];

/** "אוקטובר 2026" for 2026-10. */
export function monthTitle(month: string) {
  const [year, m] = parts(`${month}-01`);
  return `${MONTHS[m - 1]} ${year}`;
}

/** "יום א׳, 04/10/2026" - the heading of a day. */
export const dayTitle = (isoDate: string) => showWeekdayDate(isoDate);

/** How many days an event lasts, both ends included. */
export function dayCount(startDate: string, endDate: string) {
  return Math.round((Date.parse(endDate) - Date.parse(startDate)) / DAY_MS) + 1;
}

/**
 * The dates of an event of several days: "11/10/2026 – 13/10/2026 · 3 ימים" ("יומיים" for two
 * days). "" for an event of one day: the day heading above it already shows the date.
 */
export function rangeLabel(startDate: string, endDate: string) {
  if (startDate === endDate) return '';
  const days = dayCount(startDate, endDate);
  const length = days === 2 ? 'יומיים' : `${days} ימים`;
  return `${showDateRange(startDate, endDate)} · ${length}`;
}

/** "09:00–11:00", "09:00" when there is no end, "כל היום" without hours. */
export function timeLabel(event: Pick<CalendarEvent, 'startTime' | 'endTime'>) {
  if (!event.startTime) return 'כל היום';
  return event.endTime ? `${event.startTime}–${event.endTime}` : event.startTime;
}

function compareRows(a: ListRow, b: ListRow) {
  if (a.carried !== b.carried) return a.carried ? -1 : 1;
  if (a.carried && a.event.startDate !== b.event.startDate) return a.event.startDate < b.event.startDate ? -1 : 1;
  // Without hours first (as in the mock-up), then by the hour, then by the title.
  if (a.event.startTime !== b.event.startTime) return a.event.startTime < b.event.startTime ? -1 : 1;
  return a.event.title.localeCompare(b.event.title, 'he');
}

/**
 * The days of the month (YYYY-MM) that have something to list, in order. `events` are those the
 * filters show for the month (any that do not touch the month are left out); `isHoliday` tells
 * the days of a holidays layer apart.
 */
export function groupByDay(events: CalendarEvent[], month: string, isHoliday: (event: CalendarEvent) => boolean): ListDay[] {
  const { first, last } = monthBounds(month);
  const days = new Map<string, ListDay>();
  const dayOf = (date: string) => {
    let day = days.get(date);
    if (!day) days.set(date, (day = { date, holidays: [], rows: [] }));
    return day;
  };
  for (const event of events) {
    if (event.endDate < first || event.startDate > last) continue;
    if (isHoliday(event)) {
      const end = event.endDate < last ? event.endDate : last;
      for (let date = event.startDate < first ? first : event.startDate; date <= end; date = addDays(date, 1)) {
        dayOf(date).holidays.push(event);
      }
      continue;
    }
    const carried = event.startDate < first;
    dayOf(carried ? first : event.startDate).rows.push({ event, carried });
  }
  const list = [...days.values()].sort((a, b) => (a.date < b.date ? -1 : 1));
  for (const day of list) day.rows.sort(compareRows);
  return list;
}

/** How many events (not holidays) a grouped month lists. */
export const eventCount = (days: ListDay[]) => days.reduce((sum, day) => sum + day.rows.length, 0);
