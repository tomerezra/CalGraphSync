// The week column of the month view (SharePoint version): a narrow column at the start (right) of
// every week row with the week's number and the long "first and last day only" events (those drawn
// as "תחילת …"/"סיום …" markers, see drawnAsEdges) that run during that week. Pure logic only, so
// that it can be tested; the drawing is in MonthCalendar.tsx.
import { addDays } from './dates.ts';

/** The events of one week row (`sunday` is its first day): those `inColumn` that run on any of its days, by start date, then title. */
export function weekItems<T extends { startDate: string; endDate: string; title: string }>(
  events: T[],
  sunday: string,
  inColumn: (event: T) => boolean,
): T[] {
  const saturday = addDays(sunday, 6);
  return events
    .filter((event) => inColumn(event) && event.startDate <= saturday && event.endDate >= sunday)
    .sort((a, b) => a.startDate.localeCompare(b.startDate) || a.title.localeCompare(b.title, 'he'));
}

/**
 * How many of a week's `count` items fit in `available` pixels, each `itemHeight` tall. When they do
 * not all fit, room is kept for the "+N נוספים" link (`moreHeight`), as the calendar does in its days.
 */
export function weekFit(count: number, available: number, itemHeight: number, moreHeight = itemHeight) {
  if (itemHeight <= 0 || count * itemHeight <= available) return count;
  return Math.max(0, Math.min(count - 1, Math.floor((available - moreHeight) / itemHeight)));
}

/** The words of the "+N" link under the items that did not fit. */
export const moreLabel = (hidden: number) => `+${hidden} נוספים`;

/** The Sundays that start the rows of a month view from `start` (a Sunday) to `end` (exclusive). */
export function weekStarts(start: string, end: string) {
  const sundays: string[] = [];
  for (let day = start; day < end; day = addDays(day, 7)) sundays.push(day);
  return sundays;
}
