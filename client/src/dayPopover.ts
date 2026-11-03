// The heading of the "+N נוספים" day window of the month view.
import { showWeekdayDate } from './dates.ts';

/** Between the date and each holiday's name in the heading. */
export const HEADING_SEPARATOR = ' · ';

/**
 * The parts of the heading, in reading order: the date ("יום ב׳, 02/11/2026"), then for each holiday
 * of that day the separator and the holiday itself (drawn as its clickable name):
 * "יום ב׳, 02/11/2026 · חנוכה".
 */
export function popoverHeading<T>(date: string, holidays: T[]): Array<string | { holiday: T }> {
  return [showWeekdayDate(date), ...holidays.flatMap((holiday) => [HEADING_SEPARATOR, { holiday }])];
}
