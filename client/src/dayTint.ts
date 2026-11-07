// The tint of a day in the month view (a holiday, a "colours the day" category, blocked dates) is
// drawn as one background piece per day, never as one piece across several days.
//
// Why: FullCalendar draws a background event of several days as one box inside the cell of its
// first day, as wide as the days it covers - a width in pixels measured from the cells at the time.
// When the cells are laid out again without FullCalendar measuring them (in print the month is
// scaled with CSS zoom, under which it measures scaled pixels but draws unscaled ones), the box no
// longer reaches the end: the LAST day of the holiday was left with an untinted strip on its far
// side, next to the day's number (21.10.2027, the last day of חול המועד סוכות), while the days in
// the middle stayed covered. A piece of one day sits in its own cell with no width in pixels
// (left: 0; right: 0), so it always fills its day whatever the layout.
import { addDays } from './dates.ts';

export interface DayPiece {
  /** The piece's own id: the source's id and its day, the same every time it is drawn. */
  id: string;
  /** The day (YYYY-MM-DD). */
  start: string;
  /** The next day: FullCalendar's end of an all-day event is exclusive. */
  end: string;
}

/**
 * One piece for every day of `startDate`..`endDate` (inclusive) that is on the grid, `from`
 * (inclusive) to `to` (exclusive) - a long block of dates draws only the days that are shown.
 */
export function dayPieces(id: string, startDate: string, endDate: string, from: string, to: string): DayPiece[] {
  const pieces: DayPiece[] = [];
  const first = startDate > from ? startDate : from;
  for (let day = first; day <= endDate && day < to; day = addDays(day, 1)) {
    pieces.push({ id: `${id}:${day}`, start: day, end: addDays(day, 1) });
  }
  return pieces;
}
