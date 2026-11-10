// "לוח מיקומים" (SharePoint version): pure helpers of the week drawn by LocationView.tsx, kept
// apart so the tests can check them without a browser.
import { addDays, RANGE_DASH, showDate, showWeekdayDate, weekNumberOfRow } from './dates.ts';
import type { View } from './filters.ts';
import type { Booking } from './locationRules.ts';

/** The hours always shown: 07:00 to 19:00 (the user's choice, 10.11), widened by the week's bookings (see weekHours). */
export const DAY_FROM = 7;
export const DAY_TO = 19;

type Timed = Pick<Booking, 'startDate' | 'endDate' | 'startTime' | 'endTime'>;

/**
 * Where a booking is drawn: from its first day's start time to its last day's end time, as one
 * continuous stretch (an event of several days too, as the busy check takes it, see stretchOf).
 * Without both times (an old event, say) it goes to the "כל היום" row, over its days.
 */
export function bookingSpan(booking: Timed) {
  const endDate = booking.endDate || booking.startDate;
  if (!booking.startTime || !booking.endTime) return { allDay: true, start: booking.startDate, end: addDays(endDate, 1) };
  return {
    allDay: false,
    start: `${booking.startDate}T${booking.startTime}`,
    end: booking.endTime !== '24:00' ? `${endDate}T${booking.endTime}` : `${addDays(endDate, 1)}T00:00`,
  };
}

/** "HH:00:00" for FullCalendar's slotMinTime / slotMaxTime. */
export const slotTime = (hour: number) => `${String(hour).padStart(2, '0')}:00:00`;

/**
 * The hours the week is drawn with (their rows fill the screen; the board scrolls only when the
 * screen has no room for them): 07:00 to 19:00, widened to the earliest start (down to its whole
 * hour) and the latest end (up to its whole hour) of the week's bookings, the pending requests
 * included. A booking across days counts on each day by its piece there (a middle day is
 * 00:00-24:00). Bookings without hours (the "כל היום" row) and the parts outside the week (from
 * `sunday`, 7 days) do not count.
 */
export function weekHours(bookings: Timed[], sunday: string) {
  let from = DAY_FROM;
  let to = DAY_TO;
  const minutes = (time: string) => Number(time.slice(11, 13)) * 60 + Number(time.slice(14, 16));
  for (const booking of bookings) {
    const span = bookingSpan(booking);
    if (span.allDay) continue;
    for (let day = 0; day < 7; day += 1) {
      const dayStart = `${addDays(sunday, day)}T00:00`;
      const dayEnd = `${addDays(sunday, day + 1)}T00:00`;
      const pieceFrom = span.start > dayStart ? span.start : dayStart;
      const pieceTo = span.end < dayEnd ? span.end : dayEnd;
      // Nothing on this day (ending right at its midnight is nothing too); a booking of no length is its start.
      if (pieceFrom > pieceTo || pieceFrom >= dayEnd || (pieceFrom === pieceTo && span.start !== span.end)) continue;
      const startHour = Math.floor(minutes(pieceFrom) / 60);
      const endHour = pieceTo === dayEnd ? 24 : Math.max(Math.ceil(minutes(pieceTo) / 60), startHour + 1);
      from = Math.min(from, startHour);
      to = Math.max(to, endHour);
    }
  }
  return { from, to };
}

/** The hours on a booking's box: "10:00–12:00"; "" without them. */
export const hoursText = (booking: Timed) => (booking.startTime && booking.endTime ? `${booking.startTime}–${booking.endTime}` : '');

/**
 * The time on a booking's box: its hours ("10:00–12:00"); across days the first and last day with
 * their times ("15/11 09:00 – 16/11 13:00"), on each day's piece of it; "" without hours.
 */
export function boxWhen(booking: Timed) {
  const endDate = booking.endDate || booking.startDate;
  if (booking.startDate === endDate || !booking.startTime || !booking.endTime) return hoursText(booking);
  return `${dayDate(booking.startDate)} ${booking.startTime}${RANGE_DASH}${dayDate(endDate)} ${booking.endTime}`;
}

/** Whether any of the week's bookings goes to the "כל היום" row (without one, the row is hidden). */
export const hasAllDay = (bookings: Timed[]) => bookings.some((booking) => bookingSpan(booking).allDay);

/**
 * When a booking is, on its hover card: "יום ב׳, 09/11/2026 · 10:00–12:00"; across days
 * "יום ב׳, 09/11/2026 10:00 – יום ד׳, 11/11/2026 09:00"; without hours only the day(s).
 */
export function hoverWhen(booking: Timed) {
  const endDate = booking.endDate || booking.startDate;
  if (booking.startDate === endDate) {
    const hours = hoursText(booking);
    return hours ? `${showWeekdayDate(booking.startDate)} · ${hours}` : showWeekdayDate(booking.startDate);
  }
  const start = [showWeekdayDate(booking.startDate), booking.startTime].filter(Boolean).join(' ');
  const end = [showWeekdayDate(endDate), booking.endTime].filter(Boolean).join(' ');
  return `${start}${RANGE_DASH}${end}`;
}

/** The day's name in a column's head: "יום א׳" ... "יום ו׳", and "שבת". */
export function dayName(isoDate: string) {
  const [y, m, d] = isoDate.split('-').map(Number);
  const weekday = new Date(Date.UTC(y, m - 1, d)).getUTCDay();
  return weekday === 6 ? 'שבת' : `יום ${'אבגדהו'[weekday]}׳`;
}

/** The date in a column's head: "09/11". */
export const dayDate = (isoDate: string) => showDate(isoDate).slice(0, 5);

/** The week under the title: its number (as the month view numbers its rows) and its first and last day. */
export function weekLine(sunday: string) {
  return { number: weekNumberOfRow(sunday), range: `${showDate(sunday)}${RANGE_DASH}${showDate(addDays(sunday, 6))}` };
}

/**
 * The day the view opens on: today when the month shared with the other views is today's month
 * (so the week of today), else the 1st of that month.
 */
export const openingDate = (month: string, today: string) => (month === today.slice(0, 7) ? today : `${month}-01`);

/**
 * The month shared with the other views (YYYY-MM) once a week (its Sunday) is on screen. A week
 * may cross two months; then: it keeps the month set now if one of its days is in it (so opening
 * on the week of 30.11 from December stays December); otherwise the week of today takes today's
 * month, and any other week the month of its Thursday. So the month never moves back by itself.
 */
export function weekMonth(sunday: string, month: string, today: string) {
  const saturday = addDays(sunday, 6);
  if (sunday.slice(0, 7) === month || saturday.slice(0, 7) === month) return month;
  if (today >= sunday && today <= saturday) return today.slice(0, 7);
  return addDays(sunday, 4).slice(0, 7);
}

/** What may be printed (SharePoint version): the month view and the list - not the yearly graph, nor "לוח מיקומים". */
export const isPrintableView = (view: View) => view === 'month' || view === 'list';

/**
 * The view to start on from the address bar (?view=): the server version has no list and no
 * "לוח מיקומים", so it opens on the month instead.
 */
export const startView = (view: View, fileOnly: boolean): View => (fileOnly || (view !== 'list' && view !== 'places') ? view : 'month');

/**
 * Whether "לוח מיקומים" is to be left for the month: once the look at who is logged in has
 * answered and the lists are loaded, for anyone with no place of theirs to see (logged out too).
 */
export const leavePlaces = (view: View, placesAllowed: boolean, userChecked: boolean, loaded: boolean) =>
  view === 'places' && !placesAllowed && userChecked && loaded;
