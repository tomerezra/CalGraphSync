// "לוח לפי מיקום" (SharePoint version): pure helpers of the week drawn by LocationView.tsx, kept
// apart so the tests can check them without a browser.
import { addDays, RANGE_DASH, showDate, showWeekdayDate, weekNumberOfRow } from './dates.ts';
import type { View } from './filters.ts';
import type { Booking } from './locationRules.ts';

/** Where the week opens (the hours before it are a scroll away). */
export const VISIBLE_FROM = '07:00';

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

/** What may be printed (SharePoint version): the month view and the list - not the yearly graph, nor "לוח לפי מיקום". */
export const isPrintableView = (view: View) => view === 'month' || view === 'list';

/**
 * The view to start on from the address bar (?view=): the server version has no list and no
 * "לוח לפי מיקום", so it opens on the month instead.
 */
export const startView = (view: View, fileOnly: boolean): View => (fileOnly || (view !== 'list' && view !== 'places') ? view : 'month');

/**
 * Whether "לוח לפי מיקום" is to be left for the month: once the look at who is logged in has
 * answered and the lists are loaded, for anyone with no place of theirs to see (logged out too).
 */
export const leavePlaces = (view: View, placesAllowed: boolean, userChecked: boolean, loaded: boolean) =>
  view === 'places' && !placesAllowed && userChecked && loaded;
