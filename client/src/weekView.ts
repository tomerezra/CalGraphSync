// The week inside the monthly calendar (SharePoint version): a "חודש | שבוע" switch beside the
// arrows and "היום" shows one week at the full height, every event of every day (no "+N"), the
// arrows moving by a week. Pure logic only, so that it can be tested; the drawing is in
// MonthCalendar.tsx, the address bar in filters.ts.
import { addDays, RANGE_DASH, showDate, toIsoDate, weekNumberOfRow } from './dates.ts';
import { openingDate } from './locationWeek.ts';

const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

/** The Sunday (YYYY-MM-DD) of the week (Sunday to Saturday) a day is in. */
export function sundayOf(isoDate: string) {
  const [y, m, d] = isoDate.split('-').map(Number);
  return addDays(isoDate, -new Date(Date.UTC(y, m - 1, d)).getUTCDay());
}

/** A real calendar day written YYYY-MM-DD (not "2026-02-31"). */
export function isIsoDate(text: string) {
  if (!ISO_DATE.test(text)) return false;
  const [y, m, d] = text.split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  return date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
}

/**
 * From the month to the week: the week of today when the month shown is today's month, else the
 * week of the month's 1st (the same day "לוח מיקומים" opens on, see openingDate).
 */
export const weekOfMonth = (month: string, today = toIsoDate(new Date())) => sundayOf(openingDate(month, today));

/** From the week back to the month: the month of the week's first day (its Sunday). */
export const monthOfWeek = (sunday: string) => sunday.slice(0, 7);

/** The title of a week: "שבוע 49", and its days "29/11/2026 – 05/12/2026" (written apart, smaller). */
export function weekTitle(sunday: string) {
  return { name: `שבוע ${weekNumberOfRow(sunday)}`, range: `${showDate(sunday)}${RANGE_DASH}${showDate(addDays(sunday, 6))}` };
}

/** The hours written on a bar in the week: "08:30–16:00", "08:30" with no end; '' with no hours. */
export function barHours(event: { startTime: string; endTime: string }) {
  if (!event.startTime) return '';
  return event.endTime ? `${event.startTime}–${event.endTime}` : event.startTime;
}

/** The first and last day (YYYY-MM-DD) of the week that starts on `sunday`. */
export const weekBounds = (sunday: string) => ({ first: sunday, last: addDays(sunday, 6) });

/**
 * A long training of a "first and last day only" category (drawnAsEdges) is loaded in both its
 * drawings, one of them hidden: the week view draws it as one bar across its days ('bar'), the month
 * as "תחילת …"/"סיום …" ('edges', with the training in the week column). Switching between them then
 * shows the right drawing at once, with the events already loaded (no wait for a new load).
 */
export type LongForm = 'bar' | 'edges';
export const longFormDisplay = (form: LongForm, inWeek: boolean) => ((form === 'bar') === inWeek ? 'block' : 'none');

/** On the switch: every loaded long training shows the drawing of the view switched to. */
export function showLongForm(
  events: { extendedProps: { longForm?: LongForm }; setProp: (name: string, value: string) => void }[],
  inWeek: boolean,
) {
  for (const event of events) {
    const form = event.extendedProps.longForm;
    if (form) event.setProp('display', longFormDisplay(form, inWeek));
  }
}
