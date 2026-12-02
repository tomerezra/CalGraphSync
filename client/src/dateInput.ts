// Typed dates and times (our own fields instead of Chrome's date and time boxes, 2.11), so the format
// does not depend on the computer's language. Pure functions only; the fields are in DateField.tsx.
// Stored values are unchanged: a date is YYYY-MM-DD and a time HH:MM (24-hour), or '' for none.
import { addDays, isoOfParts, monthBounds, shiftMonth } from './dates.ts';

export const DATE_ERROR = 'תאריך לא תקין, למשל 02/11/2026';
export const TIME_ERROR = 'שעה לא תקינה, למשל 09:30';
export const END_BEFORE_START = 'שעת הסיום לפני שעת ההתחלה';

/** A typed value read: the stored form (possibly '' for an empty field), or the error to show. */
export type Read = { value: string; error?: undefined } | { value?: undefined; error: string };

const daysInMonth = (year: number, month: number) => new Date(Date.UTC(year, month, 0)).getUTCDate();

/**
 * Reads a typed date: day/month[/year] with a slash, dot or dash. Without a year it is the current
 * year (of `today`, YYYY-MM-DD) always; a 2-digit year is 20yy; a 4-digit year must be 2000-2099.
 * Digits only ("021126") and impossible dates ("31/02/2026") are errors. Empty is '' - or an error
 * when the field is `required`.
 */
export function parseDateInput(text: string, today: string, required = false): Read {
  const typed = text.trim();
  if (!typed) return required ? { error: DATE_ERROR } : { value: '' };
  const match = /^(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2}|\d{4}))?$/.exec(typed);
  if (!match) return { error: DATE_ERROR };
  const day = Number(match[1]);
  const month = Number(match[2]);
  const year = match[3] === undefined ? Number(today.slice(0, 4)) : match[3].length === 2 ? 2000 + Number(match[3]) : Number(match[3]);
  if (year < 2000 || year > 2099) return { error: DATE_ERROR };
  if (month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month)) return { error: DATE_ERROR };
  return { value: isoOfParts(year, month, day) };
}

/**
 * Reads a typed time (24-hour): 1-2 digits are hours ("9" -> 09:00); 3-4 digits are H:MM / HH:MM
 * ("930" -> 09:30, "2130" -> 21:30); with a colon, one minute digit is tens ("9:3" -> 09:30).
 * Empty is '' (no hours).
 */
export function parseTimeInput(text: string): Read {
  const typed = text.trim();
  if (!typed) return { value: '' };
  let hours: number;
  let minutes: number;
  const colon = /^(\d{1,2}):(\d{1,2})$/.exec(typed);
  if (colon) {
    hours = Number(colon[1]);
    minutes = Number(colon[2].padEnd(2, '0'));
  } else if (/^\d{1,2}$/.test(typed)) {
    hours = Number(typed);
    minutes = 0;
  } else if (/^\d{3,4}$/.test(typed)) {
    hours = Number(typed.slice(0, -2));
    minutes = Number(typed.slice(-2));
  } else {
    return { error: TIME_ERROR };
  }
  if (hours > 23 || minutes > 59) return { error: TIME_ERROR };
  return { value: `${String(hours).padStart(2, '0')}:${String(minutes).padStart(2, '0')}` };
}

/** A one-day event whose end time is before its start time (allowed over several days; equal is fine). */
export function endsBeforeStart(event: { startDate: string; endDate: string; startTime: string; endTime: string }) {
  return event.startDate === event.endDate && !!event.startTime && !!event.endTime && event.endTime < event.startTime;
}

/**
 * A time error the user must see: a red start or end time, or a one-day event ending before it
 * starts. The event form's "פרטים נוספים" section (where the times are) opens by itself on one.
 */
export function hasTimeProblem(
  invalid: Record<string, boolean>,
  event: { startDate: string; endDate: string; startTime: string; endTime: string },
) {
  return !!invalid.startTime || !!invalid.endTime || endsBeforeStart(event);
}

// --- The small calendar picker -------------------------------------------------------------------

/** The weeks of a month (YYYY-MM), Sunday first; days outside the month are null. */
export function pickerWeeks(month: string): (string | null)[][] {
  const { first, last } = monthBounds(month);
  const [y, m, d] = first.split('-').map(Number);
  const lead = new Date(Date.UTC(y, m - 1, d)).getUTCDay();
  const cells: (string | null)[] = Array(lead).fill(null);
  for (let day = first; day <= last; day = addDays(day, 1)) cells.push(day);
  while (cells.length % 7) cells.push(null);
  const weeks: (string | null)[][] = [];
  for (let i = 0; i < cells.length; i += 7) weeks.push(cells.slice(i, i + 7));
  return weeks;
}

/** The same day a number of months away, or the month's last day when it is shorter (31/01 -> 28/02). */
export function shiftDayByMonths(isoDate: string, by: number) {
  const month = shiftMonth(isoDate.slice(0, 7), by);
  const [y, m] = month.split('-').map(Number);
  return isoOfParts(y, m, Math.min(Number(isoDate.slice(8, 10)), daysInMonth(y, m)));
}

/**
 * Where a key moves the marked day of the picker, or null for any other key. The page is right to
 * left (Sunday on the right), so the left arrow is the next day and the right arrow the day before;
 * up and down are a week, PageUp/PageDown a month.
 */
export function pickerMove(isoDate: string, key: string): string | null {
  switch (key) {
    case 'ArrowLeft': return addDays(isoDate, 1);
    case 'ArrowRight': return addDays(isoDate, -1);
    case 'ArrowUp': return addDays(isoDate, -7);
    case 'ArrowDown': return addDays(isoDate, 7);
    case 'PageUp': return shiftDayByMonths(isoDate, -1);
    case 'PageDown': return shiftDayByMonths(isoDate, 1);
    default: return null;
  }
}

/** The room kept between the picker and the window's edges (px). */
export const PICKER_MARGIN = 8;

/**
 * Where a picker drawn over the window (position: fixed, inside a window whose body scrolls and
 * would cut it) goes: under its field's box, its right edge on the field's (right to left); upward,
 * over the field, when there is no room below in the window but there is above; never past the
 * window's edges. `field`: the field's box on screen; `size`: the picker's; `view`: the window's.
 */
export function pickerPlace(
  field: { left: number; right: number; top: number; bottom: number },
  size: { width: number; height: number },
  view: { width: number; height: number },
): { top: number; left: number; up: boolean } {
  const below = field.bottom + 4;
  const above = field.top - 4 - size.height;
  const fitsBelow = below + size.height <= view.height - PICKER_MARGIN;
  const up = !fitsBelow && above >= PICKER_MARGIN;
  const top = fitsBelow ? below : up ? above : Math.max(PICKER_MARGIN, view.height - PICKER_MARGIN - size.height);
  let left = field.right - size.width;
  if (left < PICKER_MARGIN) left = field.left;
  left = Math.max(PICKER_MARGIN, Math.min(left, view.width - PICKER_MARGIN - size.width));
  return { top, left, up };
}
