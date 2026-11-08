// The lines of "היסטוריה" in an event's details window (SharePoint version), from the event's
// change log entries as the route /api/events/:id/history gives them (newest first).
import { israelParts, showDateRange } from './dates.ts';
import type { Change } from './types.ts';

/** Field names as change log entries saved before CHANGE_LABELS (rules.ts) have them, and as shown now. */
const OLD_LABELS: Record<string, string> = { 'מזהה מסגרת': 'מסגרת', 'מזהה שכבה': 'שכבה' };

/** The changed fields of a change log entry ("שונו: ..."), old entries' names shown as new ones say them. */
export const changedLabels = (changed: string[] | undefined) => (changed ?? []).map((label) => OLD_LABELS[label] ?? label);

/** How long the history goes back - the time the change log is kept (KEPT_CHANGES_MS). */
export const HISTORY_DAYS = 90;

const pad = (n: number) => String(n).padStart(2, '0');

/** "12/11 14:30" in Israel time; "12/11/2025 14:30" when not in the year of `now`. */
export function historyStamp(time: string, now: Date | number = Date.now()) {
  const p = israelParts(time);
  const year = p.year === israelParts(now).year ? '' : `/${p.year}`;
  return `${pad(p.day)}/${pad(p.month)}${year} ${pad(p.hour)}:${pad(p.minute)}`;
}

/**
 * "12/11 14:30 – דנה כהן – עדכון – שונו: מיקום, שעה": when, who (for an approved request, as in
 * recent changes: "(אישור בקשה של ...)"), the action, and the fields changed.
 */
export function historyLine(change: Change, now: Date | number = Date.now()) {
  const who = `${change.userName || change.user}${change.approvedFor ? ` (אישור בקשה של ${change.approvedForName || change.approvedFor})` : ''}`;
  const parts = [historyStamp(change.time, now), who, change.action];
  if (change.changed?.length) parts.push(`שונו: ${changedLabels(change.changed).join(', ')}`);
  return parts.join(' – ');
}

/**
 * "התאריך הקודם: 10/11/2026 – 12/11/2026" when the change moved the event, else "" - worded as in
 * recent changes, on a line of its own under historyLine, since a date range has the same dash as
 * the parts of that line.
 */
export function historyMoved(change: Change) {
  const before = change.previousDates;
  return before?.startDate ? `התאריך הקודם: ${showDateRange(before.startDate, before.endDate)}` : '';
}
