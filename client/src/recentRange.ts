// How far back the "שינויים אחרונים" window looks, and the week that the button and the calendar
// marks keep counting by.
//
// The SharePoint version reads every change log entry still kept (KEPT_CHANGES_MS, 90 days); the
// window shows the part of it chosen here (a week each time it opens). The count on the button,
// "new since your last visit" and the orange mark on events stay on the last RECENT_DAYS days.
// The server version is asked for the last week only, so it offers no choice (see
// docs/next-steps.md, server version gaps).
import { DAY_MS } from './dates.ts';
import type { Change } from './types';

/** How long a change counts as "recent" - on the button, for "חדש", and as a mark on the calendar. */
export const RECENT_DAYS = 7;

/** At most this many changes count on the button (as when the list itself held the last week only). */
export const RECENT_LIMIT = 200;

/** The ranges the window offers, in days; "יום" is the last 24 hours. */
export const CHANGE_RANGES = [
  { days: 1, label: 'יום' },
  { days: 3, label: '3 ימים' },
  { days: RECENT_DAYS, label: 'שבוע' },
  { days: 30, label: 'חודש' },
  { days: 90, label: '90 ימים' },
] as const;

/** The changes (newest first) of the last `days` days, counted back from `now`. */
export function changesWithin<T extends Pick<Change, 'time'>>(changes: T[], days: number, now = Date.now()) {
  const since = new Date(now - days * DAY_MS).toISOString();
  return changes.filter((change) => change.time >= since);
}

/** The changes (newest first) the button counts and the "last visit" marker moves by: the last week, at most RECENT_LIMIT. */
export function recentWeek<T extends Pick<Change, 'time'>>(changes: T[], now = Date.now()) {
  return changesWithin(changes, RECENT_DAYS, now).slice(0, RECENT_LIMIT);
}

/** The window's title for a range. */
export function rangeTitle(days: number) {
  return days === 1 ? 'שינויים ב-24 השעות האחרונות' : `שינויים ב-${days} הימים האחרונים`;
}
