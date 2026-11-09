// "New since your last visit" in the recent-changes list (SharePoint version, logged-in users).
//
// Each browser remembers, per user (by id, so that renaming the user keeps it), the time of the
// newest change that user has seen - the change's own time, not this computer's clock. Opening the
// "שינויים אחרונים" list moves the marker on; changes after it, made by someone else, are new.
// Only the last week counts (at most 200 entries, internal events as the user may see them; see
// recentWeek in recentRange.ts), even when the window is set to look further back, so nothing older
// than that can count as new.
import type { Change } from './types';

const MARKER_KEY = 'calgraphsync-changes-seen-';

/** Whether a change is new for this user: made by someone else, after the marker (no marker: everything is). */
export function isNewChange(change: Change, marker: string | null, username: string) {
  return change.user !== username && (marker === null || change.time > marker);
}

/** How many of the changes are new for this user. */
export function countNewChanges(changes: Change[], marker: string | null, username: string) {
  return changes.filter((change) => isNewChange(change, marker, username)).length;
}

/** The marker after seeing these changes: the newest change's time, never going back. */
export function advancedMarker(changes: Change[], marker: string | null) {
  let newest = marker;
  for (const change of changes) if (newest === null || change.time > newest) newest = change.time;
  return newest;
}

/**
 * The marker as it counts: never later than this computer's clock, so that a change saved from a
 * computer whose clock is ahead cannot hide the changes made after it.
 */
export function effectiveMarker(stored: string | null, now = new Date().toISOString()) {
  return stored !== null && stored > now ? now : stored;
}

/**
 * What to store after the list was opened, or null for nothing: the newest change's time, no later
 * than this computer's clock, and never earlier than what is stored already (say, by another tab).
 */
export function markerToStore(changes: Change[], stored: string | null, now = new Date().toISOString()) {
  const next = effectiveMarker(advancedMarker(changes, stored), now);
  return next !== null && (stored === null || next > stored) ? next : null;
}

/** The marker this browser keeps for the user; null when there is none (or storage is blocked). */
export function readMarker(userId: string, storage: () => Pick<Storage, 'getItem'> = () => localStorage): string | null {
  try {
    return storage().getItem(MARKER_KEY + userId);
  } catch {
    return null;
  }
}

export function writeMarker(userId: string, marker: string, storage: () => Pick<Storage, 'setItem'> = () => localStorage) {
  try {
    storage().setItem(MARKER_KEY + userId, marker);
  } catch {
    // Storage blocked: everything of the last days simply counts as new again next time.
  }
}
