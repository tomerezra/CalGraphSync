// The change log as shown: "recent changes", one event's history, and the names of who made each change.
import { type CalendarEvent, type Change } from '../types.ts';
import { type Data } from './database.ts';
import { KEPT_CHANGES_MS } from './dataModel.ts';
import { type Context } from './context.ts';
import { internalShownTest } from './filters.ts';
import type { ShownOthers } from '../audience.ts';

/** At most this many entries are listed (the newest), so that a very busy season cannot slow the window down. */
const LISTED_CHANGES = 5000;

/** How change log entries of approved requests were written before the approver and who asked were kept apart. */
const COMBINED_APPROVAL = /^(.+?) \(אישור בקשה של (.+)\)$/;

/**
 * A change log entry with the approver as its user: entries written before the two were kept apart
 * said "approver (אישור בקשה של asker)" in `user`, and are read as if written now.
 */
export function splitApproval(change: Change): Change {
  if (change.approvedFor) return change;
  const combined = change.user.match(COMBINED_APPROVAL);
  return combined ? { ...change, user: combined[1], userName: '', approvedFor: combined[2], approvedForName: '' } : change;
}

/**
 * Who a username belongs to, by full name, for showing: the user's current full name; for a user
 * since deleted, the name kept with their latest change log entry; failing both, the username.
 */
export function namesOf(data: Data): (username: string) => string {
  const current = new Map(data.users.map((user) => [user.username, user.fullName]));
  const logged = new Map<string, string>();
  // Oldest first: the latest name kept wins.
  for (const change of data.changes) if (change.userName) logged.set(change.user, change.userName);
  return (username) => current.get(username) || logged.get(username) || username;
}

/** A change log entry as shown: full names, and whether its event is still there. */
function shown(change: Change, nameOf: (username: string) => string, events: Map<string, CalendarEvent>) {
  return {
    ...change,
    // Entries from before the full name was kept show today's name, if the user is still there.
    userName: change.userName || nameOf(change.user),
    ...(change.approvedFor ? { approvedForName: change.approvedForName || nameOf(change.approvedFor) } : {}),
    exists: events.has(change.eventId),
  };
}

/**
 * Recent changes, newest first: every entry still kept (KEPT_CHANGES_MS - the log is trimmed only when
 * a file is saved, so older entries still in a file are left out). The window picks how far back to
 * show, and the button counts the last week only (see recentRange.ts).
 */
export async function recentChanges(ctx: Context, show: ShownOthers) {
  const data = await ctx.data();
  const since = new Date(Date.now() - KEPT_CHANGES_MS).toISOString();
  const events = new Map(data.events.map((event) => [event.id, event]));
  const user = ctx.currentUser(data);
  const nameOf = namesOf(data);
  const shownTo = internalShownTest(user, data.units, show);
  return data.changes
    .filter((change) => change.time >= since)
    .map(splitApproval)
    // A local or shared event's changes are shown as the event is (see internalShownTest).
    .filter((change) => shownTo(events.get(change.eventId) ?? change))
    .map((change) => shown(change, nameOf, events))
    .reverse()
    .slice(0, LISTED_CHANGES);
}

/**
 * One event's history, for its details window: every change log entry of the event (a deleted and
 * restored event keeps its id, so both show) from the last KEPT_CHANGES_MS, newest first. The log is
 * trimmed to that time only when a file is saved, so older entries still in a file are left out here.
 * Shown to whoever sees the event, by the same rule as recent changes (see internalShownTest).
 */
export async function eventHistory(ctx: Context, eventId: string, show: ShownOthers) {
  const data = await ctx.data();
  const since = new Date(Date.now() - KEPT_CHANGES_MS).toISOString();
  const events = new Map(data.events.map((event) => [event.id, event]));
  const user = ctx.currentUser(data);
  const nameOf = namesOf(data);
  const shownTo = internalShownTest(user, data.units, show);
  return data.changes
    .filter((change) => change.eventId === eventId && change.time >= since)
    .map(splitApproval)
    .filter((change) => shownTo(events.get(change.eventId) ?? change))
    .map((change) => shown(change, nameOf, events))
    .reverse();
}
