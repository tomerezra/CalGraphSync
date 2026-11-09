// Whom a change is listed under in the "by user" filter of the recent-changes list.
import type { Change } from './types';

/**
 * The user a change is filtered by, with their full name: for a change made by approving a request,
 * the editor who asked (the user's decision, 22.10) - not the administrator who approved it.
 */
export function filterPerson(change: Change): { username: string; name: string } {
  if (change.approvedFor) return { username: change.approvedFor, name: change.approvedForName || change.approvedFor };
  return { username: change.user, name: change.userName || change.user };
}

/** Everyone the changes are listed under, by username, sorted by full name. */
export function filterPeople(changes: Change[]): [string, string][] {
  const names = new Map(changes.map((change) => {
    const person = filterPerson(change);
    return [person.username, person.name] as [string, string];
  }));
  return [...names].sort((a, b) => a[1].localeCompare(b[1], 'he'));
}

/**
 * The "by user" filter after the list's range changed: kept while that user still has changes in
 * the new range, cleared otherwise (so a choice with no option left never hides every change).
 */
export function keptPerson(username: string, changes: Change[]): string {
  return username && changes.some((change) => filterPerson(change).username === username) ? username : '';
}
