// The lists kept on screen when reading them fails, e.g. SharePoint briefly not answering: the
// requests (the "בקשות" button and its count) and the recent changes (the "שינויים אחרונים" count).
// The last list read stays, rather than dropping to none. It is kept only for what it was read for
// (the user, and for the changes also the internal-events choice); anything else gets an empty list.
export function afterFailedRead<T>(previous: T[], readFor: string | null, key: string): T[] {
  return readFor === key ? previous : [];
}

/** What a list of changes was read for: the logged-in user (none for a visitor) and the internal-events choice. */
export const readKey = (userId: string | null, internal: boolean) => `${userId ?? ''}|${internal ? 1 : 0}`;
