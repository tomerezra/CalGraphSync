// The requests list kept on screen (the "בקשות" button and its count) when reading the requests
// fails, e.g. SharePoint briefly not answering: the last list read stays, rather than dropping to
// none. It is kept only for the user it was read for; another user gets an empty list.
export function afterFailedRead<T>(previous: T[], readFor: string | null, userId: string): T[] {
  return readFor === userId ? previous : [];
}
