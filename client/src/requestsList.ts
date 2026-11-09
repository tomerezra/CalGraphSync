// The lists kept on screen when reading them fails, e.g. SharePoint briefly not answering: the
// requests (the "בקשות" button and its count) and the recent changes (the "שינויים אחרונים" count).
// The last list read stays, rather than dropping to none. It is kept only for what it was read for
// (the user, and for the changes also the internal-events choice); anything else gets an empty list.
export function afterFailedRead<T>(previous: T[], readFor: string | null, key: string): T[] {
  return readFor === key ? previous : [];
}

/** What a list of changes was read for: the logged-in user (none for a visitor) and the internal-events choice. */
export const readKey = (userId: string | null, internal: boolean) => `${userId ?? ''}|${internal ? 1 : 0}`;

/** An event's details shown for a new or restored one, in this order (title, place and dates are in the request's header). */
const NEW_EVENT_DETAILS = ['categoryId', 'startTime', 'endTime', 'location', 'description', 'internal', 'links'];

const filled = (value: unknown) =>
  !(value === '' || value === undefined || value === null || value === false || (Array.isArray(value) && value.length === 0));

/**
 * Which of a request's fields the list of requests shows. A change: every field it changes. A new
 * unit: its fields but the name (already the title), order and icon. A new or restored event: none
 * for a blocked-dates or twin request; for an "אישור" request (SharePoint version), its main
 * details that are filled in, so whoever approves sees what they approve. A deletion: none.
 */
export function shownChanges(request: { subject: string; action: string; changes: Record<string, unknown> }): string[] {
  if (request.action === 'מחיקה') return [];
  if (request.subject !== 'מסגרת') return eventChanges(request);
  return Object.keys(request.changes).filter((key) => !(request.action === 'הוספה' && ['name', 'order', 'icon'].includes(key)));
}

/** shownChanges for an event: a place of the list (`locationId`, SharePoint version) is shown by its name ("מיקום"), never by its id. */
const eventChanges = (request: { subject: string; action: string; changes: Record<string, unknown> }) =>
  eventKeys(request).filter((key) => key !== 'locationId');

function eventKeys(request: { subject: string; action: string; changes: Record<string, unknown> }): string[] {
  if (['הוספה', 'שחזור'].includes(request.action)) {
    if (request.subject !== 'אישור') return ['חסימה', 'כפילות'].includes(request.subject) ? [] : Object.keys(request.changes);
    return NEW_EVENT_DETAILS.filter((key) => filled(request.changes[key]));
  }
  return Object.keys(request.changes);
}
