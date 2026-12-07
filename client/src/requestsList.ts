// The lists kept on screen when reading them fails, e.g. SharePoint briefly not answering: the
// requests (the "בקשות" button and its count) and the recent changes (the "שינויים אחרונים" count).
// The last list read stays, rather than dropping to none. It is kept only for what it was read for
// (the user, and for the changes also the choice of other מסגרות' local and shared events); anything else gets an empty list.
import { audienceName } from './audience.ts';
import type { Unit } from './types.ts';

export function afterFailedRead<T>(previous: T[], readFor: string | null, key: string): T[] {
  return readFor === key ? previous : [];
}

/**
 * What a list of changes was read for: the logged-in user (none for a visitor) and the choice of
 * other מסגרות' local and shared events (the query of shownOthersParam; `true` is both).
 */
export const readKey = (userId: string | null, shown: boolean | string) =>
  `${userId ?? ''}|${typeof shown === 'string' ? shown : shown ? 'internal=1' : ''}`;

/** An event's details shown for a new or restored one, in this order (title, place and dates are in the request's header). */
const NEW_EVENT_DETAILS = ['categoryId', 'startTime', 'endTime', 'location', 'description', 'internal', 'links'];

const filled = (value: unknown) =>
  !(value === '' || value === undefined || value === null || value === false || (Array.isArray(value) && value.length === 0));

/**
 * Which of a request's fields the list of requests shows. A change: every field it changes. A new
 * unit: its fields but the name (already the title), order and icon. A new or restored event: none
 * for a blocked-dates or twin request; for an "אישור" request (SharePoint version), its main
 * details that are filled in, so whoever approves sees what they approve. A deletion: none.
 *
 * `levels` (SharePoint version): `internal` and the parent level are one field, "למי מוצג", shown under
 * the key 'audience' (see audience.ts) - for a new event of a מסגרת sent for approval, always.
 */
export function shownChanges(request: { subject: string; action: string; changes: Record<string, unknown> }, levels = false): string[] {
  if (request.action === 'מחיקה') return [];
  if (request.subject !== 'מסגרת') return eventChanges(request, levels);
  return Object.keys(request.changes).filter((key) => !(request.action === 'הוספה' && ['name', 'order', 'icon'].includes(key)));
}

const LEVEL_KEYS = ['internal', 'audience'];

/** shownChanges for an event: a place of the list (`locationId`, SharePoint version) is shown by its name ("מיקום"), never by its id. */
function eventChanges(request: { subject: string; action: string; changes: Record<string, unknown> }, levels: boolean) {
  const keys = eventKeys(request, levels).filter((key) => key !== 'locationId');
  if (!levels) return keys;
  const first = keys.findIndex((key) => LEVEL_KEYS.includes(key));
  return keys.filter((key, index) => index === first || !LEVEL_KEYS.includes(key)).map((key) => (LEVEL_KEYS.includes(key) ? 'audience' : key));
}

function eventKeys(request: { subject: string; action: string; changes: Record<string, unknown> }, levels: boolean): string[] {
  if (['הוספה', 'שחזור'].includes(request.action)) {
    if (request.subject !== 'אישור') return ['חסימה', 'כפילות'].includes(request.subject) ? [] : Object.keys(request.changes);
    // "למי מוצג" of a מסגרת's event, whatever it is (a layer's event is everyone's).
    return NEW_EVENT_DETAILS.filter((key) => (levels && key === 'internal' ? !request.changes.layerId : filled(request.changes[key])));
  }
  return Object.keys(request.changes);
}

/**
 * "למי מוצג" on one side of a request (SharePoint version): מקומי / משותף / ציבורי (כולם) / ציבורי – בכירים, by
 * the current tree (see termOf). A request keeps only what changed: what is not there was neither internal nor parent-level
 * (one of the two would have changed with it), and the unit is the request's unless it changed.
 */
export function requestLevel(
  request: { unitId: string; layerId?: string; changes: Record<string, unknown>; before: Record<string, unknown> },
  side: 'before' | 'after',
  units: Map<string, Unit> | Unit[],
) {
  const values = side === 'before' ? request.before : request.changes;
  const unitId = String(values.unitId ?? request.unitId ?? '');
  const layerId = String(values.layerId ?? request.layerId ?? '');
  const audience = values.audience === 'parent' || values.audience === 'seniors' ? values.audience : '';
  return audienceName({ internal: values.internal === true, audience, unitId, layerId }, units);
}
