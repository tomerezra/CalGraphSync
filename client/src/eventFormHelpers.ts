// The event form's helpers (EventForm.tsx): the fields an event is edited by, when "פרטים נוספים"
// opens up front, why a change needs approval in words, and the categories an event may have.
import { FILE_ONLY } from './api';
import { categoryChoices } from './categoryScope';
import { message as errorMessage } from './helpers';
import { linksOf } from './links';
import { listedLocation } from './locationRules';
import type { Category, EventDraft, EventFields, Location, Status, Unit } from './types';

export const message = (error: unknown) => errorMessage(error, 'השמירה נכשלה');

// The "פרטים נוספים" section opens up front when there is something in it to see.
export const hasDetailsOf = (event: EventFields, statuses: Status[]) =>
  !!(event.startTime || event.location || event.locationId || event.description) || event.status !== statuses[0]?.name || linksOf(event).length > 0;

export function fieldsOf(event: EventFields): EventFields {
  const {
    title, startDate, endDate, startTime, endTime,
    unitId, layerId, categoryId, location, description, status, showInGraph, blockedUnits, locked, internal,
  } = event;
  return {
    title, startDate, endDate, startTime, endTime,
    unitId, layerId: layerId ?? '', categoryId, location, description, status, showInGraph, blockedUnits, locked: locked === true,
    internal: internal === true,
    // SharePoint version only: the server version's list of fields has no links nor places of the
    // list (server version gaps). "" for a place typed in.
    // SharePoint version: the parent level of "למי מוצג", or "ציבורי – בכירים" ("" for none; see audience.ts).
    ...(FILE_ONLY
      ? {
          links: linksOf(event).map((link) => ({ ...link })), locationId: event.locationId ?? '', audience: internal !== true && (event.audience === 'parent' || (event.audience === 'seniors' && !layerId)) ? event.audience : '' as const,
          // "הצגה בתעסוקה": an administrator's mark (the site keeps it on anyone else's save).
          showInOccupancy: event.showInOccupancy === true,
        }
      : {}),
  };
}

export type Placed = Pick<EventFields, 'unitId' | 'layerId'> & { locationId?: string };

/**
 * Why the change needs approval, in words: the מסגרת that needs it (the one the event is in, or
 * goes to), and (SharePoint version) the place of the list it is (or goes) at.
 */
export function approvalNote(units: Unit[], locations: Location[], kinds: Set<string>, before: Placed | null, after: Placed) {
  const states = [before, after].filter((state): state is Placed => !!state);
  const parts: string[] = [];
  if (kinds.has('unit')) {
    const names = [...new Set(states
      .filter((state) => !state.layerId)
      .map((state) => units.find((unit) => unit.id === state.unitId && unit.needsApproval)?.name)
      .filter(Boolean))];
    parts.push(names.length === 1 ? `המסגרת ${names[0]} דורשת אישור לשינויים במופעים שלה.` : `המסגרות ${names.join(' ו')} דורשות אישור לשינויים במופעים שלהן.`);
  }
  if (kinds.has('location')) {
    const places = [...new Map(states.map((state) => listedLocation(locations, state)).filter((place) => !!place).map((place) => [place.id, place])).values()];
    const names = places.map((place) => place.name);
    // One place: named with the מסגרת that approves it (when it still exists).
    const owner = places.length === 1 ? units.find((unit) => unit.id === places[0].unitId)?.name : undefined;
    parts.push(places.length === 1
      ? `המיקום ${names[0]} דורש אישור של ${owner ? `המסגרת ${owner}` : 'המסגרת האחראית עליו'}.`
      : `המיקומים ${names.join(' ו')} דורשים אישור של המסגרות האחראיות עליהם.`);
  }
  return parts.join(' ');
}

/** The categories the event may have where it is now: all of them in the server version (a server version gap). */
export const categoriesOf = (fields: Pick<EventFields, 'unitId' | 'layerId'>, saved: EventDraft, categories: Category[], units: Unit[]) =>
  FILE_ONLY ? categoryChoices(fields, saved, categories, units) : categories;
