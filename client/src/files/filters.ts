// Which events are in view: the filters of the calendar, the graph and the search. (The Excel
// export of the SharePoint version takes chosen dates and מסגרות instead, see transfer.ts.)
import { type CalendarEvent, HOLIDAYS, type Unit } from '../types.ts';
import { type Data, type StoredUser } from './database.ts';
import { withDescendants } from './rules.ts';
import { audienceShown, type ShownOthers, shownOthersOf } from '../audience.ts';

const list = (value: string | null) => (value ? value.split(',').filter(Boolean) : []);

/**
 * Whether a "מקומי" or "משותף" event is in view: for the users of the מסגרת it is shown to and the
 * units beneath it, or for anyone who chose to see that kind (`show`: the two filter boxes, see
 * shownOthersOf; `true` for both). Not a secret - only hidden unless asked for (see audienceShown).
 */
export function internalShown(
  event: { internal?: boolean; audience?: 'parent' | ''; unitId: string; layerId?: string }, user: StoredUser | null, units: Unit[],
  show: boolean | ShownOthers,
) {
  return audienceShown(event, user?.unitId || undefined, units, show);
}

/** The events that pass the filters of a query string - the same filters as the hosted version. */
export function filterEvents(data: Data, query: URLSearchParams, user: StoredUser | null = null): CalendarEvent[] {
  const from = query.get('from');
  const to = query.get('to');
  const units = list(query.get('units'));
  const categories = list(query.get('categories'));
  const statuses = list(query.get('statuses'));
  const layers = list(query.get('layers'));
  // What was unticked in the filters: hidden, whatever else is chosen.
  const hideCategories = list(query.get('hideCategories'));
  const hideStatuses = list(query.get('hideStatuses'));
  const hideLayers = list(query.get('hideLayers'));
  const holidayLayers = new Set(data.layers.filter((layer) => layer.kind === HOLIDAYS).map((layer) => layer.id));
  // With exact=1 only the chosen units themselves, without the units beneath them.
  const unitSet = !units.length ? null : query.get('exact') === '1' ? new Set(units) : withDescendants(data.units, units);
  // A hidden unit hides what is beneath it too (units added later too), unless an old link says
  // exact; `hideOwn` hides only those units' own events (the "(עצמה)" rows, see unitFilter.ts).
  const hideUnits = list(query.get('hideUnits'));
  const hiddenUnits = query.get('exact') === '1' ? new Set(hideUnits) : withDescendants(data.units, hideUnits);
  for (const id of list(query.get('hideOwn'))) hiddenUnits.add(id);
  const needle = query.get('q')?.toLowerCase() ?? null;
  const graphOnly = query.get('graph') === '1';
  // Only the events that block units - asked for regardless of the other filters.
  const blockingOnly = query.get('blocking') === '1';
  // Other מסגרות' local and shared events: `local=1`, `shared=1`, or both by `internal=1`.
  const shown = shownOthersOf(query);

  return data.events.filter((event) => {
    if (from && event.endDate < from) return false;
    if (to && event.startDate > to) return false;
    // The units filter is about the organisation's events, the layers filter about the layers'.
    if (event.layerId) {
      if (layers.length && !layers.includes(event.layerId)) return false;
      if (hideLayers.includes(event.layerId)) return false;
    } else if ((unitSet && !unitSet.has(event.unitId)) || hiddenUnits.has(event.unitId)) {
      return false;
    }
    // A holiday has no category or status, and is always in the graph (as a shaded day).
    const holiday = holidayLayers.has(event.layerId);
    if (!holiday && categories.length && !categories.includes(event.categoryId)) return false;
    if (!holiday && statuses.length && !statuses.includes(event.status)) return false;
    if (!holiday && (hideCategories.includes(event.categoryId) || hideStatuses.includes(event.status))) return false;
    if (graphOnly && !holiday && !event.showInGraph) return false;
    if (blockingOnly && !event.blockedUnits) return false;
    // A block holds whoever sees it; otherwise a local or shared event is shown to its own units.
    if (!blockingOnly && !internalShown(event, user, data.units, shown)) return false;
    if (needle && !`${event.title}\n${event.description}`.toLowerCase().includes(needle)) return false;
    return true;
  });
}
