// The search across all dates (the panel under the search box): which rows it lists. Pure logic
// only, so that it can be tested; the panel itself is SearchResults.tsx. The events come from the
// site with the filters on screen (the search text included, title and description only).
import { showDateRange } from './dates.ts';
import { HOLIDAYS, type CalendarEvent, type Layer, type Unit } from './types.ts';
import { ownerLabel } from './orphans.ts';

/** The panel searches from this many characters typed (spaces at the ends not counted). */
export const SEARCH_MIN = 2;
/** At most this many rows; the rest are only counted. */
export const SEARCH_LIMIT = 100;

export interface SearchRow {
  event: CalendarEvent;
  /** "10/11/2026", or "10/11/2026 – 12/11/2026" for several days. */
  dates: string;
  /** The event's unit, or its layer ("מסגרת שנמחקה"/"שכבה שנמחקה" when it is gone). */
  owner: string;
  color: string;
  swatch: 'unit' | 'layer' | 'holiday';
  /** Ended before today. */
  past: boolean;
}

export interface SearchRows {
  rows: SearchRow[];
  /** All the events found, the rows left out too. */
  total: number;
  /** How many were left out beyond the limit (before and after the rows). */
  more: number;
  /** The first row that has not ended before today (-1 if there is none). */
  fromToday: number;
}

/** Whether the typed text is long enough to search across all dates. */
export const searchable = (text: string) => text.trim().length >= SEARCH_MIN;

/**
 * The rows of the panel: by start date (then start time and title), at most `limit`, around today -
 * up to half of them before the first event from today and the rest from it on; when one side has
 * fewer, the other side fills the rows. An event of several days counts as from today while it has
 * not ended.
 */
export function searchRows(
  events: CalendarEvent[],
  today: string,
  lookups: { units: Map<string, Unit>; layers: Map<string, Layer> },
  limit = SEARCH_LIMIT,
): SearchRows {
  const sorted = [...events].sort(
    (a, b) =>
      a.startDate.localeCompare(b.startDate) ||
      (a.startTime || '').localeCompare(b.startTime || '') ||
      a.title.localeCompare(b.title, 'he'),
  );
  // The first event from today (or the end, when every event is past).
  const firstIndex = sorted.findIndex((event) => event.endDate >= today);
  const first = firstIndex === -1 ? sorted.length : firstIndex;
  const after = Math.min(sorted.length - first, limit - Math.min(first, Math.floor(limit / 2)));
  const before = Math.min(first, limit - after);
  const rows = sorted.slice(first - before, first + after).map((event): SearchRow => {
    const layer = event.layerId ? lookups.layers.get(event.layerId) : undefined;
    const owner = layer
      ? { owner: layer.name, color: layer.color, swatch: layer.kind === HOLIDAYS ? ('holiday' as const) : ('layer' as const) }
      : { owner: ownerLabel(event, lookups.units, lookups.layers, true), color: lookups.units.get(event.unitId)?.color ?? '', swatch: 'unit' as const };
    return { event, dates: showDateRange(event.startDate, event.endDate), ...owner, past: event.endDate < today };
  });
  return {
    rows,
    total: sorted.length,
    // Left out on both sides.
    more: sorted.length - rows.length,
    fromToday: rows.findIndex((row) => !row.past),
  };
}

