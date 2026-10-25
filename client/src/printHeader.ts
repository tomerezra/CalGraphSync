// The words at the top of a printed page that say what is shown (SharePoint version), so that
// whoever holds the paper knows which filters were on.
import type { Filters } from './filters.ts';

export interface FilterNames {
  units: Map<string, { name: string }>;
  categories: Map<string, { name: string }>;
  layers: Map<string, { name: string }>;
}

const named = (map: Map<string, { name: string }>, ids: string[]) => ids.map((id) => map.get(id)?.name ?? id).join(', ');

/** One phrase per active filter, in the order of the filter bar; empty when nothing is filtered. */
export function describeFilters(filters: Filters, names: FilterNames): string[] {
  const phrases: string[] = [];
  if (filters.q) phrases.push(`חיפוש: "${filters.q}"`);
  if (filters.units.length) phrases.push(`מסגרות: ${named(names.units, filters.units)}`);
  if (filters.hideUnits.length) phrases.push(`מסגרות מוסתרות: ${named(names.units, filters.hideUnits)}`);
  if ((filters.units.length || filters.hideUnits.length) && filters.unitsExact) phrases.push('בלי המסגרות שמתחת');
  if (filters.layers.length) phrases.push(`שכבות: ${named(names.layers, filters.layers)}`);
  if (filters.hideLayers.length) phrases.push(`שכבות מוסתרות: ${named(names.layers, filters.hideLayers)}`);
  if (filters.categories.length) phrases.push(`קטגוריות: ${named(names.categories, filters.categories)}`);
  if (filters.hideCategories.length) phrases.push(`קטגוריות מוסתרות: ${named(names.categories, filters.hideCategories)}`);
  if (filters.statuses.length) phrases.push(`סטטוסים: ${filters.statuses.join(', ')}`);
  if (filters.hideStatuses.length) phrases.push(`סטטוסים מוסתרים: ${filters.hideStatuses.join(', ')}`);
  if (filters.internal) phrases.push('כולל מופעים פנימיים');
  return phrases;
}

/** "סינון: ..." as printed. */
export function filterLine(filters: Filters, names: FilterNames) {
  const phrases = describeFilters(filters, names);
  return phrases.length ? phrases.join(' · ') : 'ללא - כל המופעים';
}

const pad = (n: number) => String(n).padStart(2, '0');

/** "22.10.2026, 14:05" - when the page was printed, by this computer's clock. */
export function printedAt(date: Date) {
  return `${date.getDate()}.${date.getMonth() + 1}.${date.getFullYear()}, ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

/**
 * How many events a day of the month view shows before "+N נוספים": on screen as many as fit in the
 * day (`true`: the weeks have a fixed height and never grow), all of them on paper.
 */
export const dayMaxEventsFor = (printing: boolean): boolean => !printing;
