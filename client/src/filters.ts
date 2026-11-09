import { toIsoDate } from './dates.ts';

/**
 * What is shown, never what is stored. Empty lists and strings mean "no restriction".
 * Everything is ticked to begin with, and the hide lists hold what was unticked. The chosen lists
 * (units, categories...) come only from links made before that, and are kept so those still work.
 */
export interface Filters {
  units: string[];
  hideUnits: string[];
  /** When false (the usual), choosing or hiding a unit takes everything beneath it along. */
  unitsExact: boolean;
  categories: string[];
  hideCategories: string[];
  statuses: string[];
  hideStatuses: string[];
  /** Layers (holidays, outside bodies) are chosen apart from the units. */
  layers: string[];
  hideLayers: string[];
  /** Internal events of other units too (one's own are always shown). */
  internal: boolean;
  q: string;
}

export const NO_FILTERS: Filters = {
  units: [], hideUnits: [], unitsExact: false, categories: [], hideCategories: [],
  statuses: [], hideStatuses: [], layers: [], hideLayers: [], internal: false, q: '',
};

/**
 * 'list' and 'places' ("לוח לפי מיקום") are in the SharePoint version only (see App); 'places'
 * only for whoever may see the bookings of a place (see viewableLocations).
 */
export type View = 'month' | 'year' | 'list' | 'places';
const VIEWS: readonly View[] = ['month', 'year', 'list', 'places'];
/** How much of the year the yearly graph shows. */
export type Zoom = 'year' | 'quarter' | 'month';

/** Everything about the current view that a shared link carries besides the filters. */
export interface ViewState {
  view: View;
  /** YYYY-MM: the month shown, or the month the yearly graph is anchored on. */
  month: string;
  zoom: Zoom;
}

const LIST_KEYS = ['units', 'hideUnits', 'categories', 'hideCategories', 'statuses', 'hideStatuses', 'layers', 'hideLayers'] as const;
const TEXT_KEYS = ['q'] as const;
const MONTH = /^\d{4}-\d{2}$/;

export function activeFilterCount(filters: Filters) {
  return (
    LIST_KEYS.filter((key) => filters[key].length > 0).length +
    TEXT_KEYS.filter((key) => filters[key] !== '').length +
    (filters.internal ? 1 : 0)
  );
}

/** The filters as query parameters, for the API and for the address bar alike. */
export function filterParams(filters: Filters) {
  const params = new URLSearchParams();
  for (const key of LIST_KEYS) if (filters[key].length) params.set(key, filters[key].join(','));
  for (const key of TEXT_KEYS) if (filters[key]) params.set(key, filters[key]);
  if ((filters.units.length || filters.hideUnits.length) && filters.unitsExact) params.set('exact', '1');
  if (filters.internal) params.set('internal', '1');
  return params;
}

export const currentMonth = () => toIsoDate(new Date()).slice(0, 7);

/** The view described by the address bar, so a copied link opens the same view. */
export function readUrl(): { filters: Filters } & ViewState {
  const params = new URLSearchParams(window.location.search);
  const filters = { ...NO_FILTERS };
  for (const key of LIST_KEYS) filters[key] = (params.get(key) ?? '').split(',').filter(Boolean);
  for (const key of TEXT_KEYS) filters[key] = params.get(key) ?? '';
  filters.unitsExact = params.get('exact') === '1';
  filters.internal = params.get('internal') === '1';
  const month = params.get('month') ?? '';
  const zoom = params.get('zoom');
  return {
    filters,
    view: VIEWS.find((view) => view !== 'month' && view === params.get('view')) ?? 'month',
    month: MONTH.test(month) ? month : currentMonth(),
    zoom: zoom === 'quarter' || zoom === 'month' ? zoom : 'year',
  };
}

export function writeUrl(filters: Filters, { view, month, zoom }: ViewState) {
  const params = filterParams(filters);
  if (view === 'year') {
    params.set('view', 'year');
    if (zoom !== 'year') params.set('zoom', zoom);
  }
  if (view === 'list' || view === 'places') params.set('view', view);
  // The current month is left out, so a bookmark of the plain address always opens on today.
  if (month !== currentMonth()) params.set('month', month);
  const query = params.toString();
  window.history.replaceState(null, '', query ? `?${query}` : window.location.pathname);
}
