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
  /**
   * Other units' "מקומי" and "משותף" events too (one's own are always shown; see audience.ts).
   * The server version has one box, "הצגת מופעים פנימיים", that sets both.
   */
  local: boolean;
  shared: boolean;
  q: string;
}

export const NO_FILTERS: Filters = {
  units: [], hideUnits: [], unitsExact: false, categories: [], hideCategories: [],
  statuses: [], hideStatuses: [], layers: [], hideLayers: [], local: false, shared: false, q: '',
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

/** `oneBox`: the server version, where one box sets both "local" and "shared" (counted once). */
export function activeFilterCount(filters: Filters, oneBox = false) {
  return (
    LIST_KEYS.filter((key) => filters[key].length > 0).length +
    TEXT_KEYS.filter((key) => filters[key] !== '').length +
    (oneBox ? (filters.local || filters.shared ? 1 : 0) : (filters.local ? 1 : 0) + (filters.shared ? 1 : 0))
  );
}

/**
 * The two boxes as a query parameter: both is `internal=1` (the old parameter, all the server
 * version knows), one alone `local=1` or `shared=1`; none is ''.
 */
export function shownOthersParam({ local, shared }: Pick<Filters, 'local' | 'shared'>) {
  return local && shared ? 'internal=1' : local ? 'local=1' : shared ? 'shared=1' : '';
}

/** The filters as query parameters, for the API and for the address bar alike. */
export function filterParams(filters: Filters) {
  const params = new URLSearchParams();
  for (const key of LIST_KEYS) if (filters[key].length) params.set(key, filters[key].join(','));
  for (const key of TEXT_KEYS) if (filters[key]) params.set(key, filters[key]);
  if ((filters.units.length || filters.hideUnits.length) && filters.unitsExact) params.set('exact', '1');
  const shown = shownOthersParam(filters);
  if (shown) params.set(shown.split('=')[0], '1');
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
  // Links made before the two boxes say `internal=1`: both.
  const both = params.get('internal') === '1';
  filters.local = both || params.get('local') === '1';
  filters.shared = both || params.get('shared') === '1';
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
