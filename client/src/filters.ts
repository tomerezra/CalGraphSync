import { toIsoDate } from './dates.ts';
import { isIsoDate, monthOfWeek, sundayOf } from './weekView.ts';

/**
 * What is shown, never what is stored. Empty lists and strings mean "no restriction".
 * Everything is ticked to begin with, and the hide lists hold what was unticked. The chosen lists
 * (units, categories...) come only from links made before that, and are kept so those still work.
 */
export interface Filters {
  units: string[];
  /** A hidden unit takes everything beneath it along, units added there later too (see unitFilter.ts). */
  hideUnits: string[];
  /** SharePoint version: units of which only their own events are hidden (the "(עצמה)" rows). */
  hideOwn: string[];
  /**
   * Only from an old link ("exact", from before the "(עצמה)" rows): chosen and hidden units without
   * the units beneath them. The SharePoint version turns it into `hideOwn` and never sets it again;
   * the server version still knows it (`exact=1`).
   */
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
  /**
   * SharePoint version, the filter "סיווג": everyone's events of the מסגרות marked "ציבורי –
   * בכירים" hidden (`hideSeniors`), and the usual ones ("ציבורי רגיל") hidden (`hidePublic`).
   * Layers' events go by the layers filter. The server version has neither.
   */
  hideSeniors: boolean;
  hidePublic: boolean;
  q: string;
}

export const NO_FILTERS: Filters = {
  units: [], hideUnits: [], hideOwn: [], unitsExact: false, categories: [], hideCategories: [],
  statuses: [], hideStatuses: [], layers: [], hideLayers: [], local: false, shared: false,
  hideSeniors: false, hidePublic: false, q: '',
};

/**
 * 'list' and 'places' ("לוח מיקומים") are in the SharePoint version only (see App); 'places'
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
  /**
   * SharePoint version: the monthly calendar shows one week (its Sunday, YYYY-MM-DD) - the "שבוע"
   * of its "חודש | שבוע" switch; null shows the month. Only with `view` 'month'. In the address bar
   * as `view=week&date=<Sunday>`, never in a saved default filter (which holds filters only).
   */
  week: string | null;
}

const LIST_KEYS = ['units', 'hideUnits', 'hideOwn', 'categories', 'hideCategories', 'statuses', 'hideStatuses', 'layers', 'hideLayers'] as const;
const TEXT_KEYS = ['q'] as const;
const MONTH = /^\d{4}-\d{2}$/;
/** The lists of the unit filter: whichever of them are on, they count as one filter. */
const UNIT_KEYS = ['units', 'hideUnits', 'hideOwn'] as const;

/**
 * `oneBox`: the server version, where one box sets both "local" and "shared" (counted once), and
 * the chosen and hidden units count as two filters, as before. In the SharePoint version the unit
 * lists count as one filter.
 */
export function activeFilterCount(filters: Filters, oneBox = false) {
  const unitKeys: readonly string[] = oneBox ? [] : UNIT_KEYS;
  return (
    (!oneBox && UNIT_KEYS.some((key) => filters[key].length > 0) ? 1 : 0) +
    LIST_KEYS.filter((key) => !unitKeys.includes(key) && filters[key].length > 0).length +
    TEXT_KEYS.filter((key) => filters[key] !== '').length +
    (oneBox
      ? (filters.local || filters.shared ? 1 : 0)
      : (filters.local ? 1 : 0) + (filters.shared ? 1 : 0) + (filters.hideSeniors ? 1 : 0) + (filters.hidePublic ? 1 : 0))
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
  // Only an old link not yet worked out (see readUrl), and the server version: `exact=1`.
  if ((filters.units.length || filters.hideUnits.length) && filters.unitsExact) params.set('exact', '1');
  const shown = shownOthersParam(filters);
  if (shown) params.set(shown.split('=')[0], '1');
  // SharePoint version: the public ticks of "סיווג" (see Filters).
  if (filters.hideSeniors) params.set('hideSeniors', '1');
  if (filters.hidePublic) params.set('hidePublic', '1');
  return params;
}

export const currentMonth = () => toIsoDate(new Date()).slice(0, 7);

/**
 * The view described by the address bar, so a copied link opens the same view. `fileOnly`: the
 * SharePoint version, which reads `hideOwn` and turns an old link's "exact" hidden units into it
 * (they hid those units' own events only). An old link that chooses units (`units=`) is worked out
 * once the units are known (App, with normalizeUnitFilter). The server version knows neither
 * `hideOwn` nor the "(עצמה)" rows, and keeps `exact=1` as it was.
 */
export function readUrl(fileOnly = true): { filters: Filters } & ViewState {
  const params = new URLSearchParams(window.location.search);
  const filters = { ...NO_FILTERS };
  for (const key of LIST_KEYS) filters[key] = (params.get(key) ?? '').split(',').filter(Boolean);
  for (const key of TEXT_KEYS) filters[key] = params.get(key) ?? '';
  filters.unitsExact = params.get('exact') === '1';
  if (!fileOnly) filters.hideOwn = [];
  else if (filters.unitsExact && !filters.units.length) {
    filters.hideOwn = [...new Set([...filters.hideOwn, ...filters.hideUnits])];
    filters.hideUnits = [];
    filters.unitsExact = false;
  }
  // Links made before the two boxes say `internal=1`: both.
  const both = params.get('internal') === '1';
  filters.local = both || params.get('local') === '1';
  filters.shared = both || params.get('shared') === '1';
  filters.hideSeniors = fileOnly && params.get('hideSeniors') === '1';
  filters.hidePublic = fileOnly && params.get('hidePublic') === '1';
  const month = params.get('month') ?? '';
  const zoom = params.get('zoom');
  // The week of the monthly calendar: `date` may be any day of it (no date: this week).
  const date = params.get('date') ?? '';
  const week = fileOnly && params.get('view') === 'week' ? sundayOf(isIsoDate(date) ? date : toIsoDate(new Date())) : null;
  return {
    filters,
    view: VIEWS.find((view) => view !== 'month' && view === params.get('view')) ?? 'month',
    // The month of the week shown, when a week is shown (see monthOfWeek).
    month: week ? monthOfWeek(week) : MONTH.test(month) ? month : currentMonth(),
    zoom: zoom === 'quarter' || zoom === 'month' ? zoom : 'year',
    week,
  };
}

export function writeUrl(filters: Filters, { view, month, zoom, week }: ViewState) {
  const params = filterParams(filters);
  if (view === 'month' && week) {
    params.set('view', 'week');
    // This week is left out, as the current month is (below).
    if (week !== sundayOf(toIsoDate(new Date()))) params.set('date', week);
    const query = params.toString();
    window.history.replaceState(null, '', `?${query}`);
    return;
  }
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
