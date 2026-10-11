import { toIsoDate } from './dates';

/** What is shown, never what is stored. Empty lists and strings mean "no restriction". */
export interface Filters {
  /** Selecting a unit includes everything beneath it. */
  units: string[];
  categories: string[];
  statuses: string[];
  /** YYYY-MM-DD */
  from: string;
  to: string;
  q: string;
}

export const NO_FILTERS: Filters = { units: [], categories: [], statuses: [], from: '', to: '', q: '' };

export type View = 'month' | 'year';
/** How much of the year the yearly graph shows. */
export type Zoom = 'year' | 'quarter' | 'month';

/** Everything about the current view that a shared link carries besides the filters. */
export interface ViewState {
  view: View;
  /** YYYY-MM: the month shown, or the month the yearly graph is anchored on. */
  month: string;
  zoom: Zoom;
}

const LIST_KEYS = ['units', 'categories', 'statuses'] as const;
const TEXT_KEYS = ['from', 'to', 'q'] as const;
const MONTH = /^\d{4}-\d{2}$/;

export function activeFilterCount(filters: Filters) {
  return (
    LIST_KEYS.filter((key) => filters[key].length > 0).length +
    TEXT_KEYS.filter((key) => filters[key] !== '').length
  );
}

/** The filters as query parameters, for the API and for the address bar alike. */
export function filterParams(filters: Filters) {
  const params = new URLSearchParams();
  for (const key of LIST_KEYS) if (filters[key].length) params.set(key, filters[key].join(','));
  for (const key of TEXT_KEYS) if (filters[key]) params.set(key, filters[key]);
  return params;
}

export const currentMonth = () => toIsoDate(new Date()).slice(0, 7);

/** The view described by the address bar, so a copied link opens the same view. */
export function readUrl(): { filters: Filters } & ViewState {
  const params = new URLSearchParams(window.location.search);
  const filters = { ...NO_FILTERS };
  for (const key of LIST_KEYS) filters[key] = (params.get(key) ?? '').split(',').filter(Boolean);
  for (const key of TEXT_KEYS) filters[key] = params.get(key) ?? '';
  const month = params.get('month') ?? '';
  const zoom = params.get('zoom');
  return {
    filters,
    view: params.get('view') === 'year' ? 'year' : 'month',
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
  // The current month is left out, so a bookmark of the plain address always opens on today.
  if (month !== currentMonth()) params.set('month', month);
  const query = params.toString();
  window.history.replaceState(null, '', query ? `?${query}` : window.location.pathname);
}
