// A user's saved default filter (SharePoint version only): what the filter bar hides, saved with
// the user and applied when they sign in. Pure, so the browser API and the screens share it.
import type { Filters } from './filters.ts';
import type { DefaultFilter, Unit } from './types.ts';
import { normalizeUnitFilter } from './unitFilter.ts';

type ListKey = 'categories' | 'statuses' | 'layers';
const HIDE_KEY = { categories: 'hideCategories', statuses: 'hideStatuses', layers: 'hideLayers' } as const;

/** What the default filter is chosen from: the ids of the units, layers and categories, the statuses by name. */
export interface FilterChoices {
  units: Unit[];
  layerIds: string[];
  categoryIds: string[];
  statusNames: string[];
}

/**
 * The server version's unit filter: every unit's state - hidden (unticked), or hidden because a
 * unit above it is (without "exact"), in which case it cannot be ticked on its own. A link from
 * before "everything ticked" may still choose units: those not chosen are hidden. (The SharePoint
 * version's ticks are in filterTree.ts.)
 */
export function unitStates(tree: { unit: Unit }[], filters: Pick<Filters, 'units' | 'hideUnits' | 'unitsExact'>) {
  const chosen = new Set<string>();
  const hidden = new Set<string>();
  const hiddenAbove = new Set<string>();
  for (const { unit } of tree) {
    if (!filters.units.length || filters.units.includes(unit.id) || (!filters.unitsExact && chosen.has(unit.parentId))) {
      chosen.add(unit.id);
    }
    if (!filters.unitsExact && (hidden.has(unit.parentId) || hiddenAbove.has(unit.parentId))) hiddenAbove.add(unit.id);
    else if (!chosen.has(unit.id) || filters.hideUnits.includes(unit.id)) hidden.add(unit.id);
  }
  return { hidden, hiddenAbove };
}

/** Whether an item of a plain list is shown: ticked unless unticked (or, in an older link, not chosen). */
export const shownIn = (filters: Filters, key: ListKey, id: string) =>
  (!filters[key].length || filters[key].includes(id)) && !filters[HIDE_KEY[key]].includes(id);

/** The ticks of the filter "סיווג" a default keeps (see DefaultFilter): only those that differ from the start. */
const CLASS_KEYS = ['local', 'shared', 'hideSeniors', 'hidePublic'] as const;

/**
 * Whether a saved default changes anything at all (`hideOwn` is missing from defaults saved before
 * it): something hidden, or "סיווג" not as at the start.
 */
export const hidesAnything = (saved: DefaultFilter) =>
  [saved.hideUnits, saved.hideOwn ?? [], saved.hideLayers, saved.hideCategories, saved.hideStatuses].some((list) => list.length > 0)
  || CLASS_KEYS.some((key) => saved[key] === true);

/** The ticks of "סיווג" as a default keeps them: each only when set. */
const classOf = (from: Partial<Record<(typeof CLASS_KEYS)[number], unknown>>) =>
  Object.fromEntries(CLASS_KEYS.filter((key) => from[key] === true).map((key) => [key, true])) as Pick<DefaultFilter, (typeof CLASS_KEYS)[number]>;

/**
 * The screen's filter as a default: the hide lists, and the ticks of "סיווג" that differ from the
 * start. Chosen lists from an old link become the items they leave out, worked out against what
 * exists now.
 */
export function toDefaultFilter(filters: Filters, choices: FilterChoices): DefaultFilter {
  const hiddenOf = (key: ListKey, ids: string[]) =>
    filters[key].length ? ids.filter((id) => !shownIn(filters, key, id)) : [...filters[HIDE_KEY[key]]];
  return {
    // An old link's chosen units or "exact" are worked out into the two lists of today.
    ...(filters.units.length || filters.unitsExact
      ? normalizeUnitFilter(choices.units, filters)
      : { hideUnits: [...filters.hideUnits], hideOwn: [...filters.hideOwn] }),
    hideLayers: hiddenOf('layers', choices.layerIds),
    hideCategories: hiddenOf('categories', choices.categoryIds),
    hideStatuses: hiddenOf('statuses', choices.statusNames),
    ...classOf(filters),
  };
}

/**
 * The filters after signing in: the saved default, always - whatever the screen filters already (a
 * link, the address Chrome opened again with the filters of last time, or a choice made before
 * signing in; user, 7.12). Its "סיווג" too: a default saved before it has the ticks of the start.
 * The text search stays as it is. Items deleted since the save are left out. No default saved: the
 * screen stays as it is.
 */
export function filtersAtSignIn(filters: Filters, stored: DefaultFilter | undefined, choices: FilterChoices | null): Filters {
  // As stored: one saved before the "(עצמה)" rows may still say "exact".
  const saved = stored && cleanDefaultFilter(stored);
  if (!saved) return filters;
  const known = (ids: string[], existing: string[] | undefined) => (existing ? ids.filter((id) => existing.includes(id)) : [...ids]);
  const unitIds = choices?.units.map((unit) => unit.id);
  const unitFilter = { hideUnits: known(saved.hideUnits, unitIds), hideOwn: known(saved.hideOwn ?? [], unitIds) };
  return {
    ...filters,
    units: [],
    layers: [],
    categories: [],
    statuses: [],
    // In the usual form for the units of now (a unit added beneath a "(עצמה)" one, say).
    ...(choices ? normalizeUnitFilter(choices.units, unitFilter) : unitFilter),
    unitsExact: false,
    hideLayers: known(saved.hideLayers, choices?.layerIds),
    hideCategories: known(saved.hideCategories, choices?.categoryIds),
    hideStatuses: known(saved.hideStatuses, choices?.statusNames),
    local: saved.local === true,
    shared: saved.shared === true,
    hideSeniors: saved.hideSeniors === true,
    hidePublic: saved.hidePublic === true,
  };
}

/**
 * Whether the page was opened afresh, so that an already signed-in user's saved default applies
 * as at sign-in (user, 7.12: on every fresh opening - a new tab, or Chrome opened again with its
 * tabs, where the login kept for the tab is still there - but not on a refresh in the middle of
 * work). `type` is the Navigation Timing type of the page's loading: 'reload' (F5, Ctrl+F5, the
 * site's own reload) keeps the filters on screen; 'navigate' (an address opened or a tab opened
 * from a link) and 'back_forward' (Chrome reports a tab it restores this way) apply the default.
 * Anything else, or nothing known, keeps the filters (the careful side: nothing is lost).
 */
export const openedFresh = (type: string | undefined) => type === 'navigate' || type === 'back_forward';

/** The Navigation Timing type of this page's loading, in the browser (undefined if unknown). */
export function navigationType(): string | undefined {
  try {
    const entry = performance.getEntriesByType('navigation')[0] as PerformanceNavigationTiming | undefined;
    if (entry?.type) return entry.type;
    // The older interface: 0 navigate, 1 reload, 2 back_forward.
    const old = (performance as Performance & { navigation?: { type: number } }).navigation?.type;
    return old === 0 ? 'navigate' : old === 1 ? 'reload' : old === 2 ? 'back_forward' : undefined;
  } catch {
    return undefined;
  }
}

const cleanList = (value: unknown) =>
  Array.isArray(value)
    ? [...new Set(value.filter((item): item is string => typeof item === 'string').map((item) => item.trim()).filter(Boolean))]
    : [];

/**
 * A default filter as sent to be saved, or as stored: only its own fields, lists of text (and the
 * ticks of "סיווג", each only when it is `true`). One saved
 * before the "(עצמה)" rows may say "exact" (`unitsExact`): its hidden units hid their own events
 * only, so they become `hideOwn`; "exact" is never saved again.
 * Null when there is nothing to save (nothing sent, or nothing hidden) - the default is then deleted.
 * Undefined for anything that is not a filter at all.
 */
export function cleanDefaultFilter(value: unknown): DefaultFilter | null | undefined {
  if (value === null || value === undefined) return null;
  if (typeof value !== 'object' || Array.isArray(value)) return undefined;
  const raw = value as Record<string, unknown>;
  const exact = raw.unitsExact === true;
  const hideUnits = cleanList(raw.hideUnits);
  const hideOwn = cleanList(raw.hideOwn);
  const saved: DefaultFilter = {
    hideUnits: exact ? [] : hideUnits,
    hideOwn: exact ? [...new Set([...hideOwn, ...hideUnits])] : hideOwn,
    hideLayers: cleanList(raw.hideLayers),
    hideCategories: cleanList(raw.hideCategories),
    hideStatuses: cleanList(raw.hideStatuses),
    ...classOf(raw),
  };
  return hidesAnything(saved) ? saved : null;
}
