import { type ReactNode, useEffect, useMemo, useRef, useState } from 'react';
import { activeFilterCount, type Filters, NO_FILTERS } from './filters';
import { FILE_ONLY } from './api';
import { hidesAnything, shownIn as shownInFilters, toDefaultFilter, unitStates } from './defaultFilter';
import type { Category, DefaultFilter, Layer, Status, Unit } from './types';
import { byId } from './helpers';
import { SearchResults } from './SearchResults';
import { searchable } from './searchRows';
import { unitTree } from './units';
import { normalizeUnitFilter } from './unitFilter';
import { setAllUnits, unitColumns, unitCounts, unitSummary } from './filterTree';
import { FilterPanel } from './FilterPanel';
import { LIST_COLUMN_WIDTH } from './filterPanelModel';
import {
  categoryColumns, categorySummary, CLASS_IDS, CLASS_ITEMS, classActive, classFilter, classHidden, classSummary, layerSummary, listColumns,
  listCounts, setAllItems, statusSummary,
} from './filterLists';

/** The signed-in user's default filter buttons (SharePoint version only). */
export interface DefaultFilterButtons {
  /** The user has a saved default. */
  saved: boolean;
  /** A save or delete is on its way. */
  busy: boolean;
  onSave: (saved: DefaultFilter) => void;
  onDelete: () => void;
}

interface Props {
  filters: Filters;
  units: Unit[];
  categories: Category[];
  statuses: Status[];
  layers: Layer[];
  onChange: (filters: Filters) => void;
  /** Shown only to a signed-in user. */
  defaultFilter?: DefaultFilterButtons;
  /** The search across all dates (the panel under the search box): a chosen row's first day (YYYY-MM-DD). */
  onPickResult?: (startDate: string) => void;
  /** Changes when the data may have changed: the open panel searches again. */
  refreshKey?: number;
}

const toggled = (list: string[], id: string) =>
  list.includes(id) ? list.filter((item) => item !== id) : [...list, id];

export function Dropdown({ label, count, children }: { label: string; count: number; children: ReactNode }) {
  const ref = useRef<HTMLDetailsElement>(null);

  useEffect(() => {
    const close = (e: MouseEvent | KeyboardEvent) => {
      const outside = e instanceof MouseEvent && !ref.current?.contains(e.target as Node);
      const escape = e instanceof KeyboardEvent && e.key === 'Escape';
      if (ref.current && (outside || escape)) ref.current.open = false;
    };
    document.addEventListener('mousedown', close);
    document.addEventListener('keydown', close);
    return () => {
      document.removeEventListener('mousedown', close);
      document.removeEventListener('keydown', close);
    };
  }, []);

  return (
    <details ref={ref} className={count ? 'dropdown active' : 'dropdown'}>
      <summary>
        {label}
        {count > 0 && <span className="count">{count}</span>}
      </summary>
      <div className="menu">{children}</div>
    </details>
  );
}

export function FilterBar({ filters, units, categories, statuses, layers, onChange, defaultFilter, onPickResult, refreshKey = 0 }: Props) {
  const set = (changes: Partial<Filters>) => onChange({ ...filters, ...changes });

  // The search box is typed into freely and applied after a short pause.
  const [search, setSearch] = useState(filters.q);
  useEffect(() => setSearch(filters.q), [filters.q]);
  useEffect(() => {
    if (search === filters.q) return;
    const timer = setTimeout(() => set({ q: search }), 300);
    return () => clearTimeout(timer);
  });

  // The search across all dates opens under the box when it is typed into or clicked, and closes on
  // Esc, a click outside it, a chosen row, or when the box is cleared (the text then stays as it is).
  const [panelOpen, setPanelOpen] = useState(false);
  const searchBox = useRef<HTMLDivElement>(null);
  const showPanel = !!onPickResult && panelOpen && searchable(search) && searchable(filters.q);
  useEffect(() => {
    if (!showPanel) return;
    const close = (e: MouseEvent | KeyboardEvent) => {
      const outside = e instanceof MouseEvent && !searchBox.current?.contains(e.target as Node);
      const escape = e instanceof KeyboardEvent && e.key === 'Escape';
      // Esc closes the panel only: not also clearing the box, as Chrome does in a search box.
      if (escape) e.preventDefault();
      if (outside || escape) setPanelOpen(false);
    };
    document.addEventListener('mousedown', close);
    document.addEventListener('keydown', close);
    return () => {
      document.removeEventListener('mousedown', close);
      document.removeEventListener('keydown', close);
    };
  }, [showPanel]);
  const unitsById = useMemo(() => byId(units), [units]);
  const layersById = useMemo(() => byId(layers), [layers]);

  const tree = useMemo(() => unitTree(units), [units]);
  // Every unit's state: shown (ticked), or hidden - and hidden because a unit above it is, in which
  // case it cannot be ticked on its own. A link from before "everything ticked" may still choose units.
  const unitState = useMemo(
    () => unitStates(tree, { units: filters.units, hideUnits: filters.hideUnits, unitsExact: filters.unitsExact }),
    [tree, filters.units, filters.hideUnits, filters.unitsExact],
  );
  const unitShown = (id: string) => !unitState.hidden.has(id) && !unitState.hiddenAbove.has(id);

  function toggleUnit(id: string) {
    // A link's chosen units become the units left unticked.
    set({ units: [], hideUnits: toggled([...unitState.hidden], id) });
  }
  // SharePoint version: the מסגרת filter in the panel by group (see FilterPanel.tsx, filterTree.ts),
  // in its usual two lists.
  const unitFilter = useMemo(() => normalizeUnitFilter(units, filters), [units, filters]);

  // The plain lists: ticked unless unticked (or, in an older link, not chosen).
  type ListKey = 'categories' | 'statuses' | 'layers';
  const hideKey = { categories: 'hideCategories', statuses: 'hideStatuses', layers: 'hideLayers' } as const;
  const shownIn = (key: ListKey, id: string) => shownInFilters(filters, key, id);
  const hiddenCount = (key: ListKey, ids: string[]) => ids.filter((id) => !shownIn(key, id)).length;
  // SharePoint version: a list's filter as the panel keeps it - the items left unticked.
  const hiddenOf = (key: ListKey, ids: string[]) => ids.filter((id) => !shownIn(key, id));
  function toggle(key: ListKey, ids: string[], id: string) {
    const hidden = ids.filter((item) => !shownIn(key, item));
    set({ [key]: [], [hideKey[key]]: toggled(hidden, id) });
  }

  const active = activeFilterCount(filters, !FILE_ONLY);
  const layerIds = layers.map((layer) => layer.id);
  const categoryIds = categories.map((category) => category.id);
  const statusNames = statuses.map((status) => status.name);
  // What "שמירה כברירת מחדל" would save: the screen's unit, layer, category, status and "סיווג" filter.
  const asDefault = toDefaultFilter(filters, { units, layerIds, categoryIds, statusNames });

  return (
    <div className="filters" role="search" aria-label="סינון">
      <div ref={searchBox} className="search-box">
        <input
          type="search"
          className={showPanel ? 'search open' : 'search'}
          placeholder="חיפוש בכותרת ובתיאור"
          aria-label="חיפוש חופשי"
          aria-expanded={onPickResult ? showPanel : undefined}
          value={search}
          onChange={(e) => {
            setSearch(e.target.value);
            setPanelOpen(e.target.value.trim() !== '');
          }}
          onFocus={() => setPanelOpen(true)}
          onClick={() => setPanelOpen(true)}
        />
        {showPanel && onPickResult && (
          <SearchResults
            filters={filters}
            units={unitsById}
            layers={layersById}
            refreshKey={refreshKey}
            onPick={(startDate) => {
              setPanelOpen(false);
              onPickResult(startDate);
            }}
          />
        )}
      </div>

      {FILE_ONLY ? (
        // SharePoint version: each list in the filter panel (see FilterPanel.tsx), layers first. The
        // plain lists are kept as the items left unticked (an item added later is ticked).
        <>
          {layers.length > 0 && (
            <FilterPanel
              label="שכבה"
              title="סינון לפי שכבה"
              value={hiddenOf('layers', layerIds)}
              counts={(hidden) => listCounts(layerIds, hidden)}
              summary={layerSummary}
              setAll={(show) => setAllItems(layerIds, show)}
              columns={(draft, change) => listColumns(layers, draft, change)}
              onConfirm={(hidden) => set({ layers: [], hideLayers: hidden })}
              columnWidth={LIST_COLUMN_WIDTH}
            />
          )}
          <FilterPanel
            label="מסגרת"
            title="סינון לפי מסגרת"
            value={unitFilter}
            counts={(filter) => unitCounts(units, filter)}
            summary={unitSummary}
            setAll={(show) => setAllUnits(units, show)}
            columns={(draft, change) => unitColumns(units, draft, change)}
            onConfirm={(confirmed) => set({ units: [], unitsExact: false, ...confirmed })}
          />
          <FilterPanel
            label="קטגוריה"
            title="סינון לפי קטגוריה"
            value={hiddenOf('categories', categoryIds)}
            counts={(hidden) => listCounts(categoryIds, hidden)}
            summary={categorySummary}
            setAll={(show) => setAllItems(categoryIds, show)}
            columns={(draft, change) => categoryColumns(categories, units, draft, change)}
            onConfirm={(hidden) => set({ categories: [], hideCategories: hidden })}
            columnWidth={LIST_COLUMN_WIDTH}
          />
          <FilterPanel
            label="סטטוס"
            title="סינון לפי סטטוס"
            value={hiddenOf('statuses', statusNames)}
            counts={(hidden) => listCounts(statusNames, hidden)}
            summary={statusSummary}
            setAll={(show) => setAllItems(statusNames, show)}
            columns={(draft, change) => listColumns(statusNames.map((name) => ({ id: name, name })), draft, change)}
            onConfirm={(hidden) => set({ statuses: [], hideStatuses: hidden })}
            columnWidth={LIST_COLUMN_WIDTH}
          />
        </>
      ) : (
        // The server version keeps its menus.
        <>
          {layers.length > 0 && (
            <Dropdown label="שכבה" count={hiddenCount('layers', layerIds)}>
              {layers.map((layer) => (
                <label key={layer.id}>
                  <input
                    type="checkbox"
                    checked={shownIn('layers', layer.id)}
                    onChange={() => toggle('layers', layerIds, layer.id)}
                  />
                  {layer.name}
                </label>
              ))}
            </Dropdown>
          )}

          <Dropdown label="מסגרת" count={tree.filter(({ unit }) => !unitShown(unit.id)).length}>
            <label className="option">
              <input
                type="checkbox"
                checked={!filters.unitsExact}
                onChange={(e) => set({ unitsExact: !e.target.checked })}
              />
              כולל המסגרות שמתחת
            </label>
            {tree.map(({ unit, depth }) => (
              <label key={unit.id} style={{ paddingInlineStart: 8 + depth * 18 }}>
                <input
                  type="checkbox"
                  checked={unitShown(unit.id)}
                  disabled={unitState.hiddenAbove.has(unit.id)}
                  onChange={() => toggleUnit(unit.id)}
                />
                {unit.name}
              </label>
            ))}
          </Dropdown>

          <Dropdown label="קטגוריה" count={hiddenCount('categories', categoryIds)}>
            {categories.map((category) => (
              <label key={category.id}>
                <input
                  type="checkbox"
                  checked={shownIn('categories', category.id)}
                  onChange={() => toggle('categories', categoryIds, category.id)}
                />
                {category.name}
              </label>
            ))}
          </Dropdown>

          <Dropdown label="סטטוס" count={hiddenCount('statuses', statusNames)}>
            {statuses.map((status) => (
              <label key={status.id}>
                <input
                  type="checkbox"
                  checked={shownIn('statuses', status.name)}
                  onChange={() => toggle('statuses', statusNames, status.name)}
                />
                {status.name}
              </label>
            ))}
          </Dropdown>
        </>
      )}

      {/* SharePoint version: "סיווג" - other מסגרות' "מקומי" and "משותף" events, each on its own (see
          audience.ts), and the two kinds of everyone's events; the server version has one box for
          local and shared. */}
      {FILE_ONLY ? (
        <FilterPanel
          label="סיווג"
          title="סינון לפי סיווג"
          value={classHidden(filters)}
          counts={(hidden) => listCounts(CLASS_IDS, hidden)}
          summary={classSummary}
          setAll={(show) => setAllItems(CLASS_IDS, show)}
          columns={(draft, change) => listColumns(CLASS_ITEMS, draft, change)}
          onConfirm={(hidden) => set(classFilter(hidden))}
          columnWidth={LIST_COLUMN_WIDTH}
          active={classActive}
          // One's own local and shared events are shown whatever is ticked: never "nothing shown".
          nothingNote=""
        />
      ) : (
        <label className="filter-toggle">
          <input
            type="checkbox"
            checked={filters.local || filters.shared}
            onChange={(e) => set({ local: e.target.checked, shared: e.target.checked })}
          />
          הצגת מופעים פנימיים
        </label>
      )}

      {/* The actions stay together: when the bar is too narrow they move to the next row as one. */}
      <div className="filter-actions">
        {/* Always there, so nothing shifts when a filter is switched on; idle when there is none. */}
        <button type="button" className="clear" disabled={active === 0} onClick={() => onChange(NO_FILTERS)}>
          נקה סינון{active > 0 && ` (${active})`}
        </button>

        {defaultFilter && (
          <>
            <span className="filter-divider" aria-hidden="true" />
            <button
              type="button"
              className="default-filter"
              disabled={defaultFilter.busy || !hidesAnything(asDefault)}
              onClick={() => defaultFilter.onSave(asDefault)}
            >
              שמירה כברירת מחדל
            </button>
            <button
              type="button"
              className="default-filter"
              disabled={defaultFilter.busy || !defaultFilter.saved}
              onClick={defaultFilter.onDelete}
            >
              מחיקת ברירת המחדל
            </button>
          </>
        )}
      </div>
    </div>
  );
}
