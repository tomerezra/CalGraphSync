import { type ReactNode, useEffect, useMemo, useRef, useState } from 'react';
import { activeFilterCount, type Filters, NO_FILTERS } from './filters';
import type { Category, Layer, Status, Unit } from './types';
import { unitTree } from './units';

interface Props {
  filters: Filters;
  units: Unit[];
  categories: Category[];
  statuses: Status[];
  layers: Layer[];
  onChange: (filters: Filters) => void;
}

const toggled = (list: string[], id: string) =>
  list.includes(id) ? list.filter((item) => item !== id) : [...list, id];

function Dropdown({ label, count, children }: { label: string; count: number; children: ReactNode }) {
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

export function FilterBar({ filters, units, categories, statuses, layers, onChange }: Props) {
  const set = (changes: Partial<Filters>) => onChange({ ...filters, ...changes });

  // The search box is typed into freely and applied after a short pause.
  const [search, setSearch] = useState(filters.q);
  useEffect(() => setSearch(filters.q), [filters.q]);
  useEffect(() => {
    if (search === filters.q) return;
    const timer = setTimeout(() => set({ q: search }), 300);
    return () => clearTimeout(timer);
  });

  const tree = useMemo(() => unitTree(units), [units]);
  // Units covered because one of their ancestors is selected - unless only the chosen units count.
  const implied = useMemo(() => {
    const covered = new Set<string>();
    if (filters.unitsExact) return covered;
    for (const { unit } of tree) {
      if (filters.units.includes(unit.parentId) || covered.has(unit.parentId)) covered.add(unit.id);
    }
    return covered;
  }, [tree, filters.units, filters.unitsExact]);

  const active = activeFilterCount(filters);

  return (
    <div className="filters" role="search" aria-label="סינון">
      <input
        type="search"
        className="search"
        placeholder="חיפוש בכותרת ובתיאור"
        aria-label="חיפוש חופשי"
        value={search}
        onChange={(e) => setSearch(e.target.value)}
      />

      <Dropdown label="מסגרת" count={filters.units.length}>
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
              checked={filters.units.includes(unit.id) || implied.has(unit.id)}
              disabled={implied.has(unit.id)}
              onChange={() => set({ units: toggled(filters.units, unit.id) })}
            />
            {unit.name}
          </label>
        ))}
      </Dropdown>

      {layers.length > 0 && (
        <Dropdown label="שכבה" count={filters.layers.length}>
          {layers.map((layer) => (
            <label key={layer.id}>
              <input
                type="checkbox"
                checked={filters.layers.includes(layer.id)}
                onChange={() => set({ layers: toggled(filters.layers, layer.id) })}
              />
              {layer.name}
            </label>
          ))}
        </Dropdown>
      )}

      <Dropdown label="קטגוריה" count={filters.categories.length}>
        {categories.map((category) => (
          <label key={category.id}>
            <input
              type="checkbox"
              checked={filters.categories.includes(category.id)}
              onChange={() => set({ categories: toggled(filters.categories, category.id) })}
            />
            {category.name}
          </label>
        ))}
      </Dropdown>

      <Dropdown label="סטטוס" count={filters.statuses.length}>
        {statuses.map((status) => (
          <label key={status.id}>
            <input
              type="checkbox"
              checked={filters.statuses.includes(status.name)}
              onChange={() => set({ statuses: toggled(filters.statuses, status.name) })}
            />
            {status.name}
          </label>
        ))}
      </Dropdown>

      {/* Always there, so nothing shifts when a filter is switched on; idle when there is none. */}
      <button type="button" className="clear" disabled={active === 0} onClick={() => onChange(NO_FILTERS)}>
        נקה סינון{active > 0 && ` (${active})`}
      </button>
    </div>
  );
}
