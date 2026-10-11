import { type ReactNode, useEffect, useMemo, useRef, useState } from 'react';
import { activeFilterCount, type Filters, NO_FILTERS } from './filters';
import { STATUSES, type Category, type Unit } from './types';
import { unitTree } from './units';

interface Props {
  filters: Filters;
  units: Unit[];
  categories: Category[];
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

export function FilterBar({ filters, units, categories, onChange }: Props) {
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
  // Units covered because one of their ancestors is selected.
  const implied = useMemo(() => {
    const covered = new Set<string>();
    for (const { unit } of tree) {
      if (filters.units.includes(unit.parentId) || covered.has(unit.parentId)) covered.add(unit.id);
    }
    return covered;
  }, [tree, filters.units]);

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

      <Dropdown label="יחידה" count={filters.units.length}>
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
        <small>בחירת יחידה כוללת את כל היחידות שתחתיה.</small>
      </Dropdown>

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
        {STATUSES.map((status) => (
          <label key={status}>
            <input
              type="checkbox"
              checked={filters.statuses.includes(status)}
              onChange={() => set({ statuses: toggled(filters.statuses, status) })}
            />
            {status}
          </label>
        ))}
      </Dropdown>

      <label className="date">
        מתאריך
        <input
          type="date"
          value={filters.from}
          max={filters.to || undefined}
          onChange={(e) => set({ from: e.target.value })}
        />
      </label>
      <label className="date">
        עד תאריך
        <input
          type="date"
          value={filters.to}
          min={filters.from || undefined}
          onChange={(e) => set({ to: e.target.value })}
        />
      </label>

      {active > 0 && (
        <button type="button" className="clear" onClick={() => onChange(NO_FILTERS)}>
          נקה סינון ({active})
        </button>
      )}
    </div>
  );
}
