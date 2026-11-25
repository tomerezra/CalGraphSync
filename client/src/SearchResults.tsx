import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { searchEvents } from './api';
import { safeColor } from './colors';
import { toIsoDate } from './dates';
import type { Filters } from './filters';
import { message } from './helpers';
import { searchRows } from './searchRows';
import type { CalendarEvent, Layer, Unit } from './types';

interface Props {
  /** The filters on screen, the search text included (already checked to be long enough). */
  filters: Filters;
  units: Map<string, Unit>;
  layers: Map<string, Layer>;
  /** Changes when the data may have changed: the search is made again. */
  refreshKey: number;
  /** A row was chosen: the day it starts on (YYYY-MM-DD) - its month, or its week in the week view. */
  onPick: (startDate: string) => void;
}

/**
 * The panel under the search box: every event of any date that passes the filters on screen,
 * the search text included. A row leads to its month in the month view; it does not open the event.
 */
export function SearchResults({ filters, units, layers, refreshKey, onPick }: Props) {
  // The events found, and the filters they were found for.
  const [found, setFound] = useState<{ events: CalendarEvent[]; filters: Filters } | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let current = true;
    searchEvents(filters).then(
      (events) => {
        if (!current) return;
        setFound({ events, filters });
        setError(null);
      },
      (e) => {
        if (current) setError(message(e, 'החיפוש נכשל'));
      },
    );
    return () => {
      current = false;
    };
  }, [filters, refreshKey]);

  const result = useMemo(
    () => (found ? searchRows(found.events, toIsoDate(new Date()), { units, layers }) : null),
    [found, units, layers],
  );

  // The first row from today, near the middle of the list: on opening and on a new search, not when
  // the same search is made again after a change to the data (the list stays where it was scrolled).
  const list = useRef<HTMLDivElement>(null);
  const scrolledFor = useRef<Filters | null>(null);
  useLayoutEffect(() => {
    const box = list.current;
    if (!box || !result || !found || scrolledFor.current === found.filters) return;
    scrolledFor.current = found.filters;
    const row = result.fromToday >= 0 ? box.children[result.fromToday] : null;
    box.scrollTop = row instanceof HTMLElement ? row.offsetTop - (box.clientHeight - row.offsetHeight) / 2 : 0;
  }, [result, found]);

  let head;
  if (error) head = <span className="search-error">{error}</span>;
  else if (!result) head = 'מחפש…';
  else {
    const { total } = result;
    head = (
      <>
        {total === 0 ? 'לא נמצאו מופעים' : total === 1 ? <>נמצא <b>מופע אחד</b></> : <>נמצאו <b>{total}</b> מופעים</>}
        {' בכל התאריכים '}
        <span className="search-panel-note">· לפי הסינון הנוכחי</span>
      </>
    );
  }

  return (
    <div className="search-panel" aria-label="תוצאות החיפוש בכל התאריכים">
      <div className="search-panel-head" aria-live="polite">{head}</div>
      {result && result.rows.length > 0 && (
        <div ref={list} className="search-panel-list">
          {result.rows.map((row, index) => (
            <button
              key={row.event.id}
              type="button"
              className={['search-row', row.past ? 'past' : '', index === result.fromToday ? 'from-today' : ''].filter(Boolean).join(' ')}
              onClick={() => onPick(row.event.startDate)}
            >
              <span className="search-row-date">{row.dates}</span>
              <span className="search-row-owner" title={row.owner}>
                <span
                  className={row.swatch === 'unit' ? 'swatch' : row.swatch === 'layer' ? 'swatch layer-swatch' : 'swatch holiday-swatch'}
                  style={row.swatch === 'unit' ? { background: safeColor(row.color) } : { ['--layer-color' as string]: safeColor(row.color) }}
                />
                <span className="search-row-name">{row.owner}</span>
              </span>
              <span className="search-row-title" title={row.event.title}>{row.event.title}</span>
            </button>
          ))}
          {result.more > 0 && <div className="search-panel-more">נמצאו עוד {result.more} – כדאי לחדד את החיפוש</div>}
        </div>
      )}
    </div>
  );
}
