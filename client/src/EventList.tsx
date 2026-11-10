import { useEffect, useMemo, useState } from 'react';
import { fetchEvents } from './api';
import { safeColor } from './colors';
import { monthBounds, shiftMonth, toIsoDate } from './dates';
import { Dropdown } from './FilterBar';
import { currentMonth, type Filters, NO_FILTERS } from './filters';
import { EventIcon } from './IconField';
import { eventIcon, NOTHING_ON_SCREEN, type OnScreen, onScreen } from './legend';
import { DETAILS, type DetailKey } from './listDetails';
import { dayTitle, eventCount, groupByDay, monthTitle, rangeLabel, timeLabel } from './listView';
import { deletedOwner } from './orphans';
import { isRecent } from './RecentChanges';
import { type CalendarEvent, type Category, type ColorBy, HOLIDAYS, type Layer, type Status, type Unit } from './types';
import { Chevron } from './YearTimeline';
import { audienceMark } from './audience';

interface Props {
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Map<string, Layer>;
  statuses: Status[];
  colorBy: ColorBy;
  filters: Filters;
  /** YYYY-MM: the month listed. */
  month: string;
  onMonthChange: (month: string) => void;
  /** Whether the current user may add events at all. */
  canCreate: boolean;
  /** Changes whenever events were modified, to load them again. */
  refreshKey: number;
  /** The details shown besides the title and the date (see listDetails.ts). */
  details: DetailKey[];
  onDetailsChange: (details: DetailKey[]) => void;
  onSelect: (event: CalendarEvent) => void;
  onCreate: (startDate: string, endDate: string) => void;
  onClearFilters: () => void;
  onError: (message: string | null) => void;
  /** What the month listed has events of, for the legend. */
  onScreenChange: (shown: OnScreen) => void;
}

/** "14 מופעים", "מופע אחד". */
const events = (count: number) => (count === 1 ? 'מופע אחד' : `${count} מופעים`);

/**
 * The list view (SharePoint version): the month's events grouped by day, like a diary. The same
 * filters as the other views decide what is listed (the events are asked for with them).
 */
export function EventList({
  units, categories, layers, statuses, colorBy, filters, month, onMonthChange, canCreate, refreshKey,
  details, onDetailsChange, onSelect, onCreate, onClearFilters, onError, onScreenChange,
}: Props) {
  // The events the filters show, and how many the month has without any filter (but with the same
  // choice about other units' local and shared events, so the second is never the smaller).
  const [loaded, setLoaded] = useState<{ month: string; shown: CalendarEvent[]; total: number } | null>(null);

  useEffect(() => {
    let live = true;
    const { first, last } = monthBounds(month);
    const isHoliday = (event: CalendarEvent) => layers.get(event.layerId)?.kind === HOLIDAYS;
    Promise.all([fetchEvents(first, last, filters), fetchEvents(first, last, { ...NO_FILTERS, local: filters.local, shared: filters.shared })]).then(
      ([shown, all]) => {
        if (!live) return;
        onError(null);
        setLoaded({ month, shown, total: eventCount(groupByDay(all, month, isHoliday)) });
        onScreenChange(onScreen(shown, first, last));
      },
      (error: Error) => {
        if (!live) return;
        onError(error.message || 'טעינת המופעים נכשלה');
        onScreenChange(NOTHING_ON_SCREEN);
      },
    );
    return () => {
      live = false;
    };
  }, [month, filters, layers, refreshKey, onError, onScreenChange]);

  const days = useMemo(
    () => (loaded ? groupByDay(loaded.shown, loaded.month, (event) => layers.get(event.layerId)?.kind === HOLIDAYS) : []),
    [loaded, layers],
  );
  const shownCount = eventCount(days);
  const total = loaded?.total ?? 0;
  const struck = useMemo(() => new Set(statuses.filter((status) => status.strike).map((status) => status.name)), [statuses]);
  const today = toIsoDate(new Date());
  const title = monthTitle(month);
  const showing = new Set(details);

  function toggleDetail(key: DetailKey) {
    const next = new Set(details);
    if (!next.delete(key)) next.add(key);
    onDetailsChange(DETAILS.map((detail) => detail.key).filter((detailKey) => next.has(detailKey)));
  }

  const colorOf = (event: CalendarEvent) => {
    const layer = layers.get(event.layerId);
    return safeColor(colorBy === 'category' ? categories.get(event.categoryId)?.color : layer ? layer.color : units.get(event.unitId)?.color);
  };

  function row({ event }: { event: CalendarEvent }) {
    const layer = layers.get(event.layerId);
    const owner = layer ? layer.name : (deletedOwner(event, units, layers) ?? units.get(event.unitId)?.name ?? '');
    const range = rangeLabel(event.startDate, event.endDate);
    // "מקומי" or "משותף" (SharePoint version; "פנימי" in the server version) - see audienceMark.
    const audience = audienceMark(event, units);
    const classes = ['list-row'];
    if (event.endDate < today) classes.push('is-past');
    if (struck.has(event.status)) classes.push('is-cancelled');
    const meta = [
      showing.has('unit') && owner && (
        <span key="unit" className="list-owner">
          <span
            className={layer ? 'swatch layer-swatch' : 'swatch'}
            style={layer ? { ['--layer-color' as string]: safeColor(layer.color) } : { background: safeColor(units.get(event.unitId)?.color) }}
          />
          {owner}
        </span>
      ),
      showing.has('category') && categories.get(event.categoryId) && <span key="category">{categories.get(event.categoryId)!.name}</span>,
      showing.has('status') && event.status && <span key="status" className="list-status">{event.status}</span>,
      showing.has('location') && event.location && <span key="location">{event.location}</span>,
      showing.has('createdBy') && event.createdBy && (
        <span key="createdBy">נוסף על ידי {event.createdByName || event.createdBy}</span>
      ),
    ].filter(Boolean);
    return (
      <button
        key={event.id}
        type="button"
        className={classes.join(' ')}
        style={{ ['--event-color' as string]: colorOf(event) }}
        onClick={() => onSelect(event)}
      >
        {showing.has('time') && <span className="list-time">{timeLabel(event)}</span>}
        <span className="list-bar" />
        <span className="list-body">
          <span className="list-title">
            <EventIcon src={eventIcon(event, { units, layers })} />
            {isRecent(event.updatedAt) && <span className="recent-mark" />}
            {event.locked && <span className="lock-mark" />}
            {event.blockedUnits && <span className="noentry-mark" />}
            {audience && <span className={audience.className} />}
            <span className="list-title-text">{event.title}</span>
            {range && <span className="list-range">{range}</span>}
          </span>
          {meta.length > 0 && <span className="list-meta">{meta}</span>}
          {showing.has('description') && event.description && <span className="list-description">{event.description}</span>}
        </span>
      </button>
    );
  }

  const newEventDay = today.startsWith(month) ? today : monthBounds(month).first;

  return (
    <div className={showing.has('time') ? 'event-list' : 'event-list no-time'}>
      <div className="list-toolbar">
        {/* Right-to-left: "previous" is on the right and points right (as in the other views). */}
        <div className="yt-nav">
          <button type="button" aria-label="החודש הקודם" onClick={() => onMonthChange(shiftMonth(month, -1))}>
            <Chevron direction="right" />
          </button>
          <button type="button" aria-label="החודש הבא" onClick={() => onMonthChange(shiftMonth(month, 1))}>
            <Chevron direction="left" />
          </button>
          <button type="button" onClick={() => onMonthChange(currentMonth())}>היום</button>
        </div>
        <h2>{title}</h2>
        <div className="list-details-choice">
          <Dropdown label="פרטים להצגה" count={0}>
            <small>הכותרת והתאריך מוצגים תמיד.</small>
            {DETAILS.map((detail) => (
              <label key={detail.key}>
                <input type="checkbox" checked={showing.has(detail.key)} onChange={() => toggleDetail(detail.key)} />
                {detail.label}
              </label>
            ))}
          </Dropdown>
        </div>
      </div>

      {loaded && shownCount > 0 && (
        <p className="list-summary">
          {shownCount < total ? (
            <>
              מוצגים {shownCount} מתוך {events(total)} בחודש ·{' '}
              <button type="button" className="link" onClick={onClearFilters}>נקה סינון</button>
            </>
          ) : (
            `${events(shownCount)} בחודש`
          )}
        </p>
      )}

      {loaded && shownCount === 0 && (
        total === 0 ? (
          <div className="list-empty">
            <span className="list-empty-icon" aria-hidden="true">○</span>
            <strong>אין מופעים ב{title}</strong>
            <span>אפשר לעבור לחודש אחר בחצים למעלה.</span>
            {canCreate && (
              <button type="button" className="primary" onClick={() => onCreate(newEventDay, newEventDay)}>מופע חדש</button>
            )}
          </div>
        ) : (
          <div className="list-empty">
            {/* Drawn rather than a character: "⌕" is tiny or missing in common fonts. */}
            <span className="list-empty-icon" aria-hidden="true">
              <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round">
                <circle cx="8.5" cy="8.5" r="5.5" />
                <path d="M12.5 12.5 17 17" />
              </svg>
            </span>
            <strong>אין מופעים שמתאימים לסינון</strong>
            <span>
              {total === 1
                ? `יש מופע אחד ב${title}, אבל הסינון מסתיר אותו.`
                : `יש ${total} מופעים ב${title}, אבל הסינון מסתיר את כולם.`}
            </span>
            <button type="button" onClick={onClearFilters}>נקה סינון</button>
          </div>
        )
      )}

      {shownCount > 0 && (
        <div className="list-days">
          {days.map((day) => (
            <section key={day.date} className={day.date === today ? 'list-day is-today' : 'list-day'}>
              <h3 className="list-day-head">
                {dayTitle(day.date)}
                {day.holidays.map((holiday) => (
                  <button key={holiday.id} type="button" className="list-holiday" onClick={() => onSelect(holiday)}>
                    <EventIcon src={eventIcon(holiday, { units, layers })} />
                    {holiday.title}
                  </button>
                ))}
                {day.date === today && <span className="list-today">היום</span>}
              </h3>
              {day.rows.map(row)}
            </section>
          ))}
        </div>
      )}
    </div>
  );
}
