import type { EventInput, EventSourceFuncArg } from '@fullcalendar/core';
import heLocale from '@fullcalendar/core/locales/he';
import dayGridPlugin from '@fullcalendar/daygrid';
import interactionPlugin from '@fullcalendar/interaction';
import FullCalendar from '@fullcalendar/react';
import { useCallback, useEffect, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { fetchBlockingEvents, fetchEvents } from './api';
import { safeColor, textColorOn } from './colors';
import { addDays, toIsoDate, weekNumberOfRow } from './dates';
import type { Filters } from './filters';
import { dayMaxEventsFor } from './printHeader';
import { isRecent } from './RecentChanges';
import { type CalendarEvent, type Category, type ColorBy, HOLIDAYS, type Layer, type Status, type Unit, type User } from './types';
import { blockersFor } from './units';

interface Props {
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Map<string, Layer>;
  statuses: Status[];
  colorBy: ColorBy;
  filters: Filters;
  /** The month to open on, YYYY-MM. */
  initialMonth: string;
  onMonthChange: (month: string) => void;
  /** The logged-in user, if any: an editor sees the days blocked for them. */
  user: User | null;
  /** Whether the current user may change the event (always false for a viewer). */
  canEditEvent: (event: CalendarEvent) => boolean;
  /** Whether the current user may add events at all. */
  canCreate: boolean;
  /** Changes whenever events were modified, to make the calendar load them again. */
  refreshKey: number;
  onSelect: (event: CalendarEvent) => void;
  /**
   * A day was clicked, or a range of days dragged over (both dates inclusive). `blockedNotice` says
   * why the days are blocked for the user, when they are: the event can then only be asked for.
   */
  onCreate: (startDate: string, endDate: string, blockedNotice?: string) => void;
  /** An event was dragged or stretched. Rejecting puts it back where it was. */
  onMove: (event: CalendarEvent, startDate: string, endDate: string) => Promise<void>;
  onError: (message: string | null) => void;
}

/**
 * An event of a "first and last day only" category (training courses and the like) is not drawn
 * across all its days: it appears on its first day as "תחילת …" and on its last as "סיום …".
 * The yearly graph still shows it in full.
 */
function edgeInputs(event: CalendarEvent, color: string, today: string, struck: Set<string>): EventInput[] {
  const marker = (suffix: string, label: string, date: string): EventInput => ({
    id: `${event.id}:${suffix}`,
    title: `${label} ${event.title}`,
    allDay: true,
    start: date,
    backgroundColor: color,
    borderColor: color,
    textColor: textColorOn(color),
    classNames: stateClasses(event, date, today, struck),
    // Moved through the event's card, not by dragging one of its two ends.
    editable: false,
    extendedProps: { source: event, rank: 1 },
  });
  return [marker('start', 'תחילת', event.startDate), marker('end', 'סיום', event.endDate)];
}

/** `struck` holds the names of the statuses that are shown struck through. */
function stateClasses(event: CalendarEvent, lastDay: string, today: string, struck: Set<string>) {
  const classNames = [];
  if (lastDay < today) classNames.push('is-past');
  if (struck.has(event.status)) classNames.push('is-cancelled');
  // Added or changed lately; the mark goes away by itself once the change is old.
  if (isRecent(event.updatedAt)) classNames.push('is-recent');
  if (event.blockedUnits) classNames.push('is-blocking');
  if (event.locked) classNames.push('is-locked');
  if (event.internal) classNames.push('is-internal');
  return classNames;
}

/**
 * A day of a holidays layer is tinted in the layer's colour. Its name is not drawn as an event: it
 * is written at the top of the cell, beside the day's number (see `dayCellContent`).
 */
function holidayTint(event: CalendarEvent, color: string, today: string): EventInput {
  return {
    id: `${event.id}:tint`, start: event.startDate, end: addDays(event.endDate, 1), allDay: true,
    display: 'background', backgroundColor: `${color}33`,
    // A holiday that is over is dimmed, like any event.
    classNames: event.endDate < today ? ['holiday-day', 'is-past'] : ['holiday-day'],
  };
}

/** The holidays of each day (YYYY-MM-DD) - every day of a holiday of several days. */
function holidaysByDay(holidays: CalendarEvent[]) {
  const byDay = new Map<string, CalendarEvent[]>();
  for (const holiday of holidays) {
    for (let day = holiday.startDate; day <= holiday.endDate; day = addDays(day, 1)) {
      byDay.set(day, [...(byDay.get(day) ?? []), holiday]);
    }
  }
  return byDay;
}

function toInput(event: CalendarEvent, color: string, today: string, editable: boolean, struck: Set<string>): EventInput {
  const allDay = !event.startTime;
  const classNames = stateClasses(event, event.endDate, today, struck);
  return {
    id: event.id,
    title: event.title,
    allDay,
    start: allDay ? event.startDate : `${event.startDate}T${event.startTime}`,
    // FullCalendar treats the end of an all-day event as exclusive.
    end: allDay ? addDays(event.endDate, 1) : `${event.endDate}T${event.endTime || '23:59'}`,
    backgroundColor: color,
    borderColor: color,
    textColor: textColorOn(color),
    classNames,
    editable,
    extendedProps: { source: event, rank: 1 },
  };
}

export function MonthCalendar({
  units, categories, layers, statuses, colorBy, filters, initialMonth, onMonthChange,
  user, canEditEvent, canCreate, refreshKey, onSelect, onCreate, onMove, onError,
}: Props) {
  // The events currently blocking this user, to refuse a click on a blocked day right away.
  const blockers = useRef<CalendarEvent[]>([]);
  // The holidays in view, written at the top of their days.
  const [holidays, setHolidays] = useState<Map<string, CalendarEvent[]>>(new Map());
  const wrapper = useRef<HTMLDivElement>(null);
  const calendar = useRef<FullCalendar>(null);

  // Print (SharePoint version): the calendar places its events by measuring the screen, so it is
  // laid out again at about the width of a landscape A4 page before printing, and back after.
  // On paper every event of a day is shown: there is no "+1 נוספים" to press.
  const [printing, setPrinting] = useState(false);
  useEffect(() => {
    const layout = (forPrint: boolean) => () => {
      flushSync(() => setPrinting(forPrint));
      wrapper.current?.classList.toggle('month-for-print', forPrint);
      calendar.current?.getApi().updateSize();
    };
    const before = layout(true);
    const after = layout(false);
    window.addEventListener('beforeprint', before);
    window.addEventListener('afterprint', after);
    return () => {
      window.removeEventListener('beforeprint', before);
      window.removeEventListener('afterprint', after);
    };
  }, []);

  // Pressing a holiday's name opens it - and must not also start choosing days for a new event,
  // which the calendar does on the press itself. So the press stops before it reaches the calendar.
  useEffect(() => {
    const element = wrapper.current;
    if (!element) return;
    const stop = (e: Event) => {
      if ((e.target as Element).closest?.('.day-holiday')) e.stopPropagation();
    };
    element.addEventListener('mousedown', stop, true);
    element.addEventListener('touchstart', stop, true);
    return () => {
      element.removeEventListener('mousedown', stop, true);
      element.removeEventListener('touchstart', stop, true);
    };
  }, []);

  const loadEvents = useCallback(
    async ({ start, end }: EventSourceFuncArg) => {
      try {
        const [events, blocking] = await Promise.all([
          fetchEvents(toIsoDate(start), toIsoDate(end), filters),
          // Asked for apart from the filters: a blocked day is blocked whatever is being shown.
          user ? fetchBlockingEvents(toIsoDate(start), toIsoDate(end)) : [],
        ]);
        onError(null);
        const today = toIsoDate(new Date());
        blockers.current = blockersFor(user, units, blocking);
        const struck = new Set(statuses.filter((status) => status.strike).map((status) => status.name));
        setHolidays(holidaysByDay(events.filter((event) => layers.get(event.layerId)?.kind === HOLIDAYS)));

        const inputs = events.flatMap((event) => {
          const category = categories.get(event.categoryId);
          const layer = layers.get(event.layerId);
          if (layer?.kind === HOLIDAYS) return [holidayTint(event, safeColor(layer.color), today)];
          // An event of any other layer looks like any event: in its layer's colour where the others
          // have their unit's, and in its category's when coloured by category.
          const color = safeColor(
            colorBy === 'category' ? category?.color : layer ? layer.color : units.get(event.unitId)?.color,
          );
          return category?.edgesOnly && event.startDate !== event.endDate
            ? edgeInputs(event, color, today, struck)
            : [toInput(event, color, today, canEditEvent(event), struck)];
        });
        // A day with an event of a "colours the day" category (a holiday) is tinted in its colour.
        const tintedDays = events.flatMap((event): EventInput[] => {
          const category = categories.get(event.categoryId);
          if (!category?.colorsDay) return [];
          return [{
            id: `${event.id}:tint`,
            start: event.startDate,
            end: addDays(event.endDate, 1),
            allDay: true,
            display: 'background',
            backgroundColor: safeColor(category.color),
            classNames: ['tinted-day'],
          }];
        });
        const blockedDays = blockers.current.map((event): EventInput => ({
          id: `${event.id}:blocked`,
          start: event.startDate,
          end: addDays(event.endDate, 1),
          allDay: true,
          display: 'background',
          classNames: ['blocked-days'],
        }));
        return [...inputs, ...tintedDays, ...blockedDays];
      } catch (error) {
        onError(error instanceof Error ? error.message : 'טעינת המופעים נכשלה');
        return [];
      }
    },
    // refreshKey is not read, but a new function makes FullCalendar fetch again.
    [units, categories, layers, statuses, colorBy, filters, user, canEditEvent, refreshKey, onError],
  );

  return (
    <div ref={wrapper}>
    <FullCalendar
      ref={calendar}
      plugins={[dayGridPlugin, interactionPlugin]}
      initialView="dayGridMonth"
      initialDate={`${initialMonth}-01`}
      datesSet={({ view }) => onMonthChange(toIsoDate(view.currentStart).slice(0, 7))}
      locale={heLocale}
      direction="rtl"
      firstDay={0}
      // The page scrolls, not the calendar: rows grow to show up to five events a day.
      height="auto"
      weekNumbers
      // The day's number, and the name of a holiday on that day centred beside it.
      dayCellContent={({ date, dayNumberText }) => {
        const names = holidays.get(toIsoDate(date)) ?? [];
        return (
          <>
            {names.length > 0 && (
              <span className="day-holiday">
                {names.map((holiday) => (
                  <button
                    key={holiday.id}
                    type="button"
                    className={holiday.endDate < toIsoDate(new Date()) ? 'is-past' : undefined}
                    title={holiday.title}
                    onClick={() => onSelect(holiday)}
                  >
                    {holiday.title}
                  </button>
                ))}
              </span>
            )}
            {dayNumberText}
          </>
        );
      }}
      // ISO 8601 week numbers. FullCalendar passes the first day of the row, a Sunday.
      weekNumberCalculation={(sunday) => weekNumberOfRow(toIsoDate(sunday))}
      weekNumberFormat={{ week: 'numeric' }}
      headerToolbar={{ start: 'prev,next today', center: 'title', end: '' }}
      dayMaxEvents={dayMaxEventsFor(printing)}
      // Holidays first (rank 0), then as FullCalendar orders by default.
      eventOrder={['rank', 'start', '-duration', 'allDay', 'title']}
      fixedWeekCount={false}
      // Hours are shown in the event card only; the grid stays uncluttered.
      displayEventTime={false}
      // Every event is a filled bar, whether or not it has hours.
      eventDisplay="block"
      events={loadEvents}
      // The marks of an event - changed lately, locked, blocking - stand before (to the right of) its name.
      eventContent={({ event }) => {
        if (event.display === 'background') return true;
        const marks = event.classNames;
        return (
          // The colour is kept here too, for print: light, with a thin strip at the side (styles.css).
          <div className="fc-event-main-frame" style={{ ['--event-color' as string]: event.backgroundColor }}>
            <div className="fc-event-title-container">
              <div className="fc-event-title fc-sticky">
                {marks.includes('is-recent') && <span className="recent-mark" />}
                {marks.includes('is-locked') && <span className="lock-mark" />}
                {marks.includes('is-blocking') && <span className="noentry-mark" />}
                {marks.includes('is-internal') && <span className="internal-mark" />}
                {event.title}
              </div>
            </div>
          </div>
        );
      }}
      eventClick={({ event }) => onSelect(event.extendedProps.source)}
      selectable={canCreate}
      select={({ start, end, view }) => {
        view.calendar.unselect();
        const first = toIsoDate(start);
        const last = addDays(toIsoDate(end), -1);
        const blocker = blockers.current.find((event) => event.startDate <= last && event.endDate >= first);
        if (blocker) {
          const unit = units.get(blocker.unitId)?.name ?? '';
          return onCreate(first, last, `התאריכים חסומים להוספת מופעים בגלל "${blocker.title}" (${unit}).`);
        }
        onCreate(first, last);
      }}
      eventDrop={({ event, revert }) => {
        const source: CalendarEvent = event.extendedProps.source;
        const days = Math.round(
          (Date.parse(event.startStr.slice(0, 10)) - Date.parse(source.startDate)) / 86_400_000,
        );
        onMove(source, addDays(source.startDate, days), addDays(source.endDate, days)).catch(revert);
      }}
      eventResize={({ event, endDelta, revert }) => {
        const source: CalendarEvent = event.extendedProps.source;
        onMove(source, source.startDate, addDays(source.endDate, endDelta.days)).catch(revert);
      }}
    />
    </div>
  );
}
