import type { EventInput, EventSourceFuncArg } from '@fullcalendar/core';
import heLocale from '@fullcalendar/core/locales/he';
import dayGridPlugin from '@fullcalendar/daygrid';
import interactionPlugin from '@fullcalendar/interaction';
import FullCalendar from '@fullcalendar/react';
import { useCallback, useRef } from 'react';
import { fetchBlockingEvents, fetchEvents } from './api';
import { safeColor, textColorOn } from './colors';
import { addDays, toIsoDate } from './dates';
import type { Filters } from './filters';
import { isRecent } from './RecentChanges';
import type { CalendarEvent, Category, ColorBy, Unit, User } from './types';
import { blockersFor } from './units';

interface Props {
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  colorBy: ColorBy;
  filters: Filters;
  /** The month to open on, YYYY-MM. */
  initialMonth: string;
  onMonthChange: (month: string) => void;
  /** The logged-in user, if any: an editor sees the days blocked for them. */
  user: User | null;
  /** Units whose events the current user may change; empty for a viewer. */
  editableUnits: Set<string>;
  /** Changes whenever events were modified, to make the calendar load them again. */
  refreshKey: number;
  onSelect: (event: CalendarEvent) => void;
  /** A day was clicked, or a range of days dragged over (both dates inclusive). */
  onCreate: (startDate: string, endDate: string) => void;
  /** An event was dragged or stretched. Rejecting puts it back where it was. */
  onMove: (event: CalendarEvent, startDate: string, endDate: string) => Promise<void>;
  /** The user tried to add an event on days blocked for them. */
  onBlocked: (message: string) => void;
  onError: (message: string | null) => void;
}

/**
 * An event of a "first and last day only" category (training courses and the like) is not drawn
 * across all its days: it appears on its first day as "תחילת …" and on its last as "סיום …".
 * The yearly graph still shows it in full.
 */
function edgeInputs(event: CalendarEvent, color: string, today: string): EventInput[] {
  const marker = (suffix: string, label: string, date: string): EventInput => ({
    id: `${event.id}:${suffix}`,
    title: `${label} ${event.title}`,
    allDay: true,
    start: date,
    backgroundColor: color,
    borderColor: color,
    textColor: textColorOn(color),
    classNames: stateClasses(event, date, today),
    // Moved through the event's card, not by dragging one of its two ends.
    editable: false,
    extendedProps: { source: event },
  });
  return [marker('start', 'תחילת', event.startDate), marker('end', 'סיום', event.endDate)];
}

function stateClasses(event: CalendarEvent, lastDay: string, today: string) {
  const classNames = [];
  if (lastDay < today) classNames.push('is-past');
  if (event.status === 'בוטל') classNames.push('is-cancelled');
  // Added or changed lately; the mark goes away by itself once the change is old.
  if (isRecent(event.updatedAt)) classNames.push('is-recent');
  if (event.blockedUnits) classNames.push('is-blocking');
  return classNames;
}

function toInput(event: CalendarEvent, color: string, today: string, editable: boolean): EventInput {
  const allDay = !event.startTime;
  const classNames = stateClasses(event, event.endDate, today);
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
    extendedProps: { source: event },
  };
}

export function MonthCalendar({
  units, categories, colorBy, filters, initialMonth, onMonthChange,
  user, editableUnits, refreshKey, onSelect, onCreate, onMove, onBlocked, onError,
}: Props) {
  // The events currently blocking this user, to refuse a click on a blocked day right away.
  const blockers = useRef<CalendarEvent[]>([]);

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

        const inputs = events.flatMap((event) => {
          const category = categories.get(event.categoryId);
          const color = safeColor(colorBy === 'unit' ? units.get(event.unitId)?.color : category?.color);
          return category?.edgesOnly && event.startDate !== event.endDate
            ? edgeInputs(event, color, today)
            : [toInput(event, color, today, editableUnits.has(event.unitId))];
        });
        const blockedDays = blockers.current.map((event): EventInput => ({
          id: `${event.id}:blocked`,
          start: event.startDate,
          end: addDays(event.endDate, 1),
          allDay: true,
          display: 'background',
          classNames: ['blocked-days'],
        }));
        return [...inputs, ...blockedDays];
      } catch (error) {
        onError(error instanceof Error ? error.message : 'טעינת המופעים נכשלה');
        return [];
      }
    },
    // refreshKey is not read, but a new function makes FullCalendar fetch again.
    [units, categories, colorBy, filters, user, editableUnits, refreshKey, onError],
  );

  return (
    <FullCalendar
      plugins={[dayGridPlugin, interactionPlugin]}
      initialView="dayGridMonth"
      initialDate={`${initialMonth}-01`}
      datesSet={({ view }) => onMonthChange(toIsoDate(view.currentStart).slice(0, 7))}
      locale={heLocale}
      direction="rtl"
      firstDay={0}
      height="100%"
      headerToolbar={{ start: 'prev,next today', center: 'title', end: '' }}
      dayMaxEvents
      fixedWeekCount={false}
      // Hours are shown in the event card only; the grid stays uncluttered.
      displayEventTime={false}
      // Every event is a filled bar, whether or not it has hours.
      eventDisplay="block"
      events={loadEvents}
      eventClick={({ event }) => onSelect(event.extendedProps.source)}
      selectable={editableUnits.size > 0}
      select={({ start, end, view }) => {
        view.calendar.unselect();
        const first = toIsoDate(start);
        const last = addDays(toIsoDate(end), -1);
        const blocker = blockers.current.find((event) => event.startDate <= last && event.endDate >= first);
        if (blocker) {
          const unit = units.get(blocker.unitId)?.name ?? '';
          return onBlocked(`התאריכים חסומים להוספת מופעים בגלל "${blocker.title}" (${unit}).`);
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
  );
}
