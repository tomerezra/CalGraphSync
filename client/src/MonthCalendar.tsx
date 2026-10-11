import type { EventInput, EventSourceFuncArg } from '@fullcalendar/core';
import heLocale from '@fullcalendar/core/locales/he';
import dayGridPlugin from '@fullcalendar/daygrid';
import interactionPlugin from '@fullcalendar/interaction';
import FullCalendar from '@fullcalendar/react';
import { useCallback } from 'react';
import { fetchEvents } from './api';
import { safeColor, textColorOn } from './colors';
import { addDays, toIsoDate } from './dates';
import type { Filters } from './filters';
import { isRecent } from './RecentChanges';
import type { CalendarEvent, Category, ColorBy, Unit } from './types';

interface Props {
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  colorBy: ColorBy;
  filters: Filters;
  /** The month to open on, YYYY-MM. */
  initialMonth: string;
  onMonthChange: (month: string) => void;
  /** Units whose events the current user may change; empty for a viewer. */
  editableUnits: Set<string>;
  /** Changes whenever events were modified, to make the calendar load them again. */
  refreshKey: number;
  onSelect: (event: CalendarEvent) => void;
  /** A day was clicked, or a range of days dragged over (both dates inclusive). */
  onCreate: (startDate: string, endDate: string) => void;
  /** An event was dragged or stretched. Rejecting puts it back where it was. */
  onMove: (event: CalendarEvent, startDate: string, endDate: string) => Promise<void>;
  onError: (message: string | null) => void;
}

function toInput(event: CalendarEvent, color: string, today: string, editable: boolean): EventInput {
  const allDay = !event.startTime;
  const classNames = [];
  if (event.endDate < today) classNames.push('is-past');
  if (event.status === 'בוטל') classNames.push('is-cancelled');
  // Added or changed lately; the mark goes away by itself once the change is old.
  if (isRecent(event.updatedAt)) classNames.push('is-recent');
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
  editableUnits, refreshKey, onSelect, onCreate, onMove, onError,
}: Props) {
  const loadEvents = useCallback(
    async ({ start, end }: EventSourceFuncArg) => {
      try {
        const events = await fetchEvents(toIsoDate(start), toIsoDate(end), filters);
        onError(null);
        const today = toIsoDate(new Date());
        return events.map((event) => {
          const color =
            colorBy === 'unit'
              ? units.get(event.unitId)?.color
              : categories.get(event.categoryId)?.color;
          return toInput(event, safeColor(color), today, editableUnits.has(event.unitId));
        });
      } catch (error) {
        onError(error instanceof Error ? error.message : 'טעינת המופעים נכשלה');
        return [];
      }
    },
    // refreshKey is not read, but a new function makes FullCalendar fetch again.
    [units, categories, colorBy, filters, editableUnits, refreshKey, onError],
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
        onCreate(toIsoDate(start), addDays(toIsoDate(end), -1));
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
