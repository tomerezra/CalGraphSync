// "לוח מיקומים" (SharePoint version): a week, hour by hour, of the bookings of the places of the
// list one looks after - the events at the place and the pending requests that would put an event
// there (light diagonal stripes over the full colour, "ממתין לאישור"), each in its מסגרת's colour (a layer's
// event in its layer's), and a booking that clashes with another at the same place marked. Read
// only: no dragging, no adding. Who sees it: see viewableLocations (App shows the view only to them).
// The look follows the mockups the site owner approved (option 1, 9.11; 10.11: the buttons on the
// right as in the other views, the title in the middle, hour rows that fill the screen (the board
// scrolls only when the screen has no room), bookings at the same time side by side with a gap,
// a clash as a red stripe on the box's start edge with the triangle). Not printed: on paper only a
// line that sends one to the month view or the list.
import type { EventInput, EventSourceFuncArg } from '@fullcalendar/core';
import heLocale from '@fullcalendar/core/locales/he';
import timeGridPlugin from '@fullcalendar/timegrid';
import FullCalendar from '@fullcalendar/react';
import { useCallback, useState } from 'react';
import { type Booking, fetchLocationBookings } from './api';
import { safeColor, textColorOn } from './colors';
import { addDays, toIsoDate } from './dates';
import { message } from './helpers';
import { bookingSpan, boxWhen, dayDate, dayName, hasAllDay, hoverWhen, openingDate, slotTime, weekHours, weekLine, weekMonth } from './locationWeek';
import { clashWhen } from './locationRules';
import { Modal } from './Modal';
import type { Layer, Location, Unit } from './types';
import { Chevron } from './YearTimeline';

interface Props {
  /** The places the user may see, in their order (viewableLocations). */
  locations: Location[];
  units: Map<string, Unit>;
  layers: Map<string, Layer>;
  /** YYYY-MM: the month to open on (the current one opens on this week; see openingDate). */
  month: string;
  onMonthChange: (month: string) => void;
  /** Changes whenever events or requests were modified, to load the bookings again. */
  refreshKey: number;
  /** An event of the calendar was clicked: its details. */
  onOpenEvent: (eventId: string) => void;
  /**
   * A pending request was clicked: true when it was opened in the requests window (the user sees
   * it there); false - it is not theirs to see there, and its waiting line is shown here instead.
   */
  onOpenRequest: (requestId: string) => boolean;
  onError: (message: string | null) => void;
}

/** "כל המיקומים שלי": the value of the place chooser for all of them. */
const ALL = '';

/** The small warning triangle of a clash (the mockup's), centred on its line in the marks' shared slot (styles.css). */
function ClashMark() {
  return (
    <span className="clash-mark" aria-hidden="true">
      <svg viewBox="0 0 24 24">
        <path d="M12 2.5 1.5 21h21z" fill="#f2c94c" stroke="#7d4e00" strokeWidth="1.5" strokeLinejoin="round" />
        <path d="M12 9v5.5M12 17.2v.3" stroke="#1f2328" strokeWidth="2.2" strokeLinecap="round" />
      </svg>
    </span>
  );
}

/** The small map pin before a place's name (the mockup's). */
function Pin() {
  return (
    <svg width="10" height="10" viewBox="0 0 24 24" aria-hidden="true">
      <path d="M12 2a7 7 0 0 0-7 7c0 5 7 13 7 13s7-8 7-13a7 7 0 0 0-7-7zm0 9.5A2.5 2.5 0 1 1 12 6.5a2.5 2.5 0 0 1 0 5z" fill="currentColor" />
    </svg>
  );
}

export function LocationView({ locations, units, layers, month, onMonthChange, refreshKey, onOpenEvent, onOpenRequest, onError }: Props) {
  const [placeId, setPlaceId] = useState(ALL);
  // A place no longer one's own (deleted, or moved to another branch): back to all of them.
  const place = placeId !== ALL && locations.some((location) => location.id === placeId) ? placeId : ALL;
  const placeName = locations.find((location) => location.id === place)?.name;
  // The week on screen (its Sunday), and its bookings once loaded.
  const [sunday, setSunday] = useState<string | null>(null);
  const [shown, setShown] = useState<Booking[] | null>(null);
  // A pending request the user does not see in the requests window: who it waits for.
  const [waiting, setWaiting] = useState<Booking | null>(null);
  // The hover card: the booking, and where the pointer came onto its box.
  const [hover, setHover] = useState<{ booking: Booking; x: number; y: number } | null>(null);
  const [calendar, setCalendar] = useState<FullCalendar | null>(null);
  const api = () => calendar?.getApi();

  const colorOf = useCallback(
    (booking: Booking) => safeColor(booking.layerId ? layers.get(booking.layerId)?.color : units.get(booking.unitId)?.color),
    [units, layers],
  );

  const loadBookings = useCallback(
    async ({ start, end }: EventSourceFuncArg): Promise<EventInput[]> => {
      try {
        const bookings = await fetchLocationBookings(toIsoDate(start), addDays(toIsoDate(end), -1), place);
        onError(null);
        setShown(bookings);
        return bookings.map((booking) => {
          const color = colorOf(booking);
          // A pending one: the same full colour, with light diagonal stripes over it (styles.css).
          return {
            id: booking.key,
            title: booking.title,
            ...bookingSpan(booking),
            backgroundColor: color,
            borderColor: 'rgba(0, 0, 0, 0.25)',
            textColor: textColorOn(color),
            classNames: [...(booking.pending ? ['booking-pending'] : []), ...(booking.clash ? ['booking-clash'] : [])],
            extendedProps: { booking },
          };
        });
      } catch (error) {
        onError(message(error, 'טעינת המופעים נכשלה'));
        setShown([]);
        return [];
      }
    },
    // refreshKey is not read, but a new function makes FullCalendar fetch again.
    [place, colorOf, refreshKey, onError],
  );

  // What the colours stand for: only the מסגרות (and layers) of the bookings shown.
  const owners = new Set((shown ?? []).map((booking) => (booking.layerId ? `layer:${booking.layerId}` : booking.unitId)));
  const legend = [
    ...[...units.values()].filter((unit) => owners.has(unit.id)).map((unit) => ({ id: unit.id, name: unit.name, color: safeColor(unit.color) })),
    ...[...layers.values()].filter((layer) => owners.has(`layer:${layer.id}`)).map((layer) => ({ id: layer.id, name: layer.name, color: safeColor(layer.color) })),
  ];
  const week = sunday ? weekLine(sunday) : null;
  // The hours drawn (see weekHours): the rows fill the screen; the board scrolls only when it has no room.
  const hours = sunday ? weekHours(shown ?? [], sunday) : { from: 7, to: 19 };

  return (
    <div className="location-view">
      <p className="print-only location-print-note">כדי להדפיס, עברו לתצוגת חודש או רשימה</p>
      <div className="location-toolbar">
        {/* Right-to-left, as in the other views: "previous" on the right and pointing right, then "next", then "היום". */}
        <div className="yt-nav">
          <button type="button" aria-label="השבוע הקודם" onClick={() => api()?.prev()}><Chevron direction="right" /></button>
          <button type="button" aria-label="השבוע הבא" onClick={() => api()?.next()}><Chevron direction="left" /></button>
          <button type="button" onClick={() => api()?.today()}>היום</button>
        </div>
        <div className="location-heading">
          <h2>לוח מיקומים{placeName ? ` – ${placeName}` : ''}</h2>
          {week && (
            <div className="location-week">
              <b>שבוע {week.number}</b> · {week.range}
            </div>
          )}
        </div>
        <label className="location-place">
          מיקום
          <select value={place} onChange={(e) => setPlaceId(e.target.value)}>
            <option value={ALL}>כל המיקומים שלי</option>
            {locations.map((location) => (
              <option key={location.id} value={location.id}>{location.name}</option>
            ))}
          </select>
        </label>
      </div>
      <div className="location-calendar">
        <FullCalendar
          ref={setCalendar}
          plugins={[timeGridPlugin]}
          initialView="timeGridWeek"
          initialDate={openingDate(month, toIsoDate(new Date()))}
          datesSet={({ view }) => {
            setSunday(toIsoDate(view.currentStart));
            setHover(null);
            // A week across two months: never back to the earlier month by itself (see weekMonth).
            onMonthChange(weekMonth(toIsoDate(view.currentStart), month, toIsoDate(new Date())));
          }}
          locale={heLocale}
          direction="rtl"
          firstDay={0}
          height="100%"
          headerToolbar={false}
          dayHeaderContent={({ date }) => (
            <div className="location-day">
              <span>{dayName(toIsoDate(date))}</span>
              <span className="location-date">{dayDate(toIsoDate(date))}</span>
            </div>
          )}
          // The "כל היום" row only in a week that has bookings for it.
          allDaySlot={hasAllDay(shown ?? [])}
          allDayContent="כל היום"
          slotDuration="01:00:00"
          slotMinTime={slotTime(hours.from)}
          slotMaxTime={slotTime(hours.to)}
          scrollTime={slotTime(hours.from)}
          // The rows grow to fill the height (each at least 48px, styles.css).
          expandRows
          // A box under this height (half an hour, say) shows its title and hours on one line.
          eventShortHeight={36}
          slotLabelFormat={{ hour: '2-digit', minute: '2-digit', hour12: false }}
          // Bookings at the same time side by side, each in its own lane (a gap between them, styles.css).
          slotEventOverlap={false}
          editable={false}
          selectable={false}
          events={loadBookings}
          eventContent={({ event }) => {
            const booking: Booking = event.extendedProps.booking;
            return (
              <div className="booking">
                <div className="booking-title">{booking.clash && <ClashMark />}{booking.title}</div>
                {/* Right after the title. What does not fit in the box whole is left out (styles.css). */}
                {booking.pending && <div className="booking-state">ממתין לאישור</div>}
                <div className="booking-hours">{boxWhen(booking)}</div>
                {/* Under "כל המיקומים שלי": which place. */}
                {place === ALL && <span className="booking-place"><Pin /><span>{booking.location}</span></span>}
              </div>
            );
          }}
          eventMouseEnter={({ event, jsEvent }) => setHover({ booking: event.extendedProps.booking, x: jsEvent.clientX, y: jsEvent.clientY })}
          eventMouseLeave={() => setHover(null)}
          eventClick={({ event }) => {
            const booking: Booking = event.extendedProps.booking;
            setHover(null);
            if (!booking.pending) return onOpenEvent(booking.eventId);
            if (!onOpenRequest(booking.requestId!)) setWaiting(booking);
          }}
        />
        {shown?.length === 0 && <p className="location-empty">אין מופעים במיקום הזה השבוע</p>}
      </div>
      <div className="location-footer">
        <ul className="legend">
          {legend.map((item) => (
            <li key={item.id}>
              <span className="swatch" style={{ background: item.color }} />
              {item.name}
            </li>
          ))}
        </ul>
        {shown?.some((booking) => booking.clash) && (
          <p className="location-clash-note">
            <ClashMark /> <b>התנגשות:</b> שני מופעים באותו מיקום ובאותה שעה
          </p>
        )}
      </div>
      {hover && (
        <div
          className="location-tip"
          role="tooltip"
          // Under the pointer, or above it near the bottom of the window; never past its sides.
          style={{
            top: hover.y + (hover.y > window.innerHeight - 160 ? -12 : 16),
            left: Math.max(8, Math.min(hover.x - 140, window.innerWidth - 300)),
            transform: hover.y > window.innerHeight - 160 ? 'translateY(-100%)' : undefined,
          }}
        >
          <b>{hover.booking.title}</b>
          <div>{hoverWhen(hover.booking)}</div>
          <div>מיקום: {hover.booking.location}</div>
          <div>{hover.booking.layerId ? hover.booking.owner : `מסגרת: ${hover.booking.owner}`}</div>
          {hover.booking.pending && <div>ממתין לאישור</div>}
          {hover.booking.clash && <div className="location-tip-clash">מתנגש עם: {hover.booking.clashWith.join(', ')}</div>}
        </div>
      )}
      {waiting && (
        <Modal open title="בקשה ממתינה לאישור" onClose={() => setWaiting(null)}>
          <div className="booking-waiting">
            <p><b>{waiting.title}</b></p>
            <p>{waiting.owner} · {waiting.location} · {clashWhen(waiting)}</p>
            <p>{waiting.waitingFor}</p>
          </div>
        </Modal>
      )}
    </div>
  );
}
