// SharePoint version: "לוח לפי מיקום" - the bookings of the places of the list, week by week
// (GET /locations/bookings). Read only; nothing is changed here.
//
// Who sees a place's bookings: see mayViewLocation (an administrator; the editors of its
// responsible מסגרת; the editors of a top מסגרת, for the places of their branch). What is shown:
// the events at the place - internal ones and every level of "למי מוצג" too, in full, as the busy
// check shows them (the site owner's decision: hiding is in-site only) - and the pending requests
// that would put an event there, the same as the busy check counts (see locationClashes).
import { type Booking, LOCATION_VIEW_NOT_ALLOWED, markClashes, viewableLocations } from '../locationRules.ts';
import { type CalendarEvent, PENDING } from '../types.ts';
import { ADMIN, ApiError, blockerPlace } from './rules.ts';
import { type Context, DELETE, text } from './context.ts';
import { BOOKING_SUBJECTS } from './locations.ts';
import { mayDecide, proposedFrom, waitingText } from './requests.ts';

const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

/**
 * The bookings from `from` to `to` (both days included) at one place (`locationId`) or, without it,
 * at every place the user may see. Each is marked when it clashes with another booking at the same
 * place - looked for among all of that place's bookings, also those outside the dates asked for.
 */
export async function locationBookings(ctx: Context, query: URLSearchParams): Promise<Booking[]> {
  const data = await ctx.data();
  const user = ctx.requireUser(data);
  const from = text(query.get('from'));
  const to = text(query.get('to'));
  if (!ISO_DATE.test(from) || !ISO_DATE.test(to)) throw new ApiError(400, 'חסר טווח תאריכים');
  const locationId = text(query.get('locationId'));
  const mine = viewableLocations(user, data.units, data.locations);
  if (locationId && !data.locations.some((location) => location.id === locationId)) throw new ApiError(404, 'המיקום לא נמצא');
  const shown = locationId ? mine.filter((location) => location.id === locationId) : mine;
  // An administrator with no places yet sees an empty week; anyone else may not look at all.
  if (!shown.length && (locationId || user.role !== ADMIN)) throw new ApiError(403, LOCATION_VIEW_NOT_ALLOWED);
  const names = new Map(shown.map((location) => [location.id, location.name]));

  const bookingOf = (event: CalendarEvent, extra: Partial<Booking> & Pick<Booking, 'key' | 'eventId' | 'pending'>): Booking => ({
    ...extra,
    title: event.title, unitId: event.unitId ?? '', layerId: event.layerId ?? '', locationId: event.locationId!,
    location: names.get(event.locationId!)!, owner: blockerPlace(data, event),
    startDate: event.startDate, endDate: event.endDate || event.startDate, startTime: event.startTime ?? '', endTime: event.endTime ?? '',
    clash: false, clashWith: [],
  });
  const bookings: Booking[] = data.events
    .filter((event) => names.has(event.locationId ?? ''))
    .map((event) => bookingOf(event, { key: event.id, eventId: event.id, pending: false }));
  const proposed = proposedFrom(data);
  for (const request of data.requests) {
    if (request.status !== PENDING || !BOOKING_SUBJECTS.includes(request.subject) || request.action === DELETE) continue;
    const event = proposed(request);
    if (!event || !names.has(event.locationId ?? '')) continue;
    bookings.push(bookingOf(event, {
      key: `request:${request.id}`, eventId: request.targetId, pending: true, requestId: request.id,
      waitingFor: waitingText(request, data), canDecide: mayDecide(user, request, data),
    }));
  }
  return markClashes(bookings).filter((booking) => booking.endDate >= from && booking.startDate <= to);
}
