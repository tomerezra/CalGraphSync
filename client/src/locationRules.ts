// SharePoint version: the places of the list (see Location) and a category that needs a place
// (Category.needsLocation). Used both by the rules (files/) and by the event form, so the two
// always agree.
import { ADMIN, type CalendarEvent, type Category, type Location, type Unit } from './types.ts';
import { showDate } from './dates.ts';
import { isTopUnit } from './palette.ts';
import { withDescendants } from './files/rules.ts';

/** The refusal of an event of a category that needs a place, with none. */
export const LOCATION_REQUIRED = 'בקטגוריה הזו חובה לבחור מיקום';
/** The refusal of an event at a place of the list without both times (a whole day is not a booking). */
export const LOCATION_NEEDS_HOURS = 'במיקום מהרשימה חובה למלא שעת התחלה ושעת סיום';

type Placed = Pick<CalendarEvent, 'location'> & { locationId?: string };
type Checked = Placed & Pick<CalendarEvent, 'categoryId' | 'unitId' | 'startTime' | 'endTime'> & { layerId?: string };

/** The place of the list the event is booked at, if it is one that still exists. */
export const listedLocation = (locations: Location[], event: { locationId?: string } | null | undefined) =>
  event?.locationId ? locations.find((location) => location.id === event.locationId) : undefined;

/**
 * Whether a save must check that the event has the place its category needs: always for a new
 * event; for a changed one only when its category, place or owner (מסגרת or layer) changed, so an
 * existing event keeps working as it is.
 */
export const locationNeedsCheck = (event: Checked, before?: Checked | null) =>
  !before || before.categoryId !== event.categoryId || before.unitId !== event.unitId || (before.layerId ?? '') !== (event.layerId ?? '')
  || (before.locationId ?? '') !== (event.locationId ?? '') || before.location !== event.location;

/**
 * Why the event's place cannot be saved, or "": a place of the list needs both times; a category
 * that needs a place (when checked, see locationNeedsCheck) needs one of the list or another typed in.
 */
export function locationProblem(categories: Category[], locations: Location[], event: Checked, before?: Checked | null) {
  const listed = listedLocation(locations, event);
  if (listed && (!event.startTime || !event.endTime)) return LOCATION_NEEDS_HOURS;
  if (!locationNeedsCheck(event, before)) return '';
  const category = categories.find((candidate) => candidate.id === event.categoryId);
  return category?.needsLocation === true && !listed && !String(event.location ?? '').trim() ? LOCATION_REQUIRED : '';
}

/** The place chooser's choice for no place (in a category that does not need one). */
export const NO_PLACE = 'ללא מיקום';
/** The place chooser's prompt in a category that needs a place, until one is chosen (not a choice itself). */
export const CHOOSE_PLACE = 'יש לבחור מיקום';

/**
 * The choices of the event form's place chooser, offered in every category (the user's decision,
 * 10.11): first "ללא מיקום" ('') - or, in a category that needs a place, the disabled prompt "יש
 * לבחור מיקום", only while nothing is chosen - then the places of the list, then "אחר" ('other', a
 * place typed in). `choice` is the chooser's value now ('' for none).
 */
export function placeOptions(locations: Pick<Location, 'id' | 'name'>[], required: boolean, choice: string) {
  const first = required
    ? (choice ? [] : [{ value: '', label: CHOOSE_PLACE, disabled: true }])
    : [{ value: '', label: NO_PLACE, disabled: false }];
  return [
    ...first,
    ...locations.map((location) => ({ value: location.id, label: location.name, disabled: false })),
    { value: 'other', label: 'אחר', disabled: false },
  ];
}

/** The places in their order (then by name), as listed everywhere. */
export const byLocationOrder = (locations: Location[]) =>
  [...locations].sort((a, b) => (a.order ?? Infinity) - (b.order ?? Infinity) || a.name.localeCompare(b.name, 'he'));

/**
 * When an event at a place takes it, as one continuous stretch (an event of several days, from its
 * first day's start time to its last day's end time): "YYYY-MM-DDTHH:MM" at both ends. A missing
 * time counts as the whole day.
 */
export const stretchOf = (event: Pick<CalendarEvent, 'startDate' | 'endDate' | 'startTime' | 'endTime'>) => ({
  from: `${event.startDate}T${event.startTime || '00:00'}`,
  to: `${event.endDate}T${event.endTime || '24:00'}`,
});

/** Whether two stretches overlap; one ending just when the other starts does not. */
export const overlaps = (a: { from: string; to: string }, b: { from: string; to: string }) => a.from < b.to && b.from < a.to;

// ---------- who manages the places ----------

type Who = { role: string; unitId: string };

/**
 * Whether the user may manage a place whose responsible מסגרת is `unitId`: an administrator, any
 * existing מסגרת; an editor of a top מסגרת, a מסגרת in their branch (their own included).
 */
export function mayManageLocation(user: Who, units: Unit[], unitId: string) {
  if (!units.some((unit) => unit.id === unitId)) return false;
  if (user.role === ADMIN) return true;
  const own = units.find((unit) => unit.id === user.unitId);
  return !!own && isTopUnit(units, own) && withDescendants(units, [own.id]).has(unitId);
}

/** Whether the user may manage a place already in the list: an administrator always (its מסגרת may be gone). */
export const mayManageExisting = (user: Who, units: Unit[], location: Location) => user.role === ADMIN || mayManageLocation(user, units, location.unitId);

/** Whether the user manages places at all (the "מיקומים" tab): an administrator, or an editor of a top מסגרת. */
export function managesLocations(user: Who | null | undefined, units: Unit[]) {
  if (!user) return false;
  if (user.role === ADMIN) return true;
  const own = units.find((unit) => unit.id === user.unitId);
  return !!own && isTopUnit(units, own);
}


/** What to say before deleting a place: how many events from today on are booked there, and what becomes of them. */
export function deleteLocationWarning(future: number) {
  if (future === 0) return 'למחוק את המיקום?';
  const where = future === 1 ? 'במופע עתידי אחד' : `ב-${future} מופעים עתידיים`;
  return `המיקום נבחר ${where}. אחרי המחיקה שמו יישאר ${future === 1 ? 'בו' : 'בהם'} כמיקום אחר, בלי אישור ובלי בדיקת תפוס. למחוק?`;
}

// ---------- the same place at the same time ----------

/** One event (or pending request) that takes the same place at an overlapping time. */
export interface Clash {
  eventId: string;
  title: string;
  /** Its מסגרת or layer, in words. */
  owner: string;
  startDate: string;
  endDate: string;
  startTime: string;
  endTime: string;
  /** A pending "אישור" request rather than an event of the calendar. */
  pending: boolean;
}

/** When a clash takes the place, in words: "12/03/2031 10:00–12:00", or across days "12/03/2031 10:00 – 13/03/2031 09:00". */
export const clashWhen = (clash: Pick<Clash, 'startDate' | 'endDate' | 'startTime' | 'endTime'>) =>
  clash.startDate === clash.endDate
    ? `${showDate(clash.startDate)} ${clash.startTime}–${clash.endTime}`
    : `${showDate(clash.startDate)} ${clash.startTime} – ${showDate(clash.endDate)} ${clash.endTime}`;

/** One clash in words: '"כותרת" (מסגרת, 12/03/2031 10:00–12:00)', and ", ממתין לאישור" for a request. */
export const clashText = (clash: Clash) => `"${clash.title}" (${clash.owner}, ${clashWhen(clash)}${clash.pending ? ', ממתין לאישור' : ''})`;


// ---------- "לוח מיקומים": the bookings of the places one may look after ----------

/** Why the bookings of a place may not be seen (see mayViewLocation). */
export const LOCATION_VIEW_NOT_ALLOWED = 'רק עורכי המסגרת האחראית על המיקום, עורכי המסגרת העליונה בקבוצה שלה ומנהל מערכת יכולים לצפות בלוח המיקומים';

/**
 * Whether the user may see the bookings of a place ("לוח מיקומים"): an administrator, any; the
 * editors of its responsible מסגרת; the editors of a top מסגרת, the places whose responsible
 * מסגרת is in their branch (see mayManageLocation). Nobody else - not the מסגרות beneath the
 * responsible one, nor another branch, nor a visitor.
 */
export function mayViewLocation(user: Who | null | undefined, units: Unit[], location: Location) {
  if (!user) return false;
  if (user.role === ADMIN) return true;
  if (location.unitId === user.unitId && units.some((unit) => unit.id === user.unitId)) return true;
  return mayManageLocation(user, units, location.unitId);
}

/** The places whose bookings the user may see, in their order ("כל המיקומים שלי"). */
export const viewableLocations = (user: Who | null | undefined, units: Unit[], locations: Location[]) =>
  byLocationOrder(locations.filter((location) => mayViewLocation(user, units, location)));

/**
 * One booking of a place, as "לוח מיקומים" draws it: an event of the calendar at the place, or a
 * pending request that would put an event there (see locationClashes).
 */
export interface Booking {
  /** Unique among the bookings: the event's id, or "request:<id>" for a pending request. */
  key: string;
  /** The event (a request: the event it is about, or would add). */
  eventId: string;
  /** A pending request: its id, who it waits for in words ("ממתין לאישור מסגרת X"), and whether the user may decide it now. */
  requestId?: string;
  waitingFor?: string;
  canDecide?: boolean;
  pending: boolean;
  title: string;
  unitId: string;
  layerId: string;
  locationId: string;
  /** The place's name, as listed now. */
  location: string;
  /** Its מסגרת or layer, in words. */
  owner: string;
  startDate: string;
  endDate: string;
  startTime: string;
  endTime: string;
  /** Another booking (not of the same event) takes the same place at an overlapping time. */
  clash: boolean;
  /** The titles of the bookings it clashes with. */
  clashWith: string[];
}

/**
 * Marks the bookings that clash: the same place at overlapping times (an event of several days
 * as one continuous stretch, see stretchOf; touching ends do not clash), never a booking with
 * another of the same event (an event and a pending change of it). `clashWith`: the titles of the
 * others, for the hover card.
 */
export function markClashes<T extends Pick<Booking, 'eventId' | 'locationId' | 'title' | 'startDate' | 'endDate' | 'startTime' | 'endTime' | 'clash' | 'clashWith'>>(bookings: T[]) {
  for (const booking of bookings) {
    booking.clash = false;
    booking.clashWith = [];
  }
  for (let i = 0; i < bookings.length; i += 1) {
    for (let j = i + 1; j < bookings.length; j += 1) {
      const [a, b] = [bookings[i], bookings[j]];
      if (a.locationId !== b.locationId || a.eventId === b.eventId || !overlaps(stretchOf(a), stretchOf(b))) continue;
      a.clash = true;
      b.clash = true;
      a.clashWith.push(b.title);
      b.clashWith.push(a.title);
    }
  }
  return bookings;
}
