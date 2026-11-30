// SharePoint version, "תעסוקה": the pure part of the occupancy graph (OccupancyGraph.tsx) - where
// things are drawn in a year, where "+" stands, what a drag gives (a handover, an end or a start
// moved, a bar moved to another row), and the words of the plan switch. The rules of what may be
// saved are in occupancyRules.ts (stayChangeProblem), the same ones the site checks on saving.
import { addDays, DAY_MS, israelIsoDate, showTime } from './dates.ts';
import { DRAFT_LETTER, draftOwner, shortDate } from './occupancyRules.ts';
import type { Plan, SiteSettings, Stay, Unit } from './types.ts';

/** Days since the epoch of a YYYY-MM-DD day. */
export const dayNumber = (isoDate: string) => Date.parse(isoDate) / DAY_MS;

/** How many days a stay (or any stretch of days, both ends included) lasts. */
export const daysOf = (stretch: { start: string; end: string }) => dayNumber(stretch.end) - dayNumber(stretch.start) + 1;

/** "61 ימים", "יום אחד". */
export const daysText = (days: number) => (days === 1 ? 'יום אחד' : `${days} ימים`);

/** The year on screen: its first and last day and how many days it has. */
export function yearPeriod(year: number) {
  const from = `${year}-01-01`;
  const to = `${year}-12-31`;
  return { from, to, totalDays: dayNumber(to) - dayNumber(from) + 1 };
}

/**
 * Where a stretch of days is drawn in a period of `totalDays` from `from`: its start and width in
 * percent of the track, cut to the period (null when it is all outside it).
 */
export function spanOf(stretch: { start: string; end: string }, from: string, totalDays: number) {
  const start = Math.max(0, dayNumber(stretch.start) - dayNumber(from));
  const end = Math.min(totalDays - 1, dayNumber(stretch.end) - dayNumber(from));
  if (end < start) return null;
  return { start: (start / totalDays) * 100, width: ((end - start + 1) / totalDays) * 100 };
}

/**
 * The day boundary under the pointer in a right-to-left track (the first day of the year starts at
 * its right edge): the day that starts there, as YYYY-MM-DD (a day past the period at its left edge).
 */
export function boundaryAt(track: { right: number; width: number }, clientX: number, from: string, totalDays: number) {
  const offset = Math.max(0, Math.min(totalDays, Math.round(((track.right - clientX) / track.width) * totalDays)));
  return addDays(from, offset);
}

/** The day under the pointer in a right-to-left track, as YYYY-MM-DD. */
export function dayAt(track: { right: number; width: number }, clientX: number, from: string, totalDays: number) {
  const offset = Math.max(0, Math.min(totalDays - 1, Math.floor(((track.right - clientX) / track.width) * totalDays)));
  return addDays(from, offset);
}

// ---------- a row ----------

/** The stays of one space in a plan, by their first day. */
export const rowStays = (stays: Stay[], plan: Plan, spaceId: string) =>
  stays.filter((stay) => stay.plan === plan && stay.spaceId === spaceId).sort((a, b) => a.start.localeCompare(b.start) || a.end.localeCompare(b.end));

/**
 * Where "+" stands in a row (its stays by their first day): after the last stay, and after any stay
 * followed by a gap (the new stay then fills the gap, up to the next one); in an empty row, one
 * "first stay" spot.
 */
export interface PlusSpot {
  prev: Stay | null;
  next: Stay | null;
}

export function plusSpots(row: Stay[]): PlusSpot[] {
  if (!row.length) return [{ prev: null, next: null }];
  const spots: PlusSpot[] = [];
  row.forEach((stay, index) => {
    const next = row[index + 1];
    if (!next) spots.push({ prev: stay, next: null });
    else if (next.start > addDays(stay.end, 1)) spots.push({ prev: stay, next });
  });
  return spots;
}

/**
 * The first day of a new stay at a "+" spot: the day after the previous stay. Anyone but an
 * administrator never starts before today: when that day has passed (or the row is empty), the
 * user picks the first day (`pickFrom`: the earliest day offered; '' - any day).
 */
export function newStayStart(spot: PlusSpot, today: string, admin: boolean): { start: string | null; pickFrom: string } {
  if (spot.prev) {
    const start = addDays(spot.prev.end, 1);
    if (admin || start >= today) return { start, pickFrom: '' };
    return { start: null, pickFrom: today };
  }
  return { start: null, pickFrom: admin ? '' : today };
}

// ---------- what a drag gives ----------

/** A change made in the graph, before it is confirmed. */
export type Gesture =
  /** The border between `first` and `second` (one right after the other) dragged: `second` starts on `date`. */
  | { type: 'border'; first: string; second: string; date: string }
  | { type: 'end'; id: string; end: string }
  | { type: 'start'; id: string; start: string }
  /** A bar dragged to another row: placed there on these days (`fitted`: filling a gap exactly). */
  | { type: 'move'; id: string; spaceId: string; start: string; end: string; fitted: boolean };

const later = (a: string, b: string) => (a > b ? a : b);
const earlier = (a: string, b: string) => (a < b ? a : b);

/** The handover day of a dragged border, kept between the day after `first` starts and the last day of `second`. */
export const borderDate = (first: Stay, second: Stay, boundary: string) => earlier(later(boundary, addDays(first.start, 1)), second.end);

/** The last day of a dragged end: never before the stay starts, nor into the next stay of the row. */
export function endDate(stay: Stay, row: Stay[], boundary: string) {
  const next = row.find((other) => other.id !== stay.id && other.start > stay.end);
  const end = later(addDays(boundary, -1), stay.start);
  return next ? earlier(end, addDays(next.start, -1)) : end;
}

/** The first day of a dragged start: never after the stay ends, nor into the stay before it in the row. */
export function startDate(stay: Stay, row: Stay[], boundary: string) {
  const prev = row.filter((other) => other.id !== stay.id && other.end < stay.start).pop();
  const start = earlier(boundary, stay.end);
  return prev ? later(start, addDays(prev.end, 1)) : start;
}

/**
 * Where a bar dragged onto another row lands (`row`: that row's stays): filling exactly the gap it
 * was dropped in; or else right after the last stay there, as long as it was; in an empty row, on
 * its own days.
 */
export function movePlacement(stay: Stay, row: Stay[], dropDay: string): { start: string; end: string; fitted: boolean } {
  const others = row.filter((other) => other.id !== stay.id);
  for (let i = 0; i + 1 < others.length; i += 1) {
    const gapStart = addDays(others[i].end, 1);
    const gapEnd = addDays(others[i + 1].start, -1);
    if (gapStart <= gapEnd && dropDay >= gapStart && dropDay <= gapEnd) return { start: gapStart, end: gapEnd, fitted: true };
  }
  if (!others.length) return { start: stay.start, end: stay.end, fitted: false };
  const start = addDays(others.reduce((last, other) => later(last, other.end), others[0].end), 1);
  return { start, end: addDays(start, daysOf(stay) - 1), fitted: false };
}

/** The stays as a gesture would leave them (the preview, and what is checked before "אישור"). */
export function applyGesture(stays: Stay[], gesture: Gesture): { before: Stay; after: Stay }[] {
  const byId = (id: string) => stays.find((stay) => stay.id === id);
  if (gesture.type === 'border') {
    const first = byId(gesture.first);
    const second = byId(gesture.second);
    if (!first || !second) return [];
    return [
      { before: first, after: { ...first, end: addDays(gesture.date, -1) } },
      { before: second, after: { ...second, start: gesture.date } },
    ];
  }
  const stay = byId(gesture.id);
  if (!stay) return [];
  if (gesture.type === 'end') return [{ before: stay, after: { ...stay, end: gesture.end } }];
  if (gesture.type === 'start') return [{ before: stay, after: { ...stay, start: gesture.start } }];
  return [{ before: stay, after: { ...stay, spaceId: gesture.spaceId, start: gesture.start, end: gesture.end } }];
}

// ---------- the plan switch ----------

/** A plan's name in the switch: "מאושרת", "טיוטה א' – מנהל", "טיוטה ב' – <owner>". */
export function planLabel(plan: Plan, settings: Pick<SiteSettings, 'draftOwners'>, units: Unit[]) {
  if (plan === 'approved') return 'מאושרת';
  const owner = draftOwner(settings, units, plan);
  return `טיוטה ${DRAFT_LETTER[plan]} – ${owner ? owner.name : 'מנהל'}`;
}

/** Under a draft in the switch: "ריקה", or when it was last changed ("עודכנה היום 10:42", "עודכנה 28.11"). */
export function planUpdated(stays: Stay[], plan: Plan, now: Date | number = Date.now()) {
  const mine = stays.filter((stay) => stay.plan === plan);
  if (!mine.length) return 'ריקה';
  const latest = mine.reduce((last, stay) => (stay.updatedAt > last ? stay.updatedAt : last), '');
  if (!latest) return '';
  const day = israelIsoDate(latest);
  return day === israelIsoDate(now) ? `עודכנה היום ${showTime(latest)}` : `עודכנה ${shortDate(day)}`;
}
