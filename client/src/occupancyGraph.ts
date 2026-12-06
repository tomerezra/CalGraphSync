// SharePoint version, "תעסוקה": the pure part of the occupancy graph (OccupancyGraph.tsx) - where
// things are drawn in a year, where "+" stands, what a drag gives (a handover, an end or a start
// moved, a bar moved to another row), and the words of the plan switch. The rules of what may be
// saved are in occupancyRules.ts (stayChangeProblem), the same ones the site checks on saving.
import { addDays, DAY_MS, daysText, israelIsoDate, showDateRange, showTime } from './dates.ts';
import {
  APPROVED, type Comparison, COPIED_READ_ONLY, crossesYear, daysOverlap, DRAFT_LETTER, draftOwner, EMPTY_DRAFT_APPROVAL, EMPTY_DRAFT_YEAR, END_BEFORE_START, END_REQUIRED, type Hole, inPlanYear, isDraft,
  isPermissionProblem, mayResetDraft, type Merge, placeableUnits, planName, quotedSpace, shortDate, type SkippedStay, spaceNameOf, stayChangeProblem, stayUnitName, yearEndOf,
} from './occupancyRules.ts';
import { classificationAllows } from './locationRules.ts';
import { unitTree } from './units.ts';
import { ADMIN, type Draft, type Plan, type SiteSettings, type Space, type Stay, type Unit } from './types.ts';

/** Days since the epoch of a YYYY-MM-DD day. */
export const dayNumber = (isoDate: string) => Date.parse(isoDate) / DAY_MS;

/** How many days a stay (or any stretch of days, both ends included) lasts. */
export const daysOf = (stretch: { start: string; end: string }) => dayNumber(stretch.end) - dayNumber(stretch.start) + 1;

/** "61 ימים", "יומיים", "יום אחד" - the shared wording of dates.ts. */
export { daysText };

/**
 * Whether the user already chose something in the new-stay window: a מסגרת, a length or an end,
 * or a start date they picked themselves (a start that follows the previous stay is not a choice).
 * Then Escape or a click on the dimmed page asks before closing (DISCARD_QUESTION); otherwise it just closes.
 */
export function newStayChosen(b: { start: string; pickFrom: string | null; unitId: string; length: string; end: string }) {
  return !!(b.unitId || b.length || b.end || (b.pickFrom !== null && b.start));
}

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
  /**
   * A gap that opens the year on screen (its previous stay is in an earlier year, see plusPlace): the
   * new stay starts on this day, 1.1, not right after `prev` (and `prev` is then null).
   */
  from?: string;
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
  if (spot.prev || spot.from) {
    const start = spot.from ?? addDays(spot.prev!.end, 1);
    if (admin || start >= today) return { start, pickFrom: '' };
    return { start: null, pickFrom: today };
  }
  return { start: null, pickFrom: admin ? '' : today };
}

/** A gap narrower than this on screen (px) gets the small round "+" above the row's edge (a 22px "+" and its 3px offset, with a little room). */
export const PLUS_FIT = 28;

/**
 * Where the "+" of a spot with a previous stay stands in the year `from`..`to`: the first day of the
 * gap (`startDay`), how many of its days are on screen, and whether the gap is too narrow on screen
 * (`trackWidth` px for `totalDays`) for the "+" inside it - then it floats over the gap's middle
 * (`middle`, days from `from`). A gap that starts in an earlier year and runs into this one (the
 * gap at 1.1, see holes) has its "+" on 1.1 (`opensYear`). null when the gap is not in the year on screen.
 */
export function plusPlace(spot: PlusSpot, from: string, to: string, totalDays: number, trackWidth: number) {
  if (!spot.prev) return null;
  let startDay = addDays(spot.prev.end, 1);
  const opensYear = startDay < from && !!spot.next && spot.next.start > from;
  if (opensYear) startDay = from;
  if (startDay < from || startDay > to) return null;
  const lastDay = spot.next ? earlier(addDays(spot.next.start, -1), to) : to;
  const days = daysOf({ start: startDay, end: lastDay });
  const offset = dayNumber(startDay) - dayNumber(from);
  const narrow = trackWidth > 0 && (days / totalDays) * trackWidth < PLUS_FIT;
  return { startDay, days, narrow, middle: offset + days / 2, opensYear };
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

/** The first day of the year of `date`. */
const yearStartOf = (date: string) => `${date.slice(0, 4)}-01-01`;

/**
 * The handover day of a dragged border, kept between the day after `first` starts and the last day of
 * `second` - and so that neither runs into another year (a drag stops at 31.12): `first` ends by 31.12
 * of its year, `second` starts no earlier than 1.1 of its year (a stay that already crosses the year,
 * from before the years were separated, is left to the rules to refuse).
 */
export function borderDate(first: Stay, second: Stay, boundary: string) {
  let date = earlier(later(boundary, addDays(first.start, 1)), second.end);
  if (!crossesYear(first)) date = earlier(date, addDays(yearEndOf(first.start), 1));
  if (!crossesYear(second)) date = later(date, yearStartOf(second.end));
  return date;
}

/** The last day of a dragged end: never before the stay starts, nor into the next stay of the row, nor past 31.12 of its year. */
export function endDate(stay: Stay, row: Stay[], boundary: string) {
  const next = row.find((other) => other.id !== stay.id && other.start > stay.end);
  const end = earlier(later(addDays(boundary, -1), stay.start), yearEndOf(stay.start));
  return next ? earlier(end, addDays(next.start, -1)) : end;
}

/** The first day of a dragged start: never after the stay ends, nor into the stay before it in the row, nor before 1.1 of its year. */
export function startDate(stay: Stay, row: Stay[], boundary: string) {
  const prev = row.filter((other) => other.id !== stay.id && other.end < stay.start).pop();
  let start = earlier(boundary, stay.end);
  if (!crossesYear(stay)) start = later(start, yearStartOf(stay.end));
  return prev ? later(start, addDays(prev.end, 1)) : start;
}

/**
 * Where a bar dragged onto another row lands (`row`: that row's stays): filling exactly the gap it
 * was dropped in; or else right after the last stay there, as long as it was; in an empty row, on
 * its own days. With the year on screen (`year`): a drop with no stay of that year before it in the
 * row never lands before the year - the free time starts on the later of the year's first day and the
 * day after the stay before it, and runs up to the day before the next stay (filling it), or, with no
 * stay after it, as long as the bar was. An empty row keeps the bar's own days, from the year's first
 * day at the earliest. Wherever it lands, it never runs past 31.12 of the year it starts in (a stay
 * never crosses the year): it is cut there.
 */
export function movePlacement(stay: Stay, row: Stay[], dropDay: string, year?: { from: string; to: string }): { start: string; end: string; fitted: boolean } {
  const placed = placeMoved(stay, row, dropDay, year);
  return { ...placed, end: earlier(placed.end, yearEndOf(placed.start)) };
}

/** Where a moved bar lands before it is cut at the end of its year (see movePlacement). */
function placeMoved(stay: Stay, row: Stay[], dropDay: string, year?: { from: string; to: string }): { start: string; end: string; fitted: boolean } {
  const others = row.filter((other) => other.id !== stay.id).sort((a, b) => (a.start < b.start ? -1 : a.start > b.start ? 1 : 0));
  const length = daysOf(stay);
  if (!others.length) {
    if (year && stay.start < year.from) return { start: year.from, end: addDays(year.from, length - 1), fitted: false };
    return { start: stay.start, end: stay.end, fitted: false };
  }
  if (year && dropDay >= year.from && dropDay <= year.to && !others.some((other) => other.start <= dropDay && other.end >= year.from)) {
    // Every stay that starts before the drop ended before the year; the next one starts after the drop.
    const prev = others.filter((other) => other.start <= dropDay).pop();
    const next = others.find((other) => other.start > dropDay);
    const start = prev ? later(year.from, addDays(prev.end, 1)) : year.from;
    if (next) return { start, end: addDays(next.start, -1), fitted: true };
    return { start, end: addDays(start, length - 1), fitted: false };
  }
  for (let i = 0; i + 1 < others.length; i += 1) {
    const gapStart = addDays(others[i].end, 1);
    const gapEnd = addDays(others[i + 1].start, -1);
    if (gapStart <= gapEnd && dropDay >= gapStart && dropDay <= gapEnd) return { start: gapStart, end: gapEnd, fitted: true };
  }
  const start = addDays(others.reduce((last, other) => later(last, other.end), others[0].end), 1);
  return { start, end: addDays(start, length - 1), fitted: false };
}

/**
 * Whether a gesture changes anything (a drag let go where it started, or an end already at the
 * year's edge, changes nothing: no confirm line opens for it, and no "(היה …)" repeats the same day).
 */
export function gestureChanges(stays: Stay[], gesture: Gesture) {
  return applyGesture(stays, gesture).some(({ before, after }) =>
    before.start !== after.start || before.end !== after.end || before.spaceId !== after.spaceId);
}

/**
 * Whether a press on a centered window (its box `rect`) was on the dimmed page around it - the
 * window's own element is pressed there, not anything inside it (a date field's calendar may hang
 * over the window's edge: a press on it is inside).
 */
export function onBackdrop(rect: { left: number; right: number; top: number; bottom: number }, x: number, y: number, onWindowItself: boolean) {
  return onWindowItself && (x < rect.left || x > rect.right || y < rect.top || y > rect.bottom);
}

/** A bar dragged to another row would start after the year on screen (no room there this year). */
export const MOVE_PAST_YEAR = (spaceName: string) => `אין מקום ב${quotedSpace(spaceName)} בשנה הזו`;
/** A border or a start dragged so that a stay would start after the year on screen. */
export const START_PAST_YEAR = 'השיבוץ לא יכול להתחיל אחרי סוף השנה';

/**
 * Why a drag may not be kept because a stay would start after `to` (the last day of the year on
 * screen), or "": placing a stay in a later year is done from that year. (No stay runs into the next
 * year either: the drags stop at 31.12 - see endDate, borderDate, movePlacement - and the rules refuse
 * it, see CROSSES_YEAR.)
 */
export function pastYearProblem(stays: Stay[], gesture: Gesture, to: string, spaceName: (spaceId: string) => string) {
  if (!applyGesture(stays, gesture).some(({ after }) => after.start > to)) return '';
  return gesture.type === 'move' ? MOVE_PAST_YEAR(spaceName(gesture.spaceId)) : START_PAST_YEAR;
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

/**
 * Under a draft in the switch: "ריקה", or when it was last changed ("עודכנה היום 10:42", "עודכנה 28.11") -
 * with `year`, of the stays of the year on screen only.
 */
export function planUpdated(stays: Stay[], plan: Plan, now: Date | number = Date.now(), year?: number) {
  const ofYear = inPlanYear(year);
  const mine = stays.filter((stay) => stay.plan === plan && ofYear(stay));
  if (!mine.length) return 'ריקה';
  const latest = mine.reduce((last, stay) => (stay.updatedAt > last ? stay.updatedAt : last), '');
  if (!latest) return '';
  const day = israelIsoDate(latest);
  return day === israelIsoDate(now) ? `עודכנה היום ${showTime(latest)}` : `עודכנה ${shortDate(day)}`;
}

// ---------- the draft's buttons, the compare view and the approve window ----------

/**
 * The buttons of the draft row a user gets: "השוואה למאושרת" - everyone who sees the draft (anyone
 * logged in); "איפוס", "העתק מהמאושרת" and the copy from another draft (`copyFrom`: into draft A
 * "שילוב: מטיוטה ב' | מטיוטה ג'"; into B "העתקה: מטיוטה ג'", into C "העתקה: מטיוטה ב'") - an
 * administrator and the editors who edit the draft (see mayResetDraft; draft A is the
 * administrator's); "אישור טיוטה" - an administrator, in draft A only (user: "אישור טיוטה למאושרת,
 * זה רק מהטיוטה של המנהל"). None in the approved plan, nor for a visitor.
 */
export function draftTools(user: { role: string; unitId: string } | null | undefined, units: Unit[], settings: Pick<SiteSettings, 'draftOwners'>, plan: Plan) {
  if (!user || !isDraft(plan)) return { compare: false, reset: false, copyApproved: false, copyFrom: [] as Draft[], approve: false };
  const admin = user.role === ADMIN;
  const owner = mayResetDraft(user, units, settings, plan);
  const others: Draft[] = plan === 'A' ? ['B', 'C'] : plan === 'B' ? ['C'] : ['B'];
  return { compare: true, reset: owner, copyApproved: owner, copyFrom: owner ? others : [], approve: admin && plan === 'A' };
}

/**
 * Why "אישור טיוטה" is greyed out, as its hover text, or "": an empty draft is not approved (user,
 * "1"; the site refuses it too) - with `year`, a draft with no stays in the year on screen. Gaps do
 * not grey it out - the approve window lists them.
 */
export const approveBlock = (stays: Stay[], plan: Plan, year?: number) => {
  const ofYear = inPlanYear(year);
  if (!isDraft(plan) || stays.some((stay) => stay.plan === plan && ofYear(stay))) return '';
  return year === undefined ? EMPTY_DRAFT_APPROVAL : EMPTY_DRAFT_YEAR(year);
};

/** A button or a window's title, with the year it acts on: "אישור טיוטה א' – 2027". */
export const withYear = (text: string, year?: number) => (year === undefined ? text : `${text} – ${year}`);

/** A whole-draft action that asks a confirm line first ("העתק מהמאושרת", "איפוס"). */
export type DraftAsk = 'reset' | 'copy';

const countOf = (stays: Stay[], plan: Plan, year?: number) => {
  const ofYear = inPlanYear(year);
  return stays.filter((stay) => stay.plan === plan && ofYear(stay)).length;
};

/**
 * The confirm line before a whole-draft action, with how many stays it removes or replaces:
 * "לרוקן את טיוטה ב'? 3 השיבוצים שבה יימחקו מהטיוטה. התוכנית המאושרת לא משתנה." With `year` (the year
 * on screen, the only one it acts on): "לרוקן את טיוטה ב' בשנת 2027? 3 השיבוצים שלה ב־2027 יימחקו…".
 */
export function draftAskText(ask: DraftAsk, plan: Draft, stays: Stay[], year?: number) {
  const name = planName(plan);
  const count = countOf(stays, plan, year);
  if (year !== undefined) {
    const gone = count === 1 ? `השיבוץ האחד שלה ב־${year} יימחק` : `${count} השיבוצים שלה ב־${year} יימחקו`;
    if (ask === 'reset') return `לרוקן את ${name} בשנת ${year}? ${gone} מהטיוטה. השנים האחרות והתוכנית המאושרת לא משתנות.`;
    return `להחליף את ${name} בשנת ${year} בעותק של התוכנית המאושרת לשנה הזו?${count ? ` ${gone}.` : ''} השנים האחרות לא משתנות.`;
  }
  if (ask === 'reset') {
    return `לרוקן את ${name}? ${count === 1 ? 'השיבוץ האחד שבה יימחק' : `${count} השיבוצים שבה יימחקו`} מהטיוטה. התוכנית המאושרת לא משתנה.`;
  }
  const removed = !count ? '' : count === 1 ? ' השיבוץ האחד שבה יימחק.' : ` ${count} השיבוצים שבה יימחקו.`;
  return `להחליף את ${name} בעותק של התוכנית המאושרת?${removed}`;
}

/**
 * What the page says once a whole-draft action is done; `changed` false - the site found nothing
 * to do (a draft the same as the approved plan, or already a copy of it). With `year`, the year it acted on.
 */
export function draftDoneText(action: DraftAsk | 'approve', plan: Draft, changed = true, year?: number) {
  const name = planName(plan);
  if (year !== undefined) {
    if (!changed && action === 'approve') return `${name} זהה לתוכנית המאושרת בשנת ${year} – לא היה מה לאשר.`;
    if (!changed && action === 'copy') return `${name} כבר זהה לתוכנית המאושרת בשנת ${year} – לא היה מה להעתיק.`;
    if (action === 'approve') return `${name} לשנת ${year} אושרה. התוכנית המאושרת והלוח החודשי עודכנו לפיה.`;
    if (action === 'reset') return `${name} רוקנה בשנת ${year}.`;
    return `${name} בשנת ${year} הוחלפה בעותק של התוכנית המאושרת.`;
  }
  if (!changed && action === 'approve') return `${name} זהה לתוכנית המאושרת – לא היה מה לאשר.`;
  if (!changed && action === 'copy') return `${name} כבר זהה לתוכנית המאושרת – לא היה מה להעתיק.`;
  if (action === 'approve') return `${name} אושרה. התוכנית המאושרת והלוח החודשי עודכנו לפיה.`;
  if (action === 'reset') return `${name} רוקנה.`;
  return `${name} הוחלפה בעותק של התוכנית המאושרת.`;
}

// ---------- copying another draft's part: the window ----------

/** "שיבוץ אחד", "7 שיבוצים". */
export const staysCount = (count: number) => (count === 1 ? 'שיבוץ אחד' : `${count} שיבוצים`);

/** Into draft A it is a merge ("שילוב"); between B and C a copy ("העתקה"). */
const merging = (to: Draft) => to === 'A';

/**
 * A stay's days in a list: "01.01–31.03" when both days are in `year` (the year on screen), or else
 * in full, so a stay that runs into another year is not misread.
 */
/** A day in a drag tip or a confirm bubble: "31.01" in `year` (the year on screen), "31.01.2028" outside it. */
export const dayIn = (date: string, year: number) => (date.slice(0, 4) === String(year) ? shortDate(date) : `${shortDate(date)}.${date.slice(0, 4)}`);

/** Whether a range starts or ends outside `year`: its tip and bubble then also say how many days it is. */
export const leavesYear = (range: { start: string; end: string }, year: number) =>
  range.start.slice(0, 4) !== String(year) || range.end.slice(0, 4) !== String(year);

/**
 * A range in a drag tip or a confirm bubble: "01.03–31.03" inside `year`; once it starts or ends
 * outside it, the full days with the count: "01.01.2027–31.01.2028 · 396 ימים", so a stay that runs
 * into another year is not mistaken for a month.
 */
export function gestureRange(range: { start: string; end: string }, year: number) {
  return leavesYear(range, year) ? `${rangeDates(range, year)} · ${daysText(daysOf(range))}` : rangeDates(range, year);
}

/** The days of a range alone: "01.03–31.03" inside `year`, else both with their years ("01.12.2026–31.01.2027"). */
export function rangeDates(range: { start: string; end: string }, year: number) {
  const full = (date: string) => `${shortDate(date)}.${date.slice(0, 4)}`;
  return leavesYear(range, year) ? `${full(range.start)}–${full(range.end)}` : `${shortDate(range.start)}–${shortDate(range.end)}`;
}

export function stayRange(stay: { start: string; end: string }, year: number) {
  const inYear = (date: string) => date.slice(0, 4) === String(year);
  return inYear(stay.start) && inYear(stay.end) ? `${shortDate(stay.start)}–${shortDate(stay.end)}` : showDateRange(stay.start, stay.end);
}

/**
 * The copy window's wording, from what the merge would do (see mergePlan, computed from the screen's
 * data); `same` - it would leave the draft as it is (see sameDraft: copied before, and nothing changed
 * since), so there is nothing to copy. With nothing to copy, nothing is said to be replaced (the
 * button is greyed out and the draft does not change); an empty part says so. `admin` - the copies
 * are read-only for the draft's editors, not for the admin. `year` - the year on screen, the only one copied.
 */
export function mergeWindowText(merge: Merge, from: Draft, to: Draft, ownerName: string, same = false, admin = false, year?: number) {
  const source = planName(from);
  const into = planName(to);
  const inYear = year === undefined ? '' : ` ב־${year}`;
  const copies = merge.replaced.filter((stay) => stay.copiedFrom === from);
  const allCopies = copies.length === merge.replaced.length;
  const when = copies.map((stay) => stay.copiedAt ?? '').filter(Boolean).sort().pop();
  const replacedWas = allCopies
    ? `${merge.replaced.length === 1 ? 'שהועתק' : 'שהועתקו'} מ${source}${when ? ` ב־${shortDate(israelIsoDate(when))}` : ''}`
    : `של ${ownerName} ${merge.replaced.length === 1 ? 'שכבר נמצא' : 'שכבר נמצאים'} ב${into}`;
  const added = same ? 0 : merge.added.length;
  const empty = !merge.added.length && !merge.skipped.length;
  return {
    title: withYear(`${merging(to) ? 'שילוב' : 'העתק'} מ${source}`, year),
    what: merging(to)
      ? `נלקחים מ${source} רק השיבוצים של ${ownerName} והמסגרות שמתחתיה${inYear}. שאר ${into} לא משתנה.`
      : `נלקחים מ${source} רק השיבוצים של ${ownerName} והמסגרות שמתחתיה${inYear}. ב${into} הם יסומנו "מ${source}" ויהיו לקריאה בלבד${admin ? ' לעורכי הטיוטה' : ''}.`,
    replaced: merge.replaced.length && added ? `${staysCount(merge.replaced.length)} ${replacedWas}` : '',
    replacedNote: allCopies ? 'ההעתקה הקודמת יוצאת, והחדשה נכנסת במקומה.' : `השיבוצים האלה יוצאים, ואלה של ${source} נכנסים במקומם.`,
    after: empty ? `ב${source} אין שיבוצים של ${ownerName}${inYear} – אין מה להעתיק.`
      : same ? `${into} כבר כוללת את השיבוצים של ${source}${inYear} כמו שהם עכשיו – אין מה להעתיק.`
      : !added ? `אין שיבוץ של ${ownerName}${inYear} שנכנס ל${into} בלי התנגשות.`
        : merge.skipped.length ? 'את מה שלא הועתק אפשר לשבץ ידנית אחרי ההעתקה.' : '',
    button: added ? withYear(`${merging(to) ? 'שילוב' : 'העתקה'} ${staysCount(added)}`, year) : 'אין מה להעתיק',
  };
}

/** Why a stay of the part is not copied: "חופף לגדוד 81" (the space taken), or "גדוד 81 כבר ב'צפון'" (the מסגרת elsewhere). */
export function skipReason({ clash }: SkippedStay, units: Unit[], spaces: Space[]) {
  const name = stayUnitName(clash.stay, units);
  return clash.kind === 'space' ? `חופף ל${name}` : `${name} כבר ב${quotedSpace(spaceNameOf(spaces, clash.stay.spaceId))}`;
}

/** What the page says once a copy from another draft is done (the site's counts); `year` - the year copied. */
export function mergeDoneText(from: Draft, to: Draft, outcome: { changed: boolean; added?: number; skipped?: number }, year?: number) {
  const source = planName(from);
  const inYear = year === undefined ? '' : ` ב־${year}`;
  if (!outcome.changed) return `לא היה מה להעתיק מ${source}${inYear}.`;
  const added = outcome.added ?? 0;
  const skipped = outcome.skipped ?? 0;
  const verb = merging(to) ? (added === 1 ? 'שולב' : 'שולבו') : added === 1 ? 'הועתק' : 'הועתקו';
  const notCopied = skipped ? ` ${skipped === 1 ? 'אחד לא הועתק' : `${skipped} לא הועתקו`} בגלל התנגשות.` : '';
  return `${verb} ${staysCount(added)} מ${source}${inYear}.${notCopied}`;
}

// ---------- the mark of a stay copied from another draft ----------

/**
 * The drafts the stays of a plan were copied from, for the legend above the graph ("מטיוטה ג' – קריאה בלבד";
 * without "קריאה בלבד" in draft A and for the administrator, who may change them).
 */
export function copiedSources(stays: Stay[], plan: Plan, admin = false) {
  if (!isDraft(plan)) return [];
  const found = new Set(stays.filter((stay) => stay.plan === plan && stay.copiedFrom).map((stay) => stay.copiedFrom as Draft));
  return (['B', 'C'] as Draft[]).filter((draft) => found.has(draft)).map((draft) => ({
    draft,
    label: `מ${planName(draft)}${plan === 'A' || admin ? '' : ' – קריאה בלבד'}`,
  }));
}

/**
 * The note in the bubble of a copied stay: for the editors of B and C, read only (see COPIED_READ_ONLY);
 * for the administrator in B and C, "הועתק מטיוטה ג' ב־28.11. אפשר לשנות אותו כאן, אבל העתקה חוזרת
 * מטיוטה ג' תחליף אותו."; in A, "שולב מטיוטה ג' ב־28.11. אפשר לשנות אותו כאן, אבל שילוב חוזר מטיוטה ג' יחליף אותו."
 */
export function copiedNote(stay: Pick<Stay, 'plan' | 'copiedFrom' | 'copiedAt'>, admin = false) {
  if (!stay.copiedFrom) return '';
  if (stay.plan !== 'A' && !admin) return COPIED_READ_ONLY(stay.copiedFrom);
  const source = planName(stay.copiedFrom);
  const when = stay.copiedAt ? ` ב־${shortDate(israelIsoDate(stay.copiedAt))}` : '';
  return stay.plan === 'A'
    ? `שולב מ${source}${when}. אפשר לשנות אותו כאן, אבל שילוב חוזר מ${source} יחליף אותו.`
    : `הועתק מ${source}${when}. אפשר לשנות אותו כאן, אבל העתקה חוזרת מ${source} תחליף אותו.`;
}

// ---------- editing a stay in its bubble ----------

/** What is being edited: the stay's מסגרת and days. */
export interface StayEdit {
  unitId: string;
  start: string;
  end: string;
}

const validDay = (date: string) => /^\d{4}-\d{2}-\d{2}$/.test(date);

/** Whether the edit changes anything. */
export const editChanged = (stay: Pick<Stay, 'unitId' | 'start' | 'end'>, edit: StayEdit) =>
  stay.unitId !== edit.unitId || stay.start !== edit.start || stay.end !== edit.end;

type EditRules = { units: Unit[]; spaces: Space[]; settings: Pick<SiteSettings, 'draftOwners'> };

/**
 * The מסגרות offered in the edit bubble: the stay's own, and those the user may place in the plan
 * that the space lets in (in the order of the tree). One that is elsewhere on a day of the edited
 * days is greyed out, with why ("גדוד 71 כבר ב'מבנה 71' עד 31.03").
 */
export function editUnits(user: { role: string; unitId: string } | null | undefined, rules: EditRules, stays: Stay[], stay: Stay, edit: StayEdit) {
  const space = rules.spaces.find((one) => one.id === stay.spaceId);
  const placeable = placeableUnits(user, rules.units, rules.settings, stay.plan);
  const listed = unitTree(rules.units).map(({ unit }) => unit)
    .filter((unit) => unit.id === stay.unitId || (placeable.has(unit.id) && !!space && classificationAllows(space, unit.id, rules.units)));
  if (!listed.some((unit) => unit.id === stay.unitId)) listed.unshift({ id: stay.unitId, name: stayUnitName(stay, rules.units) } as Unit);
  const days = validDay(edit.start) && validDay(edit.end) && edit.start <= edit.end;
  return listed.map((unit) => {
    const busy = unit.id === edit.unitId || !days ? undefined
      : stays.find((other) => other.plan === stay.plan && other.id !== stay.id && other.unitId === unit.id && daysOverlap(other, edit));
    return {
      id: unit.id,
      name: unit.name,
      busy: busy ? `${unit.name} כבר ב${quotedSpace(spaceNameOf(rules.spaces, busy.spaceId))} עד ${shortDate(busy.end)}` : '',
    };
  });
}

/**
 * Why the edit cannot be saved, or "": the days whole and in order; another stay in the space on
 * those days ("חופף לגדוד 71 (מ־16.05). אפשר עד 15.05."); the מסגרת elsewhere then ("גדוד 72 כבר
 * ב'אולם' 01.01–31.03."); then every rule of a change (see stayChangeProblem - who may, a running
 * stay, the space), the same the site checks on saving.
 */
export function editProblem(
  user: { role: string; unitId: string } | null | undefined, rules: EditRules, stays: Stay[], stay: Stay, edit: StayEdit, today: string,
) {
  if (!validDay(edit.start) || !validDay(edit.end)) return END_REQUIRED;
  if (edit.end < edit.start) return END_BEFORE_START;
  const after = { ...stay, unitId: edit.unitId, start: edit.start, end: edit.end };
  // Who may comes first (the chips offer only what the user may place anyway).
  const rule = stayChangeProblem(user, rules, stays, [{ before: stay, after }], today);
  if (rule && isPermissionProblem(rule)) return rule;
  const others = stays.filter((other) => other.plan === stay.plan && other.id !== stay.id && daysOverlap(other, after))
    .sort((a, b) => a.start.localeCompare(b.start));
  const taken = others.find((other) => other.spaceId === stay.spaceId);
  if (taken) {
    const name = stayUnitName(taken, rules.units);
    return taken.start > edit.start
      ? `חופף ל${name} (מ־${shortDate(taken.start)}). אפשר עד ${shortDate(addDays(taken.start, -1))}.`
      : `חופף ל${name} (עד ${shortDate(taken.end)}). אפשר מ־${shortDate(addDays(taken.end, 1))}.`;
  }
  const elsewhere = others.find((other) => other.unitId === edit.unitId);
  if (elsewhere) {
    return `${stayUnitName(elsewhere, rules.units)} כבר ב${quotedSpace(spaceNameOf(rules.spaces, elsewhere.spaceId))} ${shortDate(elsewhere.start)}–${shortDate(elsewhere.end)}.`;
  }
  return rule;
}

/**
 * Where the stay is shown after it was saved, when not in the year on screen (`from`..`to`): the
 * page then says "השיבוץ נשמר – הוא מופיע בשנת 2028" and stays in its year; "" when it is shown.
 */
export function savedElsewhereText(edit: StayEdit, from: string, to: string) {
  if (edit.start > to) return `השיבוץ נשמר – הוא מופיע בשנת ${edit.start.slice(0, 4)}`;
  if (edit.end < from) return `השיבוץ נשמר – הוא מופיע בשנת ${edit.end.slice(0, 4)}`;
  return '';
}

const counted = (count: number, one: string, many: string) => (!count ? '' : count === 1 ? one : `${count} ${many}`);

/** The summary of a compare, in the words of the list's chips: "4 שינויים: אחד חדש, 2 שונו, אחד נמחק", or that there is none. */
export function compareSummary(comparison: Comparison) {
  const { added, changed, removed } = comparison;
  const total = added.length + changed.length + removed.length;
  if (!total) return 'אין הבדלים מהמאושרת.';
  const parts = [
    counted(added.length, 'אחד חדש', 'חדשים'),
    counted(changed.length, 'אחד שונה', 'שונו'),
    counted(removed.length, 'אחד נמחק', 'נמחקו'),
  ].filter(Boolean);
  return `${total === 1 ? 'שינוי אחד' : `${total} שינויים`}: ${parts.join(', ')}`;
}

/**
 * How the compare view draws a draft (see compareToApproved): the mark of each draft stay that is new
 * ("add", a green frame) or changed ("chg", an orange frame); and in each space, the approved place
 * of a changed stay ("was", dashed grey) and an approved stay the draft has no copy of ("del", a red
 * dashed bar "נמחק").
 */
export function compareView(comparison: Comparison) {
  const marks = new Map<string, 'add' | 'chg'>();
  for (const stay of comparison.added) marks.set(stay.id, 'add');
  for (const { after } of comparison.changed) marks.set(after.id, 'chg');
  const ghosts = [
    ...comparison.changed.map(({ before }) => ({ kind: 'was' as const, stay: before })),
    ...comparison.removed.map((stay) => ({ kind: 'del' as const, stay })),
  ];
  return { marks, ghosts };
}

/**
 * The compare view's labels that would cover each other: a deleted stay ("<מסגרת> · נמחק") over a
 * gap of the same space ("חור – יש למלא לפני אישור") on at least one common day. Both are then drawn
 * in half height, the deleted stay in the upper half of the row and the gap in the lower, so both
 * labels can be read. By stay id and by holeKey.
 */
export function stackedMarks(ghosts: { kind: 'was' | 'del'; stay: Stay }[], gaps: Hole[]) {
  const ghostIds = new Set<string>();
  const gapKeys = new Set<string>();
  for (const ghost of ghosts) {
    if (ghost.kind !== 'del') continue;
    for (const gap of gaps) {
      if (gap.spaceId !== ghost.stay.spaceId || gap.from > ghost.stay.end || gap.to < ghost.stay.start) continue;
      ghostIds.add(ghost.stay.id);
      gapKeys.add(holeKey(gap));
    }
  }
  return { ghostIds, gapKeys };
}

/**
 * One line of the approve window's list of changes: who and where (`lead`), then the days - one
 * range, or the approved range and the draft's (each drawn apart, so the dates keep their order).
 */
export interface ChangeItem {
  kind: 'add' | 'chg' | 'del';
  lead: string;
  ranges: string[];
}

/** A line of the list in words: "גדוד 11 ב'צפון' · <days>", or "גדוד 11: צפון ← דרום, <approved> ← <draft>". */
export const changeItemText = (item: ChangeItem) =>
  (item.kind === 'chg' ? `${item.lead} ${item.ranges.join(' ← ')}` : `${item.lead} · ${item.ranges[0]}`);

/** The approve window's list of changes, new ones first, then changed, then removed, each by date. */
export function changeItems(comparison: Comparison, unitName: (stay: Stay) => string, spaceName: (spaceId: string) => string): ChangeItem[] {
  const byStart = (a: Stay, b: Stay) => a.start.localeCompare(b.start) || a.spaceId.localeCompare(b.spaceId);
  const placed = (kind: 'add' | 'del') => (stay: Stay): ChangeItem =>
    ({ kind, lead: `${unitName(stay)} ב${quotedSpace(spaceName(stay.spaceId))}`, ranges: [showDateRange(stay.start, stay.end)] });
  return [
    ...[...comparison.added].sort(byStart).map(placed('add')),
    ...[...comparison.changed].sort((a, b) => byStart(a.after, b.after)).map(({ before, after }): ChangeItem => ({
      kind: 'chg',
      lead: `${unitName(after)}:${before.spaceId !== after.spaceId ? ` ${spaceName(before.spaceId)} ← ${spaceName(after.spaceId)},` : ''}`,
      ranges: [showDateRange(before.start, before.end), showDateRange(after.start, after.end)],
    })),
    ...[...comparison.removed].sort(byStart).map(placed('del')),
  ];
}

/** The approve window's notes on what approving does; with `year`, of that year only. */
export const approveNotes = (plan: Draft, year?: number) => (year === undefined ? [
  `התוכנית המאושרת תהיה זהה ל${planName(plan)}, והלוח החודשי והשבועי יתעדכנו לפיה.`,
  'היא לקריאה בלבד, כמו תמיד: שינויים עושים בטיוטה.',
  'הטיוטות האחרות לא משתנות.',
] : [
  `התוכנית המאושרת לשנת ${year} תהיה זהה ל${planName(plan)} בשנה הזו, והלוח החודשי והשבועי יתעדכנו לפיה.`,
  'היא לקריאה בלבד, כמו תמיד: שינויים עושים בטיוטה.',
  'השנים האחרות בתוכנית המאושרת, והטיוטות האחרות, לא משתנות.',
]);

/** Why the approve window offers no approval: the draft's gaps, in words, then one line each. */
export function holesText(found: Hole[], spaceName: (spaceId: string) => string) {
  const one = found.length === 1;
  return {
    intro: `יש בטיוטה ${one ? 'חור' : `${found.length} חורים`} בין שיבוצים. ממלאים ${one ? 'אותו' : 'אותם'} ב"+" (או בגרירת קצה), ואז מאשרים.`,
    // Each line: the words, then the days (drawn apart, so the dates keep their order).
    lines: found.map((hole) => ({ lead: `אי אפשר לאשר: ב${quotedSpace(spaceName(hole.spaceId))} חסר`, range: showDateRange(hole.from, hole.to) })),
  };
}

/** The key of a gap's mark in the graph (the approve window's "הצגה בגרף" finds it by this). */
export const holeKey = (hole: Hole) => `${hole.spaceId}:${hole.from}`;
