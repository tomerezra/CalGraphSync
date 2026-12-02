// SharePoint version, "תעסוקה": the pure part of the occupancy graph (OccupancyGraph.tsx) - where
// things are drawn in a year, where "+" stands, what a drag gives (a handover, an end or a start
// moved, a bar moved to another row), and the words of the plan switch. The rules of what may be
// saved are in occupancyRules.ts (stayChangeProblem), the same ones the site checks on saving.
import { addDays, DAY_MS, daysText, israelIsoDate, showDateRange, showTime } from './dates.ts';
import {
  APPROVED, type Comparison, DRAFT_LETTER, draftOwner, EMPTY_DRAFT_APPROVAL, type Hole, isDraft, mayResetDraft, planName, quotedSpace, shortDate,
} from './occupancyRules.ts';
import { ADMIN, type Draft, type Plan, type SiteSettings, type Stay, type Unit } from './types.ts';

/** Days since the epoch of a YYYY-MM-DD day. */
export const dayNumber = (isoDate: string) => Date.parse(isoDate) / DAY_MS;

/** How many days a stay (or any stretch of days, both ends included) lasts. */
export const daysOf = (stretch: { start: string; end: string }) => dayNumber(stretch.end) - dayNumber(stretch.start) + 1;

/** "61 ימים", "יומיים", "יום אחד" - the shared wording of dates.ts. */
export { daysText };

/**
 * Whether the user already chose something in the new-stay bubble: a מסגרת, a length or an end,
 * or a start date they picked themselves (a start that follows the previous stay is not a choice).
 * Then Escape or a press outside asks before closing (DISCARD_QUESTION); otherwise it just closes.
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

/**
 * The day a new-stay bubble stands at, fixed when it opens: where its "+" is - the day after the
 * previous stay, or the first day of the year on screen for "+ שיבוץ ראשון" - within the year
 * `from`..`to`. A date or a length chosen in the bubble later does not move it (user: "פתאום קפץ לי
 * חלון מצד ימין של המסך לצד שמאל של המסך").
 */
export function newStayAnchor(spot: PlusSpot, from: string, to: string): string {
  const day = spot.prev ? addDays(spot.prev.end, 1) : from;
  return day < from ? from : day > to ? to : day;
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

/** A bar dragged to another row would start after the year on screen (no room there this year). */
export const MOVE_PAST_YEAR = (spaceName: string) => `אין מקום ב${quotedSpace(spaceName)} בשנה הזו`;
/** A border or a start dragged so that a stay would start after the year on screen. */
export const START_PAST_YEAR = 'השיבוץ לא יכול להתחיל אחרי סוף השנה';

/**
 * Why a drag may not be kept because a stay would start after `to` (the last day of the year on
 * screen), or "": placing a stay in a later year is done from that year. A stay that starts this
 * year and runs into the next is allowed. Drags only - "+" and typed dates are not limited by it.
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

/** Under a draft in the switch: "ריקה", or when it was last changed ("עודכנה היום 10:42", "עודכנה 28.11"). */
export function planUpdated(stays: Stay[], plan: Plan, now: Date | number = Date.now()) {
  const mine = stays.filter((stay) => stay.plan === plan);
  if (!mine.length) return 'ריקה';
  const latest = mine.reduce((last, stay) => (stay.updatedAt > last ? stay.updatedAt : last), '');
  if (!latest) return '';
  const day = israelIsoDate(latest);
  return day === israelIsoDate(now) ? `עודכנה היום ${showTime(latest)}` : `עודכנה ${shortDate(day)}`;
}

// ---------- the draft's buttons, the compare view and the approve window ----------

/**
 * The buttons of the draft row a user gets: "השוואה למאושרת" - everyone who sees the draft (anyone
 * logged in); "איפוס" and "העתק מהמאושרת" - an administrator and the editors who edit the draft (see
 * mayResetDraft); in draft A, "העתק מטיוטה ב'/ג'" and, in every draft, "אישור טיוטה" - an
 * administrator only. None in the approved plan, nor for a visitor.
 */
export function draftTools(user: { role: string; unitId: string } | null | undefined, units: Unit[], settings: Pick<SiteSettings, 'draftOwners'>, plan: Plan) {
  if (!user || !isDraft(plan)) return { compare: false, reset: false, copyApproved: false, copyFrom: [] as Draft[], approve: false };
  const admin = user.role === ADMIN;
  const owner = mayResetDraft(user, units, settings, plan);
  return { compare: true, reset: owner, copyApproved: owner, copyFrom: (admin && plan === 'A' ? ['B', 'C'] : []) as Draft[], approve: admin };
}

/**
 * Why "אישור טיוטה" is greyed out, as its hover text, or "": an empty draft is not approved (user,
 * "1"; the site refuses it too). Gaps do not grey it out - the approve window lists them.
 */
export const approveBlock = (stays: Stay[], plan: Plan) =>
  (isDraft(plan) && !stays.some((stay) => stay.plan === plan) ? EMPTY_DRAFT_APPROVAL : '');

/** A whole-draft action that asks a confirm line first. */
export type DraftAsk = 'reset' | 'copy' | 'copyB' | 'copyC';

/** The draft another one is copied from, for "העתק מטיוטה ב'/ג'". */
export const askSource = (ask: DraftAsk): Plan => (ask === 'copyB' ? 'B' : ask === 'copyC' ? 'C' : APPROVED);

const countOf = (stays: Stay[], plan: Plan) => stays.filter((stay) => stay.plan === plan).length;

/**
 * The confirm line before a whole-draft action, with how many stays it removes or replaces:
 * "לרוקן את טיוטה ב'? 3 השיבוצים שבה יימחקו מהטיוטה. התוכנית המאושרת לא משתנה."
 */
export function draftAskText(ask: DraftAsk, plan: Draft, stays: Stay[]) {
  const name = planName(plan);
  const count = countOf(stays, plan);
  if (ask === 'reset') {
    return `לרוקן את ${name}? ${count === 1 ? 'השיבוץ האחד שבה יימחק' : `${count} השיבוצים שבה יימחקו`} מהטיוטה. התוכנית המאושרת לא משתנה.`;
  }
  if (ask === 'copy') {
    const removed = !count ? '' : count === 1 ? ' השיבוץ האחד שבה יימחק.' : ` ${count} השיבוצים שבה יימחקו.`;
    return `להחליף את ${name} בעותק של התוכנית המאושרת?${removed}`;
  }
  const source = askSource(ask);
  const copied = countOf(stays, source);
  const size = !copied ? 'ריקה' : copied === 1 ? 'שיבוץ אחד' : `${copied} שיבוצים`;
  const removed = !count ? '' : count === 1 ? ` השיבוץ הנוכחי ב${name} יימחק.` : ` השיבוצים הנוכחיים ב${name} (${count}) יימחקו.`;
  return `${name} תוחלף בעותק של ${planName(source)} (${size}).${removed}`;
}

/**
 * What the page says once a whole-draft action is done; `changed` false - the site found nothing
 * to do (a draft the same as the approved plan, or already a copy of its source).
 */
export function draftDoneText(action: DraftAsk | 'approve', plan: Draft, changed = true) {
  const name = planName(plan);
  if (!changed && action === 'approve') return `${name} זהה לתוכנית המאושרת – לא היה מה לאשר.`;
  if (!changed && action !== 'reset' && action !== 'approve') {
    const source = askSource(action);
    return `${name} כבר זהה ל${source === APPROVED ? 'תוכנית המאושרת' : planName(source)} – לא היה מה להעתיק.`;
  }
  if (action === 'approve') return `${name} אושרה. התוכנית המאושרת והלוח החודשי עודכנו לפיה.`;
  if (action === 'reset') return `${name} רוקנה.`;
  return `${name} הוחלפה בעותק של ${action === 'copy' ? 'התוכנית המאושרת' : planName(askSource(action))}.`;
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

/** The approve window's notes on what approving does. */
export const approveNotes = (plan: Draft) => [
  `התוכנית המאושרת תהיה זהה ל${planName(plan)}, והלוח החודשי והשבועי יתעדכנו לפיה.`,
  'היא לקריאה בלבד, כמו תמיד: שינויים עושים בטיוטה.',
  'הטיוטות האחרות לא משתנות.',
];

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
