// SharePoint version, "תעסוקה" in the monthly and weekly calendar: the stays of the APPROVED plan
// are shown there read-only, as pseudo-events of a fixed pseudo-category "תעסוקה" (one colour, an administrator's choice,
// whatever "צבע לפי" is), drawn like a category with "רק תחילה וסיום" (see drawnAsEdges): a stay of
// EDGES_MIN_DAYS days or more is "תחילת …"/"סיום …" in the month, listed in the week column of every
// week it runs in, and one bar in the week view; a shorter one is a normal bar. Drafts never reach
// the calendar. "תעסוקה" is never printed. The list, the search, the Excel and Outlook exports and
// the "מופעים" graph read the events only, so stays are never in them. Pure logic only, so that it can be tested; the drawing is
// in MonthCalendar.tsx and the details in StayDetails.tsx.
import { filterParams, type Filters } from './filters.ts';
import { unitFilterOf } from './files/filters.ts';
import { type CalendarEvent, type Category, type Space, type Stay, type Unit } from './types.ts';
import { quotedSpace, spaceNameOf, stayUnitName } from './occupancyRules.ts';
import { type LongForm, longFormDisplay } from './weekView.ts';
import type { OnScreen } from './legend.ts';

/**
 * The pseudo-category of the stays: never stored as a category, in the category filter and the
 * legend; its name is fixed and it is never deleted. Only its colour can be chosen, by an
 * administrator in the categories tab (`settings.occupancyColor`).
 */
export const OCCUPANCY_CATEGORY_ID = 'C-OCCUPANCY';
/** The default colour of the stays in the calendar (the occupancy colours stay in the occupancy graph). */
export const OCCUPANCY_COLOR = '#546577';
export const OCCUPANCY_CATEGORY: Category = {
  id: OCCUPANCY_CATEGORY_ID, name: 'תעסוקה', color: OCCUPANCY_COLOR, edgesOnly: true, colorsDay: false,
};

/** "תעסוקה" in the colour an administrator chose (`settings.occupancyColor`), or the default. */
export const occupancyCategory = (color?: string): Category => (color ? { ...OCCUPANCY_CATEGORY, color } : OCCUPANCY_CATEGORY);

/** The categories the calendar's filter and legend offer: the site's, then "תעסוקה" (in its chosen colour). */
export const withOccupancyCategory = (categories: Category[], color?: string) => [...categories, occupancyCategory(color)];

/** A stay drawn in the calendar: a read-only event that carries its stay. */
export interface StayEvent extends CalendarEvent {
  stay: Stay;
  unitName: string;
  spaceName: string;
}

/** Whether an event is a stay (anything else, a missing one too, is not). */
export const isStayEvent = (event: CalendarEvent | null | undefined): event is StayEvent =>
  !!event && typeof event === 'object' && 'stay' in event && !!(event as StayEvent).stay;


/** "גדוד 11 ב'צפון'" - the drawing adds "תחילת"/"סיום" before it. */
export const stayTitle = (unitName: string, spaceName: string) => `${unitName} ב${quotedSpace(spaceName)}`;

/** One stay as a pseudo-event (its id "stay:<the stay's id>"; nothing about it can be changed from the calendar). */
export function stayEvent(stay: Stay, units: Unit[], spaces: Space[]): StayEvent {
  const unitName = stayUnitName(stay, units);
  const spaceName = spaceNameOf(spaces, stay.spaceId);
  return {
    id: `stay:${stay.id}`,
    title: stayTitle(unitName, spaceName),
    startDate: stay.start,
    endDate: stay.end,
    startTime: '',
    endTime: '',
    unitId: stay.unitId,
    layerId: '',
    categoryId: OCCUPANCY_CATEGORY_ID,
    location: '',
    description: '',
    status: '',
    showInGraph: false,
    blockedUnits: '',
    locked: false,
    internal: false,
    audience: '',
    createdBy: '',
    createdAt: '',
    // No "שונה לאחרונה" mark: the plan's changes are not the calendar's.
    updatedBy: '',
    updatedAt: '',
    version: stay.version,
    stay,
    unitName,
    spaceName,
  };
}

/**
 * The stays the calendar shows between `from` and `to` (YYYY-MM-DD, both inclusive): the approved
 * plan's only, that pass the filters on screen - the מסגרת filter by the placed מסגרת, and the
 * category filter by "תעסוקה". The status filter does not apply (a stay has no status). The search
 * text does not look at stays: while it filters, no stay is shown. Two parts of a stay split at 31.12
 * are one item (see joinedAcrossYears).
 */
export function stayEvents(stays: Stay[], units: Unit[], spaces: Space[], filters: Filters, from: string, to: string): StayEvent[] {
  if (filters.q.trim()) return [];
  if (filters.categories.length && !filters.categories.includes(OCCUPANCY_CATEGORY_ID)) return [];
  if (filters.hideCategories.includes(OCCUPANCY_CATEGORY_ID)) return [];
  const unitShown = unitFilterOf(units, filterParams(filters));
  return joinedAcrossYears(stays.filter((stay) => stay.plan === 'approved'))
    .filter((parts) => parts[parts.length - 1].end >= from && parts[0].start <= to && unitShown(parts[0].unitId))
    .sort(([a], [b]) => a.start.localeCompare(b.start) || a.id.localeCompare(b.id))
    .map((parts) => joinedEvent(parts, units, spaces));
}

/**
 * The stays as the calendar shows them (user, 6.12, "2": "כששני חלקים צמודים באותו מרחב ובאותה
 * מסגרת, הלוח החודשי יחבר אותם לתצוגה אחת"): a stay that ends on 31.12 and one that starts on 1.1 of
 * the next year, in the same plan, space and מסגרת, are one item (each item a list of its parts, in
 * order). The stays themselves, the occupancy graph and every other place keep them apart.
 */
export function joinedAcrossYears(stays: Stay[]): Stay[][] {
  const key = (stay: Stay, start: string) => `${stay.plan}|${stay.spaceId}|${stay.unitId}|${start}`;
  const byStart = new Map<string, Stay>();
  for (const stay of stays) if (!byStart.has(key(stay, stay.start))) byStart.set(key(stay, stay.start), stay);
  const nextOf = (stay: Stay) => {
    if (!/^\d{4}-12-31$/.test(stay.end)) return undefined;
    const next = byStart.get(key(stay, `${Number(stay.end.slice(0, 4)) + 1}-01-01`));
    return next && next !== stay ? next : undefined;
  };
  const followed = new Set<Stay>();
  for (const stay of stays) {
    const next = nextOf(stay);
    if (next) followed.add(next);
  }
  const items: Stay[][] = [];
  for (const stay of stays) {
    if (followed.has(stay)) continue;
    const parts = [stay];
    for (let next = nextOf(stay); next && !parts.includes(next); next = nextOf(next)) parts.push(next);
    items.push(parts);
  }
  return items;
}

/**
 * One calendar item of a stay's parts (see joinedAcrossYears): from the first part's start to the
 * last part's end; it carries the first part (its id, its version, and the stay "פתח בתעסוקה" opens).
 */
function joinedEvent(parts: Stay[], units: Unit[], spaces: Space[]): StayEvent {
  const event = stayEvent(parts[0], units, spaces);
  return parts.length > 1 ? { ...event, endDate: parts[parts.length - 1].end } : event;
}

/**
 * Print: the stays are never on paper, whatever the filter shows (user, 3.12: a month with many
 * stays was shrunk to an empty-looking grid). The drawing of a stay in the calendar: hidden while
 * printing; otherwise its long form's (`form`, see longFormDisplay) or a plain bar.
 */
export const stayDisplay = (form: LongForm | undefined, inWeek: boolean, printing: boolean) =>
  (printing ? 'none' : form ? longFormDisplay(form, inWeek) : 'block');

/** Before and after printing: every loaded stay is hidden, or shown again as its view draws it. */
export function showStays(
  events: { extendedProps: { source?: CalendarEvent; longForm?: LongForm }; setProp: (name: string, value: string) => void }[],
  inWeek: boolean,
  printing: boolean,
) {
  for (const event of events) {
    const { source, longForm } = event.extendedProps;
    if (source && isStayEvent(source)) event.setProp('display', stayDisplay(longForm, inWeek, printing));
  }
}

/** What the legend explains while printing: no "תעסוקה", as no stay is printed. */
export function printedOnScreen(shown: OnScreen, printing: boolean): OnScreen {
  if (!printing || !shown.categories.has(OCCUPANCY_CATEGORY_ID)) return shown;
  const categories = new Set(shown.categories);
  categories.delete(OCCUPANCY_CATEGORY_ID);
  return { ...shown, categories };
}

/** The words of a stay's details window (StayDetails.tsx). */
export const STAY_DETAILS_NOTE = 'שינויים בשיבוצים עושים בטיוטה, בגרף השנתי בתצוגת "תעסוקה".';
export const OPEN_IN_OCCUPANCY = 'פתח בתעסוקה';

/** The hover card of an event in the calendar: a stay's has no "שעה" line (a stay is whole days); a real event's is kept. */
export const calendarCard = <T extends { time?: string }>(event: CalendarEvent, content: T): T =>
  (isStayEvent(event) ? { ...content, time: undefined } : content);
