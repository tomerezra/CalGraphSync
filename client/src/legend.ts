// The colour legend and the hover card (SharePoint version). Pure logic only, so that it can be
// tested; the drawing is in App.tsx (legend) and HoverCard.tsx (card).
//
// The legend lists only what has events on screen: the units, layers and categories of the events
// a view draws in the period it shows (after the filters). Days that block an editor are loaded
// apart from the filters and add nothing.
import { DAY_MS, RANGE_DASH, showWeekdayDate } from './dates.ts';
import { timeLabel } from './listView.ts';
import { type CalendarEvent, type Category, type ColorBy, HOLIDAYS, type Layer, type Unit } from './types.ts';
import { unitTree } from './units.ts';
import { deletedOwner } from './orphans.ts';
import { audienceMark } from './audience.ts';

/** The ids of what has events on screen. */
export interface OnScreen {
  units: Set<string>;
  layers: Set<string>;
  categories: Set<string>;
}

export const NOTHING_ON_SCREEN: OnScreen = { units: new Set(), layers: new Set(), categories: new Set() };

/** The shortest event, in days (its first and last day both counted), drawn as "תחילת"/"סיום". */
export const EDGES_MIN_DAYS = 4;

/** How many calendar days an event touches, its first and last day included (endDate is inclusive). */
export function eventDays(event: Pick<CalendarEvent, 'startDate' | 'endDate'>) {
  const day = (iso: string) => {
    const [y, m, d] = iso.split('-').map(Number);
    return Date.UTC(y, m - 1, d) / DAY_MS;
  };
  return Math.round(day(event.endDate) - day(event.startDate)) + 1;
}

/**
 * Whether the month view draws an event as two markers, "תחילת …" on its first day and "סיום …" on
 * its last, instead of a bar: only an event of a "first and last day only" category that lasts
 * EDGES_MIN_DAYS days or more. The hours of a timed event do not matter, only the days it touches.
 * The list, the hover card and the yearly graph always show the whole event.
 */
export function drawnAsEdges(event: Pick<CalendarEvent, 'startDate' | 'endDate'>, category: Pick<Category, 'edgesOnly'> | undefined) {
  return !!category?.edgesOnly && eventDays(event) >= EDGES_MIN_DAYS;
}

/**
 * What the events drawn between `from` and `to` (YYYY-MM-DD, both inclusive) stand for: every event
 * that runs on any of those days. In the month view, an event drawn as "תחילת"/"סיום" markers (see
 * drawnAsEdges) also counts on the days between them: it is listed in the week column of every week
 * it runs in (weekColumn.ts).
 */
export function onScreen(events: CalendarEvent[], from: string, to: string): OnScreen {
  const result: OnScreen = { units: new Set(), layers: new Set(), categories: new Set() };
  for (const event of events) {
    if (event.endDate < from || event.startDate > to) continue;
    if (event.layerId) result.layers.add(event.layerId);
    else if (event.unitId) result.units.add(event.unitId);
    // A holiday has no category.
    if (event.categoryId) result.categories.add(event.categoryId);
  }
  return result;
}

const sameSet = (a: Set<string>, b: Set<string>) => a.size === b.size && [...a].every((id) => b.has(id));

export const sameOnScreen = (a: OnScreen, b: OnScreen) =>
  sameSet(a.units, b.units) && sameSet(a.layers, b.layers) && sameSet(a.categories, b.categories);

/**
 * The first row of the legend: the layers, then the units (in tree order, `units` already so) or
 * the categories (as listed). Coloured by category, an events layer's colour is not in use: only
 * the holidays layers are listed.
 */
export function legendItems(
  shown: OnScreen,
  colorBy: ColorBy,
  lists: { units: Unit[]; categories: Category[]; layers: Layer[] },
): { layers: Layer[]; items: (Unit | Category)[] } {
  const layers = lists.layers.filter((layer) => shown.layers.has(layer.id) && (colorBy === 'unit' || layer.kind === HOLIDAYS));
  const items =
    colorBy === 'unit'
      ? lists.units.filter((unit) => shown.units.has(unit.id))
      : lists.categories.filter((category) => shown.categories.has(category.id));
  return { layers, items };
}

/** A unit beneath a second-level entry, in the list shown when the mouse is over the entry. */
export interface FamilySub {
  unit: Unit;
  /** 0 for a unit on the third level, 1 for one beneath it, and so on. */
  indent: number;
}

/** A unit on the second level, inside its top unit's card. */
export interface FamilyEntry {
  unit: Unit;
  /** The units beneath it that have events on screen (or beneath them), in tree order. */
  subs: FamilySub[];
  /** Whether it opens a list when the mouse is over it (drawn with a small "▾"). */
  hasList: boolean;
}

/**
 * One card of the legend: a top unit (its header) and the units on the second level beneath it -
 * or, collapsed (another branch than the viewer's, SharePoint version), the top unit alone, with
 * every unit beneath it that is shown in one list under its header.
 */
export interface FamilyCard {
  unit: Unit;
  /** None when collapsed. */
  entries: FamilyEntry[];
  /** Another branch than the viewer's: the header alone, opening `list`. */
  collapsed: boolean;
  /** Collapsed: the units beneath the top unit that are shown, from the second level down (indent 0) in tree order. */
  list: FamilySub[];
}

/** The top unit of `unitId`'s branch (the unit itself, for a top unit); null for none or a unit that is not there. */
export function ownTopOf(units: Unit[], unitId: string | null | undefined): string | null {
  if (!unitId) return null;
  let top: string | null = null;
  for (const { unit, depth } of unitTree(units)) {
    if (depth === 0) top = unit.id;
    if (unit.id === unitId) return top;
  }
  return null;
}

/**
 * The first row of the legend when coloured by unit: the layers with events on screen (their card
 * comes first), then one card per top unit, in tree order. A card, an entry or a unit in an
 * entry's list is there when it or any unit beneath it has events on screen.
 *
 * `ownTopId` (SharePoint version, user, 18.11): the top unit of the viewer's branch - its card is
 * as above, and every other card is collapsed (the header alone, with its units in one list; see
 * FamilyCard); null - every card collapsed (a viewer without a unit). Not given: no card collapsed.
 */
export function legendFamilies(
  shown: OnScreen, units: Unit[], layers: Layer[], ownTopId?: string | null,
): { layers: Layer[]; cards: FamilyCard[] } {
  const tree = unitTree(units);
  // The unit above each one, as the tree places it (a unit whose parent is missing is a top unit).
  const parentOf = new Map<string, string>();
  const path: string[] = [];
  for (const { unit, depth } of tree) {
    path.length = depth;
    parentOf.set(unit.id, depth > 0 ? path[depth - 1] : '');
    path.push(unit.id);
  }
  const used = new Set<string>();
  for (const { unit } of tree) {
    if (!shown.units.has(unit.id)) continue;
    for (let id = unit.id; id && !used.has(id); id = parentOf.get(id) ?? '') used.add(id);
  }

  const cards: FamilyCard[] = [];
  for (const { unit, depth } of tree) {
    if (!used.has(unit.id)) continue;
    if (depth === 0) cards.push({ unit, entries: [], collapsed: ownTopId !== undefined && unit.id !== ownTopId, list: [] });
    else if (cards[cards.length - 1].collapsed) cards[cards.length - 1].list.push({ unit, indent: depth - 1 });
    else if (depth === 1) cards[cards.length - 1].entries.push({ unit, subs: [], hasList: false });
    else {
      const entries = cards[cards.length - 1].entries;
      const entry = entries[entries.length - 1];
      entry.subs.push({ unit, indent: depth - 2 });
      entry.hasList = true;
    }
  }
  return { layers: layers.filter((layer) => shown.layers.has(layer.id)), cards };
}

/** The grey words under the legend ('week': the week of the monthly calendar). */
export function legendHint(view: 'month' | 'week' | 'list' | 'year', colorBy: ColorBy = 'unit') {
  const when = view === 'month' ? 'בחודש הזה' : view === 'week' ? 'בשבוע הזה' : 'בתקופה המוצגת';
  if (colorBy === 'category') return `מוצגות רק קטגוריות שיש להן מופעים ${when}`;
  return `מוצגות רק מסגרות שיש להן, או למסגרות שמתחתן, מופעים ${when}`;
}

/**
 * The small picture drawn on an event: its layer's for an event of a layer, otherwise its own
 * unit's (not one inherited from the units above); "" for none.
 */
export function eventIcon(event: CalendarEvent, lookups: { units: Map<string, Unit>; layers: Map<string, Layer> }) {
  if (event.layerId) return lookups.layers.get(event.layerId)?.icon ?? '';
  return lookups.units.get(event.unitId)?.icon ?? '';
}

export interface CardMark {
  /** The class of the mark drawn on events (styles.css). */
  className: string;
  label: string;
}

/** What the hover card of an event says. */
export interface CardContent {
  owner: {
    /** The unit's path from the top, or the layer's name. The last part is shown bold. */
    parts: string[];
    /** "שכבה" for an event of an events layer. */
    prefix: string;
    color: string;
    swatch: 'unit' | 'layer' | 'holiday';
    /** The picture of the event's own unit or of its layer; "" for none. */
    icon: string;
  };
  title: string;
  dates: string;
  /** "כל היום" or the hours; absent for a holiday. */
  time?: string;
  /** Absent for a holiday, or when the category is unknown. */
  category?: string;
  marks: CardMark[];
}

/** "יום ג׳, 03/11/2026"; for several days "יום ג׳, 03/11/2026 – יום ה׳, 05/11/2026". */
export function cardDates(startDate: string, endDate: string) {
  if (startDate === endDate) return showWeekdayDate(startDate);
  return `${showWeekdayDate(startDate)}${RANGE_DASH}${showWeekdayDate(endDate)}`;
}

/** The names of the units from the top down to this one. */
function pathParts(units: Map<string, Unit>, id: string) {
  const names: string[] = [];
  const seen = new Set<string>();
  for (let unit = units.get(id); unit && !seen.has(unit.id); unit = units.get(unit.parentId)) {
    seen.add(unit.id);
    names.unshift(unit.name);
  }
  return names;
}

/**
 * The hover card of an event (the whole event, also for the "תחילת"/"סיום" markers of a "first and
 * last day only" category). `recent` says whether it was changed in the last `recentDays` days.
 */
export function cardContent(
  event: CalendarEvent,
  lookups: { units: Map<string, Unit>; categories: Map<string, Category>; layers: Map<string, Layer> },
  recent: { recent: boolean; recentDays: number },
): CardContent {
  const layer = lookups.layers.get(event.layerId);
  const dates = cardDates(event.startDate, event.endDate);
  const icon = eventIcon(event, lookups);
  if (layer?.kind === HOLIDAYS) {
    return { owner: { parts: [layer.name], prefix: '', color: layer.color, swatch: 'holiday', icon }, title: event.title, dates, marks: [] };
  }
  const deleted = deletedOwner(event, lookups.units, lookups.layers);
  const owner: CardContent['owner'] = layer
    ? { parts: [layer.name], prefix: 'שכבה', color: layer.color, swatch: 'layer', icon }
    : { parts: deleted ? [deleted] : pathParts(lookups.units, event.unitId), prefix: '', color: lookups.units.get(event.unitId)?.color ?? '', swatch: 'unit', icon };
  const marks: CardMark[] = [];
  if (event.locked) marks.push({ className: 'lock-mark', label: 'נעול על ידי מנהל מערכת' });
  if (event.blockedUnits) marks.push({ className: 'noentry-mark', label: 'חוסם הוספת מופעים' });
  // "מקומי" or "משותף" (SharePoint version; "פנימי" in the server version) - see audienceMark.
  const audience = audienceMark(event, lookups.units);
  if (audience) marks.push(audience);
  if (recent.recent) marks.push({ className: 'recent-mark', label: `שונה ב-${recent.recentDays} הימים האחרונים` });
  return {
    owner,
    title: event.title,
    dates,
    time: timeLabel(event),
    category: lookups.categories.get(event.categoryId)?.name,
    marks,
  };
}
