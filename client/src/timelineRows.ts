// The rows of the yearly graph (SharePoint version): which unit rows are drawn, which rows each
// user keeps frozen at the top, and the week row with its marked week. Pure logic only, so that it
// can be tested; the drawing is in YearTimeline.tsx.
import { addDays, DAY_MS, weekNumberOfRow } from './dates.ts';
import type { Unit } from './types.ts';

/**
 * For each unit of the tree, the row its events are drawn in: itself, or its topmost collapsed
 * ancestor. A unit with no row of its own (beneath a collapsed one) maps to that ancestor's row.
 */
export function rowOfUnits(tree: { unit: Unit }[], shown: Set<string>, collapsed: Set<string>) {
  const rowOf = new Map<string, string>();
  for (const { unit } of tree) {
    const parentRow = rowOf.get(unit.parentId);
    const hiddenUnder =
      parentRow !== undefined && (parentRow !== unit.parentId || (collapsed.has(unit.parentId) && shown.has(unit.parentId)))
        ? parentRow
        : null;
    rowOf.set(unit.id, hiddenUnder ?? unit.id);
  }
  return rowOf;
}

// --- Frozen rows -------------------------------------------------------------------------------
// Each user chooses which rows (layers and units, by id) stay at the top of the graph. The choice
// is kept in this browser, per user (visitors who are not logged in share one choice). Storage that
// is blocked, missing or holds something unreadable means nothing is frozen.

const PINS_KEY = 'calgraphsync-year-pins-';
const keyFor = (userId: string | null | undefined) => PINS_KEY + (userId || 'visitor');

/** The ids of the rows this browser keeps frozen for the user; none when there is no usable choice. */
export function readPins(
  userId: string | null | undefined,
  storage: () => Pick<Storage, 'getItem'> = () => localStorage,
): Set<string> {
  try {
    const stored = storage().getItem(keyFor(userId));
    if (stored === null) return new Set();
    const parsed: unknown = JSON.parse(stored);
    if (!Array.isArray(parsed)) return new Set();
    return new Set(parsed.filter((id): id is string => typeof id === 'string' && id !== ''));
  } catch {
    return new Set();
  }
}

/**
 * Freezes the row or lets it scroll again, and keeps the choice. The stored choice is read again
 * first, so another tab's choice is not written back stale. When storage is blocked, the choice
 * lasts until the page is closed (`current` is what this page holds).
 */
export function togglePin(
  userId: string | null | undefined,
  current: Set<string>,
  id: string,
  storage: () => Pick<Storage, 'getItem' | 'setItem'> = () => localStorage,
): Set<string> {
  let base = current;
  try {
    if (storage().getItem(keyFor(userId)) !== null) base = readPins(userId, storage);
  } catch {
    // Blocked: go on with what this page holds.
  }
  const next = new Set(base);
  if (!next.delete(id)) next.add(id);
  try {
    storage().setItem(keyFor(userId), JSON.stringify([...next]));
  } catch {
    // Nothing more to do: the choice still holds on this page.
  }
  return next;
}

/**
 * Splits the rows (in the order given: layers, then units in tree order) into the frozen ones and
 * the rest, each keeping that order. An id that has no row - a unit or layer that no longer
 * exists, is filtered out, or is beneath a collapsed unit - simply freezes nothing.
 */
export function splitPinned<T>(rows: T[], pins: Set<string>, idOf: (row: T) => string) {
  const pinned: T[] = [];
  const rest: T[] = [];
  for (const row of rows) (pins.has(idOf(row)) ? pinned : rest).push(row);
  return { pinned, rest };
}

// --- The week row ------------------------------------------------------------------------------

export interface WeekCell {
  /** The week's Sunday (it may fall before the period): the week's key. */
  sunday: string;
  /** The first day of the week inside the period. */
  start: string;
  /** Days of the week inside the period. */
  days: number;
  number: number;
}

const dayNumber = (isoDate: string) => Date.parse(isoDate) / DAY_MS;

/** The weeks of the period, one per calendar week (Sunday to Saturday), cut where the period begins or ends. */
export function periodWeeks(from: string, to: string): WeekCell[] {
  const weeks: WeekCell[] = [];
  for (let day = from; day <= to; ) {
    const [yy, mm, dd] = day.split('-').map(Number);
    const weekday = new Date(Date.UTC(yy, mm - 1, dd)).getUTCDay();
    const sunday = addDays(day, -weekday);
    const saturday = addDays(day, 6 - weekday);
    const last = saturday < to ? saturday : to;
    weeks.push({ sunday, start: day, days: dayNumber(last) - dayNumber(day) + 1, number: weekNumberOfRow(sunday) });
    day = addDays(last, 1);
  }
  return weeks;
}

/**
 * The number written in a week's cell, "" for none. A week cut short at the edge of the period has
 * no room for it (except in the month view); in the year view, where a week is narrow, only every
 * other week (the odd numbers) has it. Every cell can be clicked all the same.
 */
export function weekLabel(week: WeekCell, zoom: 'year' | 'quarter' | 'month') {
  if (zoom === 'month') return String(week.number);
  if (week.days < 3) return '';
  if (zoom === 'year' && week.number % 2 === 0) return '';
  return String(week.number);
}

/** The marked week after a click on `week`: the same week again unmarks it; another one moves the mark. */
export function toggleWeekMark(current: string | null, week: string) {
  return current === week ? null : week;
}

// --- The month header and its lines (the yearly graph and the occupancy graph) -----------------

const MONTH_NAME = new Intl.DateTimeFormat('he-IL', { month: 'long', timeZone: 'UTC' });

/** A cell of the header row: its text and how many days it spans. */
export interface HeadCell {
  label: string;
  days: number;
}

/** The header cells of the months given (1-12) of a year: each month's Hebrew name and its length. */
export function monthCells(year: number, months: number[]): HeadCell[] {
  return months.map((month) => ({
    label: MONTH_NAME.format(new Date(Date.UTC(year, month - 1, 1))),
    days: new Date(Date.UTC(year, month, 0)).getUTCDate(),
  }));
}

/** The day offsets of the divisions between header cells (none after the last one). */
export function cellBoundaries(cells: Pick<HeadCell, 'days'>[]) {
  const boundaries: number[] = [];
  cells.slice(0, -1).reduce((offset, cell) => {
    boundaries.push(offset + cell.days);
    return offset + cell.days;
  }, 0);
  return boundaries;
}
