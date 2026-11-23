// The ticks of the מסגרת filter panel (SharePoint version): the state of a row, a subtree or a
// whole group (a top מסגרת with everything beneath it), what a click on them does, and the counts.
// Pure logic only, so that it can be tested; the lists themselves are kept as unitFilter.ts says.
import type { PanelColumn, PanelRow, TriState } from './filterPanelModel.ts';
import type { Unit } from './types.ts';
import { type AnyUnitFilter, fromOwnHidden, ownHiddenUnits, type UnitFilter } from './unitFilter.ts';
import { unitTree } from './units.ts';

export type { TriState };

/** Whether the items are all shown, none, or some; nothing at all counts as shown. */
export function stateOf(hidden: Set<string>, ids: string[]): TriState {
  const hiddenCount = ids.filter((id) => hidden.has(id)).length;
  return hiddenCount === 0 ? 'on' : hiddenCount === ids.length ? 'off' : 'mixed';
}

/** The מסגרת and every מסגרת beneath it, in tree order; none when it no longer exists. */
export function subtreeIds(units: Unit[], id: string): string[] {
  const tree = unitTree(units);
  const start = tree.findIndex(({ unit }) => unit.id === id);
  if (start < 0) return [];
  const ids = [id];
  for (const { unit, depth } of tree.slice(start + 1)) {
    if (depth <= tree[start].depth) break;
    ids.push(unit.id);
  }
  return ids;
}

/** The bold row of a מסגרת (with everything beneath it), or a group's head: on, off or mixed. */
export const subtreeState = (units: Unit[], filter: AnyUnitFilter, id: string): TriState =>
  stateOf(ownHiddenUnits(units, filter), subtreeIds(units, id));

/** The "(עצמה)" row of a מסגרת, or the row of one with nothing beneath it: its own events only. */
export const ownState = (units: Unit[], filter: AnyUnitFilter, id: string): 'on' | 'off' =>
  ownHiddenUnits(units, filter).has(id) ? 'off' : 'on';

/**
 * A click on a מסגרת's bold row or a group's head: when all of it is shown, all of it is hidden;
 * otherwise (none or some shown) all of it is shown. The result is in the usual form.
 */
export function toggleSubtree(units: Unit[], filter: AnyUnitFilter, id: string): UnitFilter {
  const hidden = ownHiddenUnits(units, filter);
  const ids = subtreeIds(units, id);
  const hide = stateOf(hidden, ids) === 'on';
  for (const item of ids) {
    if (hide) hidden.add(item);
    else hidden.delete(item);
  }
  return fromOwnHidden(units, hidden);
}

/**
 * A click on a "(עצמה)" row (or the row of a מסגרת with nothing beneath it): only its own events.
 * Showing one inside a fully hidden subtree opens that subtree up row by row.
 */
export function toggleOwn(units: Unit[], filter: AnyUnitFilter, id: string): UnitFilter {
  const hidden = ownHiddenUnits(units, filter);
  if (!hidden.delete(id)) hidden.add(id);
  return fromOwnHidden(units, hidden);
}

/** "סמן הכל" (nothing hidden) or "נקה הכל" (every group hidden whole, מסגרות added later too). */
export const setAllUnits = (units: Unit[], show: boolean): UnitFilter =>
  fromOwnHidden(units, new Set(show ? [] : units.map((unit) => unit.id)));

/**
 * How many מסגרות are shown out of how many: each existing מסגרת counts once (its bold row and its
 * "(עצמה)" row are one), and only by its own events. `ids`: within these only (a group's column);
 * ids of מסגרות that no longer exist are not counted.
 */
export function unitCounts(units: Unit[], filter: AnyUnitFilter, ids?: string[]) {
  const hidden = ownHiddenUnits(units, filter);
  const existing = new Set(units.map((unit) => unit.id));
  const counted = (ids ?? units.map((unit) => unit.id)).filter((id) => existing.has(id));
  return { shown: counted.filter((id) => !hidden.has(id)).length, total: counted.length };
}

/** The muted word of a מסגרת's own row, and what a group without מסגרות beneath its top shows. */
export const OWN_WORD = '(עצמה)';
export const NO_UNITS_BENEATH = 'אין מסגרות מתחת';

/** What the boxes of a tree of מסגרות show, and what a click on them does (see treeColumns). */
export interface TreeTicks {
  /** A "(עצמה)" row, or the row of a מסגרת with nothing beneath it. */
  own: (id: string) => 'on' | 'off';
  /** A bold row, or a group's head: the מסגרת with everything beneath it. */
  subtree: (id: string) => TriState;
  toggleOwn: (id: string) => void;
  toggleSubtree: (id: string) => void;
  /** A group's count, within these ids. */
  counts: (ids: string[]) => { shown: number; total: number };
}

/**
 * Columns of a tree of מסגרות: one per top מסגרת (a group), in tree order, in its colour (`units`
 * already carry the colours to show). The head ticks the whole group. A top with מסגרות beneath it
 * starts with its own "(עצמה)" row; a מסגרת with מסגרות beneath it is a bold row that ticks all of
 * it, followed by an indented block of its "(עצמה)" row and the ones beneath it; a מסגרת with
 * nothing beneath it is one row. What the boxes mean is up to `ticks`.
 */
export function treeColumns(units: Unit[], ticks: TreeTicks): PanelColumn[] {
  const tree = unitTree(units);
  // Each מסגרת's children as the tree shows them: the entries one level deeper, up to the next
  // entry at its own level or above.
  const children = new Map<string, Unit[]>();
  const stack: { id: string; depth: number }[] = [];
  for (const { unit, depth } of tree) {
    while (stack.length && stack[stack.length - 1].depth >= depth) stack.pop();
    const parent = stack[stack.length - 1]?.id ?? '';
    children.set(parent, [...(children.get(parent) ?? []), unit]);
    stack.push({ id: unit.id, depth });
  }
  const kids = (id: string) => children.get(id) ?? [];

  const ownRow = (unit: Unit, suffix?: string): PanelRow => ({
    key: suffix ? `${unit.id}:own` : unit.id,
    label: unit.name,
    suffix,
    state: ticks.own(unit.id),
    onToggle: () => ticks.toggleOwn(unit.id),
  });
  const rowsBeneath = (id: string): PanelRow[] =>
    kids(id).map((unit) =>
      kids(unit.id).length
        ? {
          key: `${unit.id}:all`,
          label: unit.name,
          bold: true,
          state: ticks.subtree(unit.id),
          onToggle: () => ticks.toggleSubtree(unit.id),
          children: [ownRow(unit, OWN_WORD), ...rowsBeneath(unit.id)],
        }
        : ownRow(unit),
    );

  return kids('').map((top) => ({
    key: top.id,
    head: {
      name: top.name,
      color: top.color,
      state: ticks.subtree(top.id),
      onToggle: () => ticks.toggleSubtree(top.id),
      ...ticks.counts(subtreeIds(units, top.id)),
    },
    rows: kids(top.id).length ? [ownRow(top, OWN_WORD), ...rowsBeneath(top.id)] : [],
    empty: NO_UNITS_BENEATH,
  }));
}

/**
 * The מסגרת filter panel's columns (see treeColumns): the boxes show the filter, kept in its usual
 * two lists; each click hands `set` the new filter.
 */
export const unitColumns = (units: Unit[], filter: AnyUnitFilter, set: (filter: UnitFilter) => void): PanelColumn[] =>
  treeColumns(units, {
    own: (id) => ownState(units, filter, id),
    subtree: (id) => subtreeState(units, filter, id),
    toggleOwn: (id) => set(toggleOwn(units, filter, id)),
    toggleSubtree: (id) => set(toggleSubtree(units, filter, id)),
    counts: (ids) => unitCounts(units, filter, ids),
  });

/**
 * Exact ticks (the export picker): each row stands for its own מסגרת only, a bold row or a head
 * for all of its block, and nothing cascades to מסגרות added later. `hidden`: the unticked ids;
 * each click hands `set` the new set.
 */
export function exactTicks(units: Unit[], hidden: Set<string>, set: (hidden: Set<string>) => void): TreeTicks {
  const toggle = (ids: string[], hide: boolean) => {
    const next = new Set(hidden);
    for (const id of ids) {
      if (hide) next.add(id);
      else next.delete(id);
    }
    set(next);
  };
  return {
    own: (id) => (hidden.has(id) ? 'off' : 'on'),
    subtree: (id) => stateOf(hidden, subtreeIds(units, id)),
    toggleOwn: (id) => toggle([id], !hidden.has(id)),
    toggleSubtree: (id) => {
      const ids = subtreeIds(units, id);
      toggle(ids, stateOf(hidden, ids) === 'on');
    },
    counts: (ids) => ({ shown: ids.filter((id) => !hidden.has(id)).length, total: ids.length }),
  };
}

/** The panel's summary line: "מוצגות X מתוך Y מסגרות". */
export const unitSummary = (shown: number, total: number) => `מוצגות ${shown} מתוך ${total} מסגרות`;
