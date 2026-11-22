// The מסגרת filter (SharePoint version): which מסגרות' own events are hidden, kept as two lists.
// `hideUnits` hides a מסגרת with everything beneath it - מסגרות added there later too; `hideOwn`
// hides only that מסגרת's own events. Pure logic only, so that it can be tested; the event filter
// is in files/filters.ts, the panel's ticks in filterTree.ts.
import type { Unit } from './types.ts';
import { unitTree } from './units.ts';

/** The מסגרת filter as kept in the filters, the address bar and a saved default. */
export interface UnitFilter {
  hideUnits: string[];
  hideOwn: string[];
}

/**
 * The same, as it may still come from an old link or saved default: a list of chosen מסגרות
 * (`units`, from before "everything ticked") and "exact" (from before the "(עצמה)" rows: chosen
 * and hidden מסגרות without the ones beneath them). Neither is ever written again.
 */
export interface AnyUnitFilter {
  units?: string[];
  hideUnits: string[];
  hideOwn?: string[];
  unitsExact?: boolean;
}

/** The ids together with every unit beneath them (by the stored parent, as the event filter does). */
function withBeneath(units: Unit[], ids: string[]) {
  const selected = new Set(ids);
  let grew = true;
  while (grew) {
    grew = false;
    for (const unit of units) {
      if (selected.has(unit.parentId) && !selected.has(unit.id)) {
        selected.add(unit.id);
        grew = true;
      }
    }
  }
  return selected;
}

/**
 * The existing מסגרות whose own events the filter hides - exactly as the event filter
 * (files/filters.ts) hides them, old links and defaults included.
 */
export function ownHiddenUnits(units: Unit[], filter: AnyUnitFilter): Set<string> {
  const exact = !!filter.unitsExact;
  const chosen = filter.units?.length ? (exact ? new Set(filter.units) : withBeneath(units, filter.units)) : null;
  const hidden = exact ? new Set(filter.hideUnits) : withBeneath(units, filter.hideUnits);
  const own = new Set(filter.hideOwn ?? []);
  return new Set(
    units.filter((unit) => (chosen && !chosen.has(unit.id)) || hidden.has(unit.id) || own.has(unit.id)).map((unit) => unit.id),
  );
}

/**
 * The two lists that hide exactly `hidden` (ids of existing מסגרות whose own events are hidden):
 * a מסגרת hidden together with everything beneath it goes into `hideUnits` (the topmost such one
 * only - so מסגרות added beneath it later stay hidden too, and a hidden מסגרת with nothing beneath
 * it is kept the same way); any other hidden מסגרת goes into `hideOwn`. Ids of מסגרות that no
 * longer exist are dropped. Both lists in tree order.
 */
export function fromOwnHidden(units: Unit[], hidden: Set<string>): UnitFilter {
  const tree = unitTree(units);
  const inTree = new Set(tree.map(({ unit }) => unit.id));
  // The parent as the tree shows it: a unit whose parent is missing is at the top.
  const parentOf = (unit: Unit) => (inTree.has(unit.parentId) && unit.parentId !== unit.id ? unit.parentId : '');
  const children = new Map<string, string[]>();
  for (const { unit } of tree) children.set(parentOf(unit), [...(children.get(parentOf(unit)) ?? []), unit.id]);
  // Children come after their parent in the tree, so walking it backwards sees them first.
  const whole = new Set<string>();
  for (const { unit } of [...tree].reverse()) {
    if (hidden.has(unit.id) && (children.get(unit.id) ?? []).every((id) => whole.has(id))) whole.add(unit.id);
  }
  return {
    hideUnits: tree.filter(({ unit }) => whole.has(unit.id) && !whole.has(parentOf(unit))).map(({ unit }) => unit.id),
    hideOwn: tree.filter(({ unit }) => hidden.has(unit.id) && !whole.has(unit.id)).map(({ unit }) => unit.id),
  };
}

/**
 * The filter in its one usual form, hiding the same מסגרות: a fully hidden subtree is kept as its
 * top in `hideUnits`, a hidden מסגרת with nothing beneath it too, and the rest row by row in
 * `hideOwn`. An old link's or default's chosen list and "exact" are worked out into the two lists.
 */
export const normalizeUnitFilter = (units: Unit[], filter: AnyUnitFilter): UnitFilter =>
  fromOwnHidden(units, ownHiddenUnits(units, filter));
