// The "מסגרת" column of the yearly graph (SharePoint version). Pure logic only, so that it can be
// tested; the drawing is in YearTimeline.tsx.
import type { Filters } from './filters.ts';
import type { Unit } from './types.ts';
import { unitTree } from './units.ts';

/** The narrowest and widest the column gets (px); a longer name ends with "…". */
export const LABEL_MIN_WIDTH = 190;
export const LABEL_MAX_WIDTH = 320;
/** The freeze button at the end of a label, with the gap before it (px). */
export const PIN_WIDTH = 24;

/**
 * The units the graph lists under the unit filters, in tree order, whether or not a unit above
 * them is collapsed. `depth` counts from the shallowest of them (0), as the rows are indented.
 * A unit of which only its own events are hidden (`hideOwn`, the "(עצמה)" row) stays as a heading
 * with no bars of its own while a unit beneath it is listed (`headings`), so the units beneath keep
 * their place and the unit's collapse arrow still works; with nothing beneath it listed, it goes.
 */
export function chartUnits(units: Unit[], filters: Pick<Filters, 'units' | 'hideUnits' | 'unitsExact'> & { hideOwn?: string[] }) {
  const tree = unitTree(units);
  const shown = new Set<string>();
  const hidden = new Set<string>();
  for (const { unit } of tree) {
    // With a unit filter, only the chosen units - and, unless the filter is exact, what is beneath them.
    const beneathChosen = !filters.unitsExact && shown.has(unit.parentId);
    // An unticked unit is left out, and unless the filter is exact, so is what is beneath it.
    if (filters.hideUnits.includes(unit.id) || (!filters.unitsExact && hidden.has(unit.parentId))) {
      hidden.add(unit.id);
    } else if (!filters.units.length || filters.units.includes(unit.id) || beneathChosen) {
      shown.add(unit.id);
    }
  }
  // Own events hidden: a heading while something beneath it is listed. Children come after their
  // parent in the tree, so walking it backwards sees them first.
  const own = new Set(filters.hideOwn ?? []);
  const headings = new Set<string>();
  const listedBeneath = new Set<string>();
  for (const { unit } of [...tree].reverse()) {
    if (own.has(unit.id) && shown.has(unit.id)) {
      shown.delete(unit.id);
      if (listedBeneath.has(unit.id)) {
        shown.add(unit.id);
        headings.add(unit.id);
      }
    }
    if (shown.has(unit.id) || listedBeneath.has(unit.id)) listedBeneath.add(unit.parentId);
  }
  const listed = tree.filter(({ unit }) => shown.has(unit.id));
  const minDepth = Math.min(...listed.map((r) => r.depth));
  return { tree, shown, headings, listed: listed.map(({ unit, depth }) => ({ unit, depth: depth - minDepth })) };
}

/** One label of the column: a unit's (indented by `depth`), a layer's or a holidays layer's (bold). */
export interface LabelEntry {
  name: string;
  depth: number;
  icon: boolean;
  bold?: boolean;
}

/**
 * The width of the column (px): enough for the longest label - its indentation (8 + depth * 16),
 * the collapse arrow, the colour square, the icon, the name and the freeze button - between
 * LABEL_MIN_WIDTH and LABEL_MAX_WIDTH. `textWidth` measures a name as drawn.
 */
export function labelColumnWidth(labels: LabelEntry[], textWidth: (text: string, bold: boolean) => number) {
  // Arrow 22, colour square 10 + 6, icon 18 + 6, freeze button PIN_WIDTH, end padding 8, border 1,
  // and 2 to spare for rounding.
  const widest = labels.reduce(
    (max, label) =>
      Math.max(max, 8 + label.depth * 16 + 22 + 16 + (label.icon ? 24 : 0) + textWidth(label.name, !!label.bold) + PIN_WIDTH + 8 + 1 + 2),
    0,
  );
  return Math.min(LABEL_MAX_WIDTH, Math.max(LABEL_MIN_WIDTH, Math.ceil(widest)));
}
