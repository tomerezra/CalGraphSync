// Where the "+N נוספים" box of the month view is drawn (SharePoint version). Pressing "+N" in a day
// (or in the week column) opens the cell itself downwards, over the weeks beneath it, listing only
// what did not fit. Pure logic only, so that it can be tested; the drawing is in MonthCalendar.tsx.

/** A box on the screen, in pixels (as getBoundingClientRect gives it). */
export interface Box {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export interface Placement {
  top: number;
  left: number;
  width: number;
  /** The box's height: its content's, or the calendar's when it is taller (`scroll`). */
  height: number;
  /** The content is taller than the calendar: the box takes the calendar's height and scrolls. */
  scroll: boolean;
  /** Opened upwards (the bottom week row). */
  up: boolean;
}

/**
 * Where to draw the box of `height` pixels for the "+N" link `link` of the cell `cell`, within the
 * weeks of the calendar `grid`. As wide as the cell. It starts where "+N" was and runs down over the
 * weeks below; in the bottom row (`lastRow`) it ends at the cell's bottom and runs up instead. A box
 * that would run past the calendar is moved up (down) to stay within it, and one taller than the
 * whole calendar takes its height and scrolls.
 */
export function placeBox(cell: Box, link: Box, grid: Box, height: number, lastRow: boolean): Placement {
  const left = cell.left;
  const width = cell.right - cell.left;
  const room = grid.bottom - grid.top;
  if (height > room) return { top: grid.top, left, width, height: room, scroll: true, up: lastRow };
  const top = lastRow
    ? Math.max(grid.top, cell.bottom - height)
    : Math.max(grid.top, Math.min(link.top, grid.bottom - height));
  return { top, left, width, height, scroll: false, up: lastRow };
}

/**
 * Whether the box hides the top of its own cell (the day's number and its holiday's name), whose
 * bottom is at `topBottom`: then the holiday's name is written in the box's first row.
 */
export const coversCellTop = (placement: Placement, topBottom: number) => placement.top < topBottom;

/**
 * Whether the box reads as its cell grown downwards: opened down, not scrolling, and starting exactly
 * where its "+N" link (`link`) was. Then it has no top border (styles.css, .more-down). A box moved up
 * to stay within the calendar cuts into the cells above, and keeps its border.
 */
export const grewDown = (placement: Placement, link: Box) =>
  !placement.up && !placement.scroll && Math.abs(placement.top - link.top) < 1;
