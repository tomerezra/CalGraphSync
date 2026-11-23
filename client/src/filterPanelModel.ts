// The filter panel (SharePoint version, see FilterPanel.tsx): what it shows, as plain data, and
// where and how wide it opens. Pure logic only, so that it can be tested; the מסגרת panel's
// columns are built in filterTree.ts.

/** A box of the panel: all shown (ticked), none shown (clear), or some (a dash). */
export type TriState = 'on' | 'off' | 'mixed';

/** A row of a column: a box and a name; a row may hold an indented block of rows beneath it. */
export interface PanelRow {
  key: string;
  /** The name shown (cut with "…" when it does not fit). */
  label: string;
  /** A muted word after the name, e.g. "(עצמה)". */
  suffix?: string;
  state: TriState;
  onToggle: () => void;
  /** A row that stands for everything in its block (a מסגרת with the ones beneath it). */
  bold?: boolean;
  /** A colour swatch before the name (layers and categories). */
  swatch?: string;
  /** The indented block shown under this row. */
  children?: PanelRow[];
  /** Shown on hover instead of the name (a category's owner, for example). */
  title?: string;
}

/** A column's head: its box, swatch, name and count, and a stripe of its colour on top. */
export interface PanelHead {
  name: string;
  color?: string;
  state: TriState;
  onToggle: () => void;
  shown: number;
  total: number;
}

/** A column of the panel; a column without a head (a plain list) shows its rows only. */
export interface PanelColumn {
  key: string;
  head?: PanelHead;
  rows: PanelRow[];
  /** Shown instead of the rows when there are none. */
  empty?: string;
}

/** A row's full name, shown on hover: the name and its muted word. */
export const rowTitle = (row: Pick<PanelRow, 'label' | 'suffix' | 'title'>) =>
  row.title ?? (row.suffix ? `${row.label} ${row.suffix}` : row.label);

/** The panel's body when it has nothing to list (no columns, or a plain list without items). */
export const NOTHING_TO_LIST = 'אין מה להציג';

/** The panel keeps at least this far from the window's edges. */
export const PANEL_MARGIN = 12;
/** A column of the מסגרת panel; plain lists (layers, categories, statuses) use 190. */
export const GROUP_COLUMN_WIDTH = 210;
export const LIST_COLUMN_WIDTH = 190;
/** Below this a column is "narrow": a smaller font, and the head's count on a line of its own. */
export const NARROW_COLUMN = 140;
/** The panel's padding and the gaps between its columns, together. */
const PANEL_EXTRA = 40;

/**
 * The panel's width for `columns` columns of `columnWidth` in a window `viewport` wide:
 * min(available, max(300, columns * columnWidth + 40)), and whether its columns are narrow.
 */
export function panelLayout(columns: number, columnWidth: number, viewport: number) {
  const available = Math.max(0, viewport - 2 * PANEL_MARGIN);
  const count = Math.max(1, columns);
  const width = Math.min(available, Math.max(300, count * columnWidth + PANEL_EXTRA));
  return { width, narrow: (width - PANEL_EXTRA) / count < NARROW_COLUMN };
}

/** A button's place on the screen (as getBoundingClientRect gives it). */
export interface Anchor {
  left: number;
  right: number;
  bottom: number;
}

/**
 * Where the panel opens: just under its button, starting at the button's start edge (the right
 * edge in a right-to-left page), moved in so it stays inside the window; its height is what is
 * left below the button.
 */
export function panelPosition(anchor: Anchor, width: number, viewport: { width: number; height: number }, rtl = true) {
  const start = rtl ? anchor.right - width : anchor.left;
  const left = Math.max(PANEL_MARGIN, Math.min(start, viewport.width - PANEL_MARGIN - width));
  const top = anchor.bottom + 8;
  return { left, top, maxHeight: Math.max(160, viewport.height - top - PANEL_MARGIN) };
}

/** Added to the summary when nothing at all is shown. */
export const NOTHING_SHOWN = ' - לא יוצג דבר';

/**
 * The summary line at the panel's head, in amber with a warning (`note`) when nothing is shown or
 * chosen (the export picker passes its own note, see NOTHING_EXPORTED in filterLists.ts).
 */
export function summaryLine(text: string, shown: number, total: number, note = NOTHING_SHOWN) {
  const warn = shown === 0 && total > 0;
  return { text: warn ? `${text}${note}` : text, warn };
}

/** "סמן הכל" is idle when all is shown, "נקה הכל" when nothing is. */
export const topButtons = (shown: number, total: number) => ({ selectAll: shown < total, clearAll: shown > 0 });
