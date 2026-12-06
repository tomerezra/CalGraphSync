// The full-screen mode of the monthly calendar (SharePoint version, the month view only): everything
// around the calendar is hidden - the header, the filters, the toolbar, the legend, the footer and
// the calendar's own row of arrows, title and "חודש | שבוע" - leaving the calendar and a small
// "✕ יציאה" (with "מסונן" beside it while a filter is on, and the month's name, e.g. "דצמבר 2026").
// An in-page layout (a class on the site's root, styles.css), not the browser's own full screen:
// Esc stays ours (no second, browser-owned exit to keep in step with), and dialogs, the hover card
// and print work as in the normal view.
// Not remembered: every visit opens in the normal view.

/** What a key does in the mode. */
export type FullScreenAction = 'prev' | 'next' | 'exit' | null;

export interface FullScreenKey {
  key: string;
  /** Any of Ctrl, Alt, Meta or Shift held: the key is left to the browser. */
  modified: boolean;
  /** A window (a <dialog>) is open: its keys are its own. */
  dialogOpen: boolean;
  /** The focus is in a field (input, list, text box): the arrows move its caret. */
  typing: boolean;
  /** A "+N" box is open: Esc closes the box first, and only a second Esc leaves the mode. */
  boxOpen: boolean;
}

/**
 * The keys of the mode. The calendar is right-to-left, like its arrow buttons (the earlier month on
 * the right): → is the previous month and ← the next one. Esc leaves the mode.
 */
export function fullScreenAction({ key, modified, dialogOpen, typing, boxOpen }: FullScreenKey): FullScreenAction {
  if (modified || dialogOpen || typing) return null;
  if (key === 'ArrowRight') return 'prev';
  if (key === 'ArrowLeft') return 'next';
  if (key === 'Escape' && !boxOpen) return 'exit';
  return null;
}

/** Whether the focus is somewhere the keys type into. */
export function isTyping(target: EventTarget | null): boolean {
  const element = target as { tagName?: string; isContentEditable?: boolean } | null;
  if (!element || typeof element.tagName !== 'string') return false;
  return ['INPUT', 'TEXTAREA', 'SELECT'].includes(element.tagName.toUpperCase()) || !!element.isContentEditable;
}

/**
 * Whether the mode is on screen: asked for, and still in the month of the monthly calendar (never
 * the week, another view or the settings page). The SharePoint version only.
 */
export function fullScreenShown({ fileOnly, on, view, week, settings }: {
  fileOnly: boolean;
  on: boolean;
  view: string;
  week: string | null;
  settings: boolean;
}): boolean {
  return fileOnly && on && view === 'month' && !week && !settings;
}

/**
 * Whether entering the mode should move the focus to "✕ יציאה": only when it would otherwise be lost
 * - on "⛶ מסך מלא" (now hidden with the calendar's row) or nowhere - never taken from anywhere else.
 */
export function focusLostOnEnter(active: Element | null, body: Element | null): boolean {
  if (!active || active === body) return true;
  return !!active.classList?.contains('fc-fullScreen-button');
}
