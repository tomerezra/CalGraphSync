// Whether the legend ("מקרא") is open on screen (SharePoint version). It starts closed; the toolbar's
// "מקרא" button opens and closes it. Each user's choice is kept in this browser, per user (by id;
// visitors who are not logged in share one choice). Storage that is blocked, missing or holds
// anything else means closed. On paper the legend is always printed, open or closed (styles.css).

const LEGEND_KEY = 'calgraphsync-legend-open-';

const keyFor = (userId: string | null | undefined) => LEGEND_KEY + (userId || 'visitor');

/** Whether this browser keeps the legend open for the user; closed when there is no usable choice. */
export function readLegendOpen(
  userId: string | null | undefined,
  storage: () => Pick<Storage, 'getItem'> = () => localStorage,
): boolean {
  try {
    return storage().getItem(keyFor(userId)) === '1';
  } catch {
    return false;
  }
}

/** Keeps the user's choice; when storage is blocked, the choice lasts until the page is closed. */
export function writeLegendOpen(
  userId: string | null | undefined,
  open: boolean,
  storage: () => Pick<Storage, 'setItem'> = () => localStorage,
) {
  try {
    storage().setItem(keyFor(userId), open ? '1' : '0');
  } catch {
    // Nothing more to do: the choice still holds on this page.
  }
}
