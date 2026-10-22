// Which details of an event the list view (and its print) shows besides the title and the date,
// which always appear. Each user chooses for themselves; the choice is kept in this browser, per
// user (by id; visitors who are not logged in share one choice). Storage that is blocked, missing
// or holds something unreadable falls back to the defaults.

export type DetailKey = 'time' | 'unit' | 'category' | 'status' | 'location' | 'description' | 'createdBy';

/** In the order they are offered and shown. */
export const DETAILS: { key: DetailKey; label: string }[] = [
  { key: 'time', label: 'שעה' },
  { key: 'unit', label: 'מסגרת' },
  { key: 'category', label: 'קטגוריה' },
  { key: 'status', label: 'סטטוס' },
  { key: 'location', label: 'מיקום' },
  { key: 'description', label: 'תיאור' },
  { key: 'createdBy', label: 'נוסף על ידי' },
];

export const DEFAULT_DETAILS: DetailKey[] = ['time', 'unit', 'category', 'status', 'location'];

const DETAILS_KEY = 'calgraphsync-list-details-';
const known = new Set<string>(DETAILS.map((detail) => detail.key));

const keyFor = (userId: string | null | undefined) => DETAILS_KEY + (userId || 'visitor');

/** The details this browser keeps for the user, in the usual order; the defaults when there is no usable choice. */
export function readDetails(
  userId: string | null | undefined,
  storage: () => Pick<Storage, 'getItem'> = () => localStorage,
): DetailKey[] {
  try {
    const stored = storage().getItem(keyFor(userId));
    if (stored === null) return [...DEFAULT_DETAILS];
    const parsed: unknown = JSON.parse(stored);
    if (!Array.isArray(parsed)) return [...DEFAULT_DETAILS];
    const chosen = new Set(parsed.filter((key): key is DetailKey => typeof key === 'string' && known.has(key)));
    return DETAILS.map((detail) => detail.key).filter((key) => chosen.has(key));
  } catch {
    return [...DEFAULT_DETAILS];
  }
}

/** Keeps the user's choice; when storage is blocked, the choice lasts until the page is closed. */
export function writeDetails(
  userId: string | null | undefined,
  details: DetailKey[],
  storage: () => Pick<Storage, 'setItem'> = () => localStorage,
) {
  try {
    storage().setItem(keyFor(userId), JSON.stringify(details));
  } catch {
    // Nothing more to do: the choice still holds on this page.
  }
}
