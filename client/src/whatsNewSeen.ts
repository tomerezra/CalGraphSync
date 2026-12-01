// Whether the "what's new" window is still to be shown in this browser. What is stored is the
// version of the notes (NOTES_VERSION), not the site's version, so a patch that keeps the same notes
// (1.6 -> 1.6.1) does not show them again to whoever already saw or hid them; whoever never did,
// still sees them. Since 1.7 has new notes (NOTES_VERSION '1.7'), values stored as '1.6' or '1.6.1'
// no longer count, so the 1.7 notes show again to everyone.
import { NOTES_VERSION, RELEASE_NOTES } from './version.ts';

/** The notes version not to be shown again (local: "don't show again"; session: closed in this visit). */
export const SEEN_KEY = 'calgraphsync-whats-new';

type Reader = () => Pick<Storage, 'getItem'>;
type Writer = () => Pick<Storage, 'setItem'>;

function read(storage: Reader) {
  try {
    return storage().getItem(SEEN_KEY);
  } catch {
    return null;
  }
}

/** Marks the current notes as seen in the given storage. */
export function writeWhatsNewSeen(storage: Writer) {
  try {
    storage().setItem(SEEN_KEY, NOTES_VERSION);
  } catch {
    // Storage blocked: the window simply shows again next time.
  }
}

/** Whether the current notes are still to be shown (not hidden for good, nor closed in this visit). */
export const whatsNewPending = (local: Reader = () => localStorage, session: Reader = () => sessionStorage) =>
  RELEASE_NOTES.length > 0 && read(local) !== NOTES_VERSION && read(session) !== NOTES_VERSION;
