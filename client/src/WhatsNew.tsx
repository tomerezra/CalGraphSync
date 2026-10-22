import { useState } from 'react';
import { Modal } from './Modal';
import { DISPLAY_VERSION, RELEASE_NOTE_GROUPS, RELEASE_NOTES } from './version';

// The version whose notes are not to be shown again, in this browser (its display form, e.g. '1.1').
const SEEN_KEY = 'calgraphsync-whats-new';

function read(storage: () => Storage) {
  try {
    return storage().getItem(SEEN_KEY);
  } catch {
    return null;
  }
}

function write(storage: () => Storage) {
  try {
    storage().setItem(SEEN_KEY, DISPLAY_VERSION);
  } catch {
    // Storage blocked: the window simply shows again next time.
  }
}

/** Whether the notes of this version are still to be shown (not hidden for good, nor closed in this visit). */
export const whatsNewPending = () =>
  RELEASE_NOTES.length > 0 && read(() => localStorage) !== DISPLAY_VERSION && read(() => sessionStorage) !== DISPLAY_VERSION;

/** What changed in this version, shown to editors and administrators after they log in. */
export function WhatsNew({ onClose }: { onClose: () => void }) {
  const [never, setNever] = useState(false);

  function close() {
    // Closed: not again in this visit; "don't show again": not again until the next version.
    write(() => sessionStorage);
    if (never) write(() => localStorage);
    onClose();
  }

  return (
    <Modal open title={`מה חדש בגרסה ${DISPLAY_VERSION}`} onClose={close}>
      <div className="whats-new">
        {RELEASE_NOTE_GROUPS.map((group) => {
          const notes = RELEASE_NOTES.filter((note) => note.group === group);
          if (notes.length === 0) return null;
          return (
            <section key={group}>
              <h3>{group}</h3>
              <ul>
                {notes.map((note) => (
                  <li key={note.title}>
                    <b>{note.title}</b>
                    <p>{note.text}</p>
                  </li>
                ))}
              </ul>
            </section>
          );
        })}
        <p className="field-hint">הפרטים המלאים נמצאים במדריך (הכפתור "?").</p>
        <footer>
          <label className="checkbox">
            <input type="checkbox" checked={never} onChange={(e) => setNever(e.target.checked)} />
            אל תציג יותר
          </label>
          <button type="button" className="primary" onClick={close}>הבנתי</button>
        </footer>
      </div>
    </Modal>
  );
}
