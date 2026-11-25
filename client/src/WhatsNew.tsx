import { useState } from 'react';
import { Modal } from './Modal';
import { NOTES_VERSION, RELEASE_NOTE_GROUPS, RELEASE_NOTES } from './version';
import { writeWhatsNewSeen } from './whatsNewSeen';

export { whatsNewPending } from './whatsNewSeen';

/** What changed in this version, shown to editors and administrators after they log in. */
export function WhatsNew({ onClose }: { onClose: () => void }) {
  const [never, setNever] = useState(false);

  function close() {
    // Closed: not again in this visit; "don't show again": not again until the next notes.
    writeWhatsNewSeen(() => sessionStorage);
    if (never) writeWhatsNewSeen(() => localStorage);
    onClose();
  }

  return (
    <Modal open title={`מה חדש בגרסה ${NOTES_VERSION}`} onClose={close}>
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
